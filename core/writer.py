# -*- coding: utf-8 -*-
"""目标配送分析表无损写入与统计模块（v1.3.8-stable）。

核心加固特性：
1. 重复合并防呆（支持 ask / skip / force 三种策略）；
2. 表尾合计/汇总行识别与安全行插入（自动同步下移合并单元格并扩展 SUM 公式范围）；
3. 跨年年份推断与全表日期补零风格识别；
4. 金额交叉核对提醒、未分类项支持暂缓跳过、文件被占用自动带时间戳另存。
"""
from collections import Counter, defaultdict
from copy import copy
import datetime
from pathlib import Path
import re
import openpyxl
from openpyxl.utils import get_column_letter

from core.reader import read_source
from core.rules import CATS, create_canteen_engine

_SUMMARY_KEYWORDS = ('合计', '总计', '小计', '总金额', '汇总')
_SUM_RANGE_RE = re.compile(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', re.IGNORECASE)


def _to_float(v) -> float:
    try:
        if v is None or str(v).strip() == '':
            return 0.0
        return float(str(v).strip().replace(',', ''))
    except Exception:
        return 0.0


def _normalize_date_key(val) -> str:
    """将目标表中的日期值统一归一化为 'YYYY.MM.DD' 用于比较与去重。"""
    if val is None:
        return ''
    if isinstance(val, (datetime.datetime, datetime.date)):
        return f"{val.year:04d}.{val.month:02d}.{val.day:02d}"
    s = str(val).strip()
    m = re.match(r'^(\d{4})[-./](\d{1,2})[-./](\d{1,2})', s)
    if m:
        return f"{int(m.group(1)):04d}.{int(m.group(2)):02d}.{int(m.group(3)):02d}"
    return s


def _row_fingerprint(date_key: str, name: str, qty, price) -> tuple:
    return (
        date_key,
        str(name or '').strip(),
        round(_to_float(qty), 4),
        round(_to_float(price), 4),
    )


def _is_summary_row(ws, row_idx: int) -> bool:
    """判断指定行是否为表尾合计/小计行。"""
    for c in range(1, min(ws.max_column, 9) + 1):
        v = ws.cell(row_idx, c).value
        if v is None:
            continue
        s = str(v).strip()
        if c in (1, 2, 3) and any(kw in s for kw in _SUMMARY_KEYWORDS):
            return True
        if c == 7 and s.upper().startswith('=SUM('):
            return True
    return False


def _detect_target_year_and_month(wb):
    """提取目标表已有送货日期的最大年份及该年最大月份，支撑跨年年份自动推断。"""
    max_ym = None
    for ws in wb.worksheets:
        if ws.title not in CATS:
            continue
        for r in range(4, ws.max_row + 1):
            d = _normalize_date_key(ws.cell(r, 8).value)
            m = re.match(r'^(\d{4})\.(\d{2})\.(\d{2})$', d)
            if m:
                ym = (int(m.group(1)), int(m.group(2)))
                if max_ym is None or ym > max_ym:
                    max_ym = ym
    if max_ym:
        return max_ym[0], max_ym[1]
    return None, None


def _detect_date_padding(ws, data_end_row: int) -> bool:
    """扫描全表有效日期行，准确判断日期日份是否采用两位补零风格（如 2026.10.08）。"""
    padded = 0
    unpadded = 0
    for r in range(4, data_end_row + 1):
        d = ws.cell(r, 8).value
        if not d or isinstance(d, (datetime.datetime, datetime.date)):
            continue
        parts = str(d).strip().split('.')
        if len(parts) >= 3 and parts[2].isdigit():
            day_str = parts[2]
            day_val = int(day_str)
            if day_val < 10:
                if len(day_str) == 2 and day_str.startswith('0'):
                    padded += 1
                else:
                    unpadded += 1
    return padded > unpadded


def _scan_target_workbook(wb):
    """扫描目标工作簿：返回历史品名映射、真实数据末行、表尾合计行起始位置以及已有记录指纹。"""
    missing_sheets = [c for c in CATS if c not in wb.sheetnames]
    if missing_sheets:
        raise ValueError(f"目标配送分析表缺少品类工作表：{', '.join(missing_sheets)}")

    name2cat = {}
    last_row = {}
    summary_start = {}
    existing_fps = Counter()
    existing_dates = set()

    for ws in wb.worksheets:
        if ws.title not in CATS:
            continue
        last_data = 3
        first_summary = None
        for r in range(4, ws.max_row + 1):
            if _is_summary_row(ws, r):
                if first_summary is None:
                    first_summary = r
                continue
            n = ws.cell(r, 2).value
            d = ws.cell(r, 8).value
            has_n = n is not None and str(n).strip() != ''
            has_d = d is not None and str(d).strip() != ''
            if has_n or has_d:
                if first_summary is None:
                    last_data = r
                d_key = _normalize_date_key(d)
                if has_n and d_key:
                    name2cat[str(n).strip()] = ws.title
                if d_key:
                    existing_dates.add(d_key)
                if has_n and d_key:
                    existing_fps[
                        _row_fingerprint(d_key, str(n).strip(), ws.cell(r, 5).value, ws.cell(r, 6).value)
                    ] += 1
        last_row[ws.title] = last_data
        summary_start[ws.title] = first_summary
    return name2cat, last_row, summary_start, existing_fps, existing_dates


def _insert_rows_preserve_merges(ws, insert_at: int, count: int, old_data_end: int):
    """在合计行上方安全插入 count 行，同步下移合计行及其下方合并单元格并扩展 SUM 范围。"""
    if count <= 0:
        return

    # 1. 记录并拆解 insert_at 及下方的合并单元格，防止 insert_rows 导致合并坐标错位
    shifted_merges = []
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= insert_at:
            shifted_merges.append((rng.min_col, rng.min_row + count, rng.max_col, rng.max_row + count))
            ws.unmerge_cells(str(rng))

    # 2. 插入新行
    ws.insert_rows(insert_at, amount=count)

    # 3. 还原下移后的合并单元格
    for c1, r1, c2, r2 in shifted_merges:
        ws.merge_cells(f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}")

    # 4. 更新下移后的合计行 SUM 公式范围（将原末行扩展至新末行）
    new_data_end = old_data_end + count
    for r in range(insert_at + count, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.upper().startswith('=SUM('):
                def _repl(m):
                    col1, r1, col2, r2 = m.group(1), int(m.group(2)), m.group(3), int(m.group(4))
                    if r2 >= old_data_end and r2 < insert_at + count:
                        r2 = new_data_end
                    return f"{col1}{r1}:{col2}{r2}"
                ws.cell(r, c, _SUM_RANGE_RE.sub(_repl, val))


def _save_workbook_safely(wb, workdir: Path, target_stem: str, log):
    """保存结果工作簿；若默认输出文件正被 Excel 占用，自动改用带时间戳文件名避免覆盖或崩溃。"""
    default_out = workdir / f"{target_stem}_已合并.xlsx"
    try:
        wb.save(default_out)
        return default_out
    except PermissionError:
        stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        alt_out = workdir / f"{target_stem}_已合并_{stamp}.xlsx"
        try:
            wb.save(alt_out)
            log(f"⚠ 默认输出文件正被其他程序占用，已自动另存为：{alt_out.name}")
            return alt_out
        except PermissionError as e:
            raise PermissionError(
                f"无法写入目标目录（文件可能正被 Excel 打开或目录无写入权限）：{default_out}"
            ) from e


def merge_with_stats(
    source_path,
    target_path,
    workdir,
    manual=None,
    progress=None,
    duplicate_policy: str = 'force',
    skip_unknown: bool = False,
):
    """执行归类合并并返回 (out_path, unknown_list, stats_dict)。

    参数说明：
    - duplicate_policy:
        'force'（默认，保持旧 API 兼容）：直接追加全部条目；
        'ask'（桌面 UI 推荐）：发现重复日期或重复条目时中止并返回 (None, None, {'duplicates': ...})；
        'skip'：自动跳过与目标表完全重复的记录，仅追加新增记录。
    - skip_unknown:
        False（默认）：遇到未分类品名立即返回 (None, sorted(unknown), None)；
        True：暂缓未分类品名（不写入目标表，并在日志与 stats['skipped_unknown'] 中汇报）。
    """
    manual = manual or {}
    workdir = Path(workdir)

    def log(s):
        if progress:
            progress(s)

    wb = openpyxl.load_workbook(target_path, data_only=False)
    try:
        target_year, target_max_month = _detect_target_year_and_month(wb)
        name2cat, last_row, summary_start, existing_fps, existing_dates = _scan_target_workbook(wb)

        skipped_sheets = []
        src = read_source(
            source_path,
            workdir,
            default_year=target_year,
            target_max_month=target_max_month,
            skipped_sheets=skipped_sheets,
        )
        log(f"源文件读出 {len(src)} 条采购记录")
        if skipped_sheets:
            log(f"ℹ 跳过非日期工作表：{', '.join(skipped_sheets)}")
        if target_year and target_max_month == 12:
            rolled = sorted({r['date'][:4] for r in src if int(r['date'][:4]) > target_year})
            if rolled:
                log(f"ℹ 检测到跨年采购清单（目标表含 {target_year}.12），已自动沿用新年份 {', '.join(rolled)}")

        if not src:
            raise ValueError("源采购清单中未读取到任何有效的日期工作表或明细行，请检查工作表名与表头格式。")

        # 重复合并检测（按多重集指纹次数抵消 + 日期重叠检测，避免误杀合法同日重复采购）
        dup_rows = []
        overlap_dates = set()
        probe_existing = Counter(existing_fps)
        for row in src:
            fp = _row_fingerprint(row['date'], row['name'], row['qty'], row['price'])
            if probe_existing[fp] > 0:
                dup_rows.append(row)
                probe_existing[fp] -= 1
            if row['date'] in existing_dates:
                overlap_dates.add(row['date'])

        if duplicate_policy == 'ask' and (dup_rows or overlap_dates):
            return None, None, {
                'duplicates': {
                    'exact_count': len(dup_rows),
                    'overlap_dates': sorted(overlap_dates),
                    'total_src': len(src),
                    'sample_names': [r['name'] for r in dup_rows[:6]],
                }
            }

        skipped_dup_count = 0
        if duplicate_policy == 'skip' and dup_rows:
            rem_existing = Counter(existing_fps)
            filtered = []
            for row in src:
                fp = _row_fingerprint(row['date'], row['name'], row['qty'], row['price'])
                if rem_existing[fp] > 0:
                    rem_existing[fp] -= 1
                    skipped_dup_count += 1
                    continue
                filtered.append(row)
            src = filtered
            log(f"ℹ 已自动跳过 {skipped_dup_count} 条与目标表重复的记录")

        buckets = defaultdict(list)
        unknown = set()
        skipped_unknown_rows = 0
        amount_warnings = []

        # 一次性构建并复用分类引擎，避免逐行重复归一化历史映射与规则表
        canteen_engine = create_canteen_engine(name2cat, custom_rules=manual)

        for row in src:
            n = row['name']
            res = canteen_engine.classify_one(n)
            cat = res.category if res.status == 'matched' else None
            if cat is None:
                unknown.add(n)
                skipped_unknown_rows += 1
            else:
                buckets[cat].append(row)
                # 源表原始金额一致性核对（非阻塞提醒）
                raw_amt = row.get('raw_amount')
                if isinstance(raw_amt, (int, float)) and not isinstance(raw_amt, bool):
                    calc_amt = round(_to_float(row['qty']) * _to_float(row['price']), 2)
                    if abs(float(raw_amt) - calc_amt) > 0.02:
                        amount_warnings.append(
                            f"{row['date']} {n}（源表金额 {raw_amt:.2f} ≠ 数量×单价 {calc_amt:.2f}）"
                        )

        if unknown and not skip_unknown:
            return None, sorted(unknown), None

        if unknown and skip_unknown:
            log(f"ℹ 已暂缓 {len(unknown)} 个未分类品名（共 {skipped_unknown_rows} 条）：{', '.join(sorted(unknown)[:8])}")

        for w in amount_warnings[:5]:
            log(f"⚠ 金额核对提示：{w}")
        if len(amount_warnings) > 5:
            log(f"⚠ 另有 {len(amount_warnings) - 5} 条记录存在源表金额与 数量×单价 差异")

        counts = {c: 0 for c in CATS}
        amounts = {c: 0.0 for c in CATS}
        dates_seen = set()

        for cat in CATS:
            rows = buckets.get(cat, [])
            if not rows:
                continue
            ws = wb[cat]
            style_row = last_row[cat]
            sum_row = summary_start[cat]

            # 若该表末尾有合计行，先在合计行上方安全插入空行并更新 SUM 范围
            if sum_row is not None:
                _insert_rows_preserve_merges(ws, sum_row, len(rows), style_row)
                log(f"  ℹ {cat} 检测到表尾合计行（原第 {sum_row} 行），已在合计行上方插入并自动扩展 SUM 公式")

            merged = {str(x) for x in ws.merged_cells.ranges}
            has_hi_merge = any(m.startswith('H') and ':I' in m for m in merged)

            mode_sz = {}
            for c in range(1, ws.max_column + 1):
                cnt = Counter()
                for r in range(4, style_row + 1):
                    if ws.cell(r, c).value is None:
                        continue
                    sz = ws.cell(r, c).font.sz
                    if sz:
                        cnt[sz] += 1
                if cnt:
                    mode_sz[c] = cnt.most_common(1)[0][0]

            cur = style_row
            seq = 0
            for r in range(4, style_row + 1):
                a = ws.cell(r, 1).value
                if a is not None and str(a).strip().isdigit():
                    seq = max(seq, int(a))

            pad = _detect_date_padding(ws, style_row)

            def fmt_date(d):
                p = d.split('.')
                return f"{p[0]}.{int(p[1])}.{int(p[2]):02d}" if pad else f"{p[0]}.{int(p[1])}.{int(p[2])}"

            rows_sorted = sorted(rows, key=lambda x: x['date'])
            cat_amt = 0.0
            for row in rows_sorted:
                cur += 1
                seq += 1
                dates_seen.add(row['date'])
                cat_amt += _to_float(row['qty']) * _to_float(row['price'])
                vals = [
                    seq, row['name'], row['spec'], row['unit'], row['qty'], row['price'],
                    f"=E{cur}*F{cur}", fmt_date(row['date']),
                ]
                for c, v in enumerate(vals, 1):
                    cell = ws.cell(cur, c, v)
                    if style_row >= 4:
                        src_cell = ws.cell(style_row, c)
                        if src_cell.has_style:
                            cell.font = copy(src_cell.font)
                            cell.border = copy(src_cell.border)
                            cell.fill = copy(src_cell.fill)
                            cell.alignment = copy(src_cell.alignment)
                            cell.number_format = src_cell.number_format
                    if c in mode_sz and cell.font.sz != mode_sz[c]:
                        f = copy(cell.font)
                        f.sz = mode_sz[c]
                        cell.font = f
                if has_hi_merge:
                    key = f"H{cur}:I{cur}"
                    if key not in merged:
                        ws.merge_cells(key)
                        merged.add(key)

            counts[cat] = len(rows_sorted)
            amounts[cat] = round(cat_amt, 2)
            log(f"  {cat}: 追加 {len(rows_sorted)} 条（预估 ¥{amounts[cat]:,.2f}）")

        out = _save_workbook_safely(wb, workdir, Path(target_path).stem, log)
        stats = {
            'total_rows': sum(counts.values()),
            'total_amount': round(sum(amounts.values()), 2),
            'days_count': len(dates_seen),
            'counts': counts,
            'amounts': amounts,
            'out_path': str(out),
            'skipped_duplicates': skipped_dup_count,
            'skipped_unknown': sorted(unknown) if skip_unknown else [],
            'skipped_sheets': skipped_sheets,
            'amount_warnings': amount_warnings,
        }
        return out, None, stats
    finally:
        wb.close()


def merge(source_path, target_path, workdir, manual=None, progress=None):
    """兼容旧签名：返回 (out_path, unknown_list)。"""
    out, unknown, _ = merge_with_stats(source_path, target_path, workdir, manual=manual, progress=progress)
    return out, unknown
