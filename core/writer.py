# -*- coding: utf-8 -*-
"""目标配送分析表无损写入与统计模块。"""
from collections import Counter, defaultdict
from copy import copy
from pathlib import Path
import re
import openpyxl

from core.reader import read_source
from core.rules import CATS, classify


def _to_float(v) -> float:
    try:
        return float(v) if v is not None else 0.0
    except Exception:
        return 0.0


def _detect_target_year(wb) -> int:
    """尝试从目标表已有送货日期提取年份，保持跨年表格年份一致。"""
    for ws in wb.worksheets:
        if ws.title not in CATS:
            continue
        for r in range(4, min(ws.max_row + 1, 80)):
            d = ws.cell(r, 8).value
            if d:
                m = re.match(r'^(\d{4})\.', str(d).strip())
                if m:
                    return int(m.group(1))
    return None


def _scan_target_workbook(wb):
    """扫描目标工作簿：返回历史品名映射与各品类真实数据末行号。"""
    missing_sheets = [c for c in CATS if c not in wb.sheetnames]
    if missing_sheets:
        raise ValueError(f"目标配送分析表缺少品类工作表：{', '.join(missing_sheets)}")

    name2cat = {}
    last_row = {}
    for ws in wb.worksheets:
        if ws.title not in CATS:
            continue
        last = 3
        for r in range(4, ws.max_row + 1):
            n = ws.cell(r, 2).value
            d = ws.cell(r, 8).value
            if (n is not None and str(n).strip()) or (d is not None and str(d).strip()):
                last = r
            if n and d:
                name2cat[str(n).strip()] = ws.title
        last_row[ws.title] = last
    return name2cat, last_row


def merge_with_stats(source_path, target_path, workdir, manual=None, progress=None):
    """执行归类合并并返回 (out_path, unknown_list, stats_dict)。"""
    manual = manual or {}
    workdir = Path(workdir)

    def log(s):
        if progress:
            progress(s)

    wb = openpyxl.load_workbook(target_path, data_only=False)
    try:
        target_year = _detect_target_year(wb)
        name2cat, last_row = _scan_target_workbook(wb)
        src = read_source(source_path, workdir, default_year=target_year)
        log(f"源文件读出 {len(src)} 条采购记录")

        buckets = defaultdict(list)
        unknown = set()
        for row in src:
            n = row['name']
            cat = classify(n, name2cat, custom_rules=manual)
            if cat is None:
                unknown.add(n)
            else:
                buckets[cat].append(row)

        if unknown:
            return None, sorted(unknown), None

        counts = {c: 0 for c in CATS}
        amounts = {c: 0.0 for c in CATS}
        dates_seen = set()

        for cat in CATS:
            rows = buckets.get(cat, [])
            if not rows:
                continue
            ws = wb[cat]
            style_row = last_row[cat]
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

            cur = last_row[cat]
            seq = 0
            for r in range(4, style_row + 1):
                a = ws.cell(r, 1).value
                if a is not None and str(a).strip().isdigit():
                    seq = max(seq, int(a))

            pad = False
            for r in range(4, style_row + 1):
                d = ws.cell(r, 8).value
                if d:
                    p = str(d).split('.')
                    if len(p) >= 3 and len(p[2]) == 2 and p[2].startswith('0'):
                        pad = True
                    break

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

        out = workdir / (Path(target_path).stem + '_已合并.xlsx')
        wb.save(out)
        stats = {
            'total_rows': sum(counts.values()),
            'total_amount': round(sum(amounts.values()), 2),
            'days_count': len(dates_seen),
            'counts': counts,
            'amounts': amounts,
            'out_path': str(out),
        }
        return out, None, stats
    finally:
        wb.close()


def merge(source_path, target_path, workdir, manual=None, progress=None):
    """兼容旧签名：返回 (out_path, unknown_list)。"""
    out, unknown, _ = merge_with_stats(source_path, target_path, workdir, manual=manual, progress=progress)
    return out, unknown
