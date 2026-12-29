# -*- coding: utf-8 -*-
"""通用 Excel / CSV 探测、分类预览与三表/分表导出模块（v1.3.9）。

核心特性：
- 兼容 .xlsx / .xls / 假 .xls（HTML 表格或改后缀的 xlsx）/ .csv（自动探测 utf-8-sig / gb18030）；
- 使用 read_only 流式读取加速大表、统一全表有效列口径（不截断前 50 行为空的稀疏列）；
- 智能表头与分类列推荐（扩充关键词 + 未命中时按文本占比与非纯数字特征打分，避免误选“序号”列）；
- 前端预览载荷独立做 JSON 安全化（彻底修复 datetime 序列化报错，且导出 Excel 仍完整保留原生数字/日期类型）；
- 分表命名大小写不敏感判重并避开 Excel 保留名 History；
- 默认不静默覆盖已有导出文件（自动递增编号），绝不修改原始输入文件。
"""
from collections import Counter
import csv
import datetime
from decimal import Decimal
from pathlib import Path
import re
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.engine import ClassificationEngine
from core.reader import clean_xlrd_cell_value, detect_excel_format, read_html_xls_rows

_HEADER_HINTS = (
    '品名', '名称', '商品', '物料', '货品', '物品', '品目', '货物', '项目', '菜名', '物资',
    '材料', '配件', '设备', '耗材', '规格型号', '货物描述', '描述', '摘要', '科目', '费用', '说明',
    'name', 'item', 'product', 'title', 'goods', 'material', 'description', 'desc',
)
_NON_TARGET_HINTS = (
    '序号', '编号', '编码', '单号', '条码', '日期', '时间', '数量', '单价', '金额', '总价',
    '合计', '小计', '税率', '税额', '折扣', '状态', '单位', '备注',
    'id', 'no', 'no.', 'code', 'date', 'time', 'qty', 'quantity', 'price', 'amount', 'total', 'unit',
)
_SHEET_INVALID_RE = re.compile(r'[\\/*?:\[\]]')
_PURE_NUM_RE = re.compile(r'^[+-]?\d+(?:[.,]\d+)?%?$')
_HAS_ALPHA_OR_CJK_RE = re.compile(r'[\u4e00-\u9fffA-Za-z]')

_THIN = Side(style='thin', color='D0D7DE')
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL = PatternFill('solid', fgColor='EDF2F7')
_HDR_FONT = Font(name='微软雅黑', size=10.5, bold=True, color='1F2937')
_BODY_FONT = Font(name='微软雅黑', size=10, color='1F2937')
_TITLE_FONT = Font(name='微软雅黑', size=12.5, bold=True, color='111827')
_OK_FILL = PatternFill('solid', fgColor='DCFCE7')
_WARN_FILL = PatternFill('solid', fgColor='FEF3C7')
_ERR_FILL = PatternFill('solid', fgColor='FEE2E2')
_MANUAL_FILL = PatternFill('solid', fgColor='DBEAFE')


def _json_safe_cell(v) -> str:
    """将任意单元格值转为前端可安全 JSON 序列化的文本表现。"""
    if v is None:
        return ''
    if isinstance(v, datetime.datetime):
        if v.hour == 0 and v.minute == 0 and v.second == 0:
            return v.strftime('%Y-%m-%d')
        return v.strftime('%Y-%m-%d %H:%M:%S')
    if isinstance(v, datetime.date):
        return v.strftime('%Y-%m-%d')
    if isinstance(v, datetime.time):
        return v.strftime('%H:%M:%S')
    if isinstance(v, Decimal):
        return str(v)
    return str(v)


def _cell_non_empty(v) -> bool:
    return v is not None and str(v).strip() != ''


def _load_all_sheets_rows(path: str) -> List[Tuple[str, List[list]]]:
    """以只读高效方式读取 .xlsx / .xls / 假 .xls / .csv 全部工作表行数据。"""
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f'找不到文件：{path}')

    fmt = detect_excel_format(p)
    if fmt == 'csv':
        raw = p.read_bytes()
        text = None
        for enc in ('utf-8-sig', 'gb18030', 'utf-8'):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            text = raw.decode('utf-8', errors='replace')
        rows = [list(r) for r in csv.reader(text.splitlines())]
        return [(p.stem[:28] or 'CSV', rows)]

    if fmt == 'html_xls':
        return read_html_xls_rows(p)

    if fmt == 'xls':
        import xlrd
        book = xlrd.open_workbook(str(p))
        sheets = []
        for sh in book.sheets():
            rows = []
            for r in range(sh.nrows):
                rows.append([clean_xlrd_cell_value(sh.cell(r, c), book.datemode) for c in range(sh.ncols)])
            sheets.append((sh.name, rows))
        return sheets

    # 标准 .xlsx（含改了 .xls 后缀的假 xls）：以二进制句柄打开绕过 openpyxl 后缀限制，并开启 read_only 加速大表
    sheets = []
    with open(p, 'rb') as fp:
        wb = openpyxl.load_workbook(fp, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                rows = [list(r) for r in ws.iter_rows(values_only=True)]
                sheets.append((ws.title, rows))
        finally:
            wb.close()
    return sheets


def _find_valid_cols(rows: List[list], start_row_0: int) -> List[int]:
    """扫描从表头行起的所有数据行，返回所有实际存在非空值的 1-based 列号列表（不截断稀疏列）。"""
    max_c = 0
    for r in rows[start_row_0:]:
        if len(r) > max_c:
            max_c = len(r)
    if max_c == 0:
        return [1]

    has_data = [False] * max_c
    for r in rows[start_row_0:]:
        for idx, v in enumerate(r):
            if not has_data[idx] and _cell_non_empty(v):
                has_data[idx] = True

    valid = [i + 1 for i, ok in enumerate(has_data) if ok]
    return valid or [1]


def _score_column_by_content(col_0: int, label: str, data_rows: List[list]) -> float:
    """当表头未命中预设关键词时，综合填充率与内容特征打分选择最适合做文本分类的列（显式排除序号/数字/日期列）。"""
    low = label.lower().strip()
    if any(low == h or (len(h) >= 2 and h in low) for h in _NON_TARGET_HINTS):
        return -50.0

    scanned_rows = data_rows[:200]
    non_empty_rows = sum(1 for r in scanned_rows if any(_cell_non_empty(v) for v in r))
    samples = []
    for r in scanned_rows:
        if col_0 < len(r) and _cell_non_empty(r[col_0]):
            samples.append(r[col_0])
    if not samples:
        return -100.0

    total = len(samples)
    fill_ratio = total / max(1, non_empty_rows)
    num_or_date = 0
    text_cnt = 0
    cjk_or_alpha_cnt = 0
    lengths = []
    norm_vals = []

    for v in samples:
        if isinstance(v, (int, float, bool, datetime.datetime, datetime.date, datetime.time, Decimal)):
            num_or_date += 1
            continue
        s = str(v).strip()
        if _PURE_NUM_RE.match(s):
            num_or_date += 1
            continue
        text_cnt += 1
        lengths.append(len(s))
        norm_vals.append(s)
        if _HAS_ALPHA_OR_CJK_RE.search(s):
            cjk_or_alpha_cnt += 1

    text_ratio = text_cnt / total
    if text_ratio < 0.5 or text_cnt == 0:
        return -30.0 + text_ratio * 10.0

    avg_len = sum(lengths) / len(lengths)
    if avg_len < 1.8:
        return -10.0 + avg_len * 2.0

    alpha_ratio = cjk_or_alpha_cnt / text_cnt
    uniq_ratio = len(set(norm_vals)) / text_cnt
    # 填充率高 + 文本占比高 + 含中文/字母 + 合理平均长度 + 较高唯一值比例 -> 强候选；无表头/极稀疏列降权
    len_bonus = min(avg_len, 16.0) * 1.2
    header_penalty = -15.0 if label.startswith('列 ') else 0.0
    sparse_penalty = -20.0 if fill_ratio < 0.25 else 0.0
    score = (
        fill_ratio * 35.0
        + text_ratio * 35.0
        + alpha_ratio * 20.0
        + uniq_ratio * 15.0
        + len_bonus
        + header_penalty
        + sparse_penalty
    )
    return score


def _detect_header_and_cols(rows: List[list]) -> Tuple[int, List[dict], int]:
    """在前 10 行中自动探测表头行、全表有效列及推荐分类列。"""
    if not rows:
        return 1, [{'col': 1, 'letter': 'A', 'name': '列 A'}], 1

    max_scan = min(len(rows), 10)
    max_col_seen = max((len(r) for r in rows[:max_scan]), default=1)

    best_row = 1
    best_score = -10**9
    for r_idx in range(1, max_scan + 1):
        vals = rows[r_idx - 1]
        non_empty = [str(v).strip() for v in vals if _cell_non_empty(v)]
        if not non_empty:
            continue
        str_cnt = sum(1 for v in vals if isinstance(v, str) and v.strip())
        hint_hits = sum(
            1 for s in non_empty
            if any(h in s.lower() for h in _HEADER_HINTS)
        )
        non_tgt_hits = sum(
            1 for s in non_empty
            if any(h == s.lower() or (len(h) >= 2 and h in s.lower()) for h in _NON_TARGET_HINTS)
        )
        # 表头行通常文本列数多且命中常见表头关键字
        score = str_cnt * 2 + hint_hits * 8 + non_tgt_hits * 3
        if len(non_empty) == 1 and max_col_seen > 2:
            score -= 6  # 很可能是单格大标题行
        if score > best_score:
            best_score = score
            best_row = r_idx

    valid_cols = _find_valid_cols(rows, best_row - 1)
    hdr_row_vals = rows[best_row - 1] if best_row - 1 < len(rows) else []
    data_rows = rows[best_row:]

    columns = []
    rec_col = valid_cols[0]
    rec_score = -1

    for c in valid_cols:
        v = hdr_row_vals[c - 1] if c - 1 < len(hdr_row_vals) else None
        col_letter = get_column_letter(c)
        label = str(v).strip() if _cell_non_empty(v) else f'列 {col_letter}'
        columns.append({'col': c, 'letter': col_letter, 'name': label})

        low = label.lower()
        c_score = 0
        for idx, h in enumerate(_HEADER_HINTS):
            if h in low:
                c_score = max(c_score, 100 - idx)
        if c_score > rec_score:
            rec_score = c_score
            rec_col = c

    # 若没有任何列名命中关键词表，则基于列内容特征打分选列（避免落空后误选第 1 列「序号」）
    if rec_score <= 0 and columns:
        best_col_score = -10**9
        best_col = columns[0]['col']
        for col_info in columns:
            sc = _score_column_by_content(col_info['col'] - 1, col_info['name'], data_rows)
            if sc > best_col_score:
                best_col_score = sc
                best_col = col_info['col']
        rec_col = best_col

    return best_row, columns, rec_col


def inspect_excel(path: str) -> dict:
    """探测任意 .xlsx/.xls/.csv 文件的工作表、表头行、有效列与样例数据。"""
    p = Path(path)
    all_sheets = _load_all_sheets_rows(str(p))
    if not all_sheets:
        raise ValueError('该表格文件不包含任何工作表。')

    sheets = []
    for sname, rows in all_sheets:
        hdr_row, columns, rec_col = _detect_header_and_cols(rows)
        col_indices = [c['col'] for c in columns]
        data_rows = 0
        samples = []
        for r_idx in range(hdr_row + 1, len(rows) + 1):
            row_vals = rows[r_idx - 1]
            vals = [row_vals[c - 1] if c - 1 < len(row_vals) else None for c in col_indices]
            if all(not _cell_non_empty(v) for v in vals):
                continue
            data_rows += 1
            if len(samples) < 5:
                samples.append({
                    'row_index': r_idx,
                    'values': [_json_safe_cell(v) for v in vals],
                })
        sheets.append({
            'name': sname,
            'header_row': hdr_row,
            'columns': columns,
            'recommended_col': rec_col,
            'data_rows': data_rows,
            'samples': samples,
        })

    default_sheet = max(sheets, key=lambda s: s['data_rows'])['name']
    return {
        'file_name': p.name,
        'file_path': str(p),
        'default_sheet': default_sheet,
        'sheets': sheets,
    }


def _read_sheet_table(path: str, sheet_name: str, header_row: int):
    all_sheets = _load_all_sheets_rows(path)
    target_rows = None
    for sname, rows in all_sheets:
        if sname == sheet_name:
            target_rows = rows
            break
    if target_rows is None:
        raise ValueError(f'工作表不存在：{sheet_name}')

    header_row = max(1, int(header_row))
    valid_cols = _find_valid_cols(target_rows, header_row - 1)
    hdr_vals = target_rows[header_row - 1] if header_row - 1 < len(target_rows) else []

    headers = []
    for c in valid_cols:
        hv = hdr_vals[c - 1] if c - 1 < len(hdr_vals) else None
        lbl = str(hv).strip() if _cell_non_empty(hv) else f'列 {get_column_letter(c)}'
        headers.append({'col': c, 'letter': get_column_letter(c), 'name': lbl})

    records = []
    for r_idx in range(header_row + 1, len(target_rows) + 1):
        row_vals = target_rows[r_idx - 1]
        vals = [row_vals[c - 1] if c - 1 < len(row_vals) else None for c in valid_cols]
        if all(not _cell_non_empty(v) for v in vals):
            continue
        records.append((r_idx, vals))
    return headers, valid_cols, records


def run_general_classification(
    path: str,
    sheet_name: str,
    header_row: int,
    target_col: int,
    profile: dict,
    user_exact_map: Optional[Dict[str, str]] = None,
    overrides: Optional[Dict[str, str]] = None,
) -> dict:
    """对指定工作表与字段运行通用规则分类，返回完整结果结构（values 保留原生类型以供无损导出 Excel）。"""
    headers, valid_cols, records = _read_sheet_table(path, sheet_name, header_row)
    target_col = int(target_col)
    if target_col not in valid_cols:
        raise ValueError(f'分类字段列号 {target_col} 超出有效列范围。')
    target_pos = valid_cols.index(target_col)

    overrides_by_row = {}
    overrides_by_text = {}
    for k, v in (overrides or {}).items():
        if not v:
            continue
        ks = str(k).strip()
        if ks.startswith('row:'):
            overrides_by_row[ks[4:]] = str(v).strip()
        else:
            overrides_by_text[ks] = str(v).strip()

    engine = ClassificationEngine(profile, user_exact_map=user_exact_map or {})
    cat_order = [c['name'] for c in (profile.get('categories') or [])]
    cat_colors = {c['name']: c.get('color', '#2D8A61') for c in (profile.get('categories') or [])}

    rows_out = []
    cat_counts = Counter()
    status_counts = Counter()

    for r_idx, vals in records:
        raw_val = vals[target_pos]
        raw_text = _json_safe_cell(raw_val).strip()

        # 检查是否已被用户在预览阶段人工修正
        manual_cat = overrides_by_row.get(str(r_idx)) or overrides_by_text.get(raw_text)
        if manual_cat:
            item = {
                'row_index': r_idx,
                'values': ['' if v is None else v for v in vals],
                'raw_text': raw_text,
                'category': manual_cat,
                'status': 'manual',
                'status_label': '人工修正',
                'matched_rule': '本次人工指定',
                'candidates': [{'category': manual_cat, 'rule': '人工指定'}],
                'suggestion': None,
            }
            status_counts['matched'] += 1
            status_counts['manual'] += 1
            cat_counts[manual_cat] += 1
        else:
            res = engine.classify_one(raw_text, row_index=r_idx)
            status_label = {'matched': '已分类', 'conflict': '规则冲突', 'unmatched': '未匹配'}[res.status]
            item = {
                'row_index': r_idx,
                'values': ['' if v is None else v for v in vals],
                'raw_text': res.raw_text,
                'category': res.category,
                'status': res.status,
                'status_label': status_label,
                'matched_rule': res.matched_rule,
                'candidates': res.candidates,
                'suggestion': res.suggestion,
            }
            status_counts[res.status] += 1
            if res.status == 'matched' and res.category:
                cat_counts[res.category] += 1
        rows_out.append(item)

    total = len(rows_out)
    matched_total = status_counts['matched']
    counts_ordered = {c: cat_counts.get(c, 0) for c in cat_order}
    for c, cnt in cat_counts.items():
        if c not in counts_ordered:
            counts_ordered[c] = cnt

    summary = {
        'total': total,
        'matched': matched_total,
        'manual': status_counts['manual'],
        'conflict': status_counts['conflict'],
        'unmatched': status_counts['unmatched'],
        'coverage_rate': round(matched_total / total, 4) if total else 0.0,
        'counts': counts_ordered,
        'colors': cat_colors,
    }

    return {
        'profile_id': profile.get('id', ''),
        'profile_name': profile.get('name', ''),
        'sheet_name': sheet_name,
        'header_row': header_row,
        'target_col': target_col,
        'headers': headers,
        'summary': summary,
        'rows': rows_out,
    }


def build_preview_payload(result: dict) -> dict:
    """将分类结果裁切并转为 100% JSON 安全的前端预览载荷（剥离前端不用的 values，根治 datetime 序列化崩溃）。"""
    safe_rows = []
    for r in result.get('rows') or []:
        safe_rows.append({
            'row_index': r.get('row_index'),
            'raw_text': _json_safe_cell(r.get('raw_text')),
            'category': r.get('category'),
            'status': r.get('status'),
            'status_label': r.get('status_label'),
            'matched_rule': r.get('matched_rule', ''),
            'candidates': r.get('candidates') or [],
            'suggestion': r.get('suggestion'),
        })
    return {
        'profile_id': result.get('profile_id', ''),
        'profile_name': result.get('profile_name', ''),
        'sheet_name': result.get('sheet_name', ''),
        'header_row': result.get('header_row', 1),
        'target_col': result.get('target_col', 1),
        'headers': result.get('headers') or [],
        'summary': result.get('summary') or {},
        'rows': safe_rows,
    }


def _auto_fit(ws, min_width=10, max_width=36):
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        best = min_width
        for r in range(1, min(ws.max_row + 1, 300)):
            v = ws.cell(r, col_idx).value
            if v is None:
                continue
            s = _json_safe_cell(v)
            w = sum(2 if ord(ch) > 127 else 1 for ch in s) + 3
            if w > best:
                best = w
        ws.column_dimensions[letter].width = min(best, max_width)


def _safe_sheet_name(name: str, used_lower: set) -> str:
    """生成合法且在 Excel 大小写不敏感规则下唯一的 Sheet 名，同时避开保留名 History。"""
    clean = _SHEET_INVALID_RE.sub('_', str(name or '未命名')).strip().strip("'") or '未命名'
    clean = clean[:28]
    if clean.lower() == 'history':
        clean = f'{clean}_分类'
    cand = clean
    idx = 2
    while cand.lower() in used_lower:
        cand = f"{clean[:24]}_{idx}"
        idx += 1
    used_lower.add(cand.lower())
    return cand


def _resolve_non_clobber_path(target_dir: Path, stem: str, overwrite: bool) -> Path:
    base = target_dir / f"{stem}_分类结果.xlsx"
    if overwrite or not base.exists():
        return base
    idx = 2
    while True:
        cand = target_dir / f"{stem}_分类结果_{idx}.xlsx"
        if not cand.exists():
            return cand
        idx += 1


def export_general_classification(
    path: str,
    sheet_name: str,
    header_row: int,
    target_col: int,
    profile: dict,
    out_dir: Optional[Path] = None,
    user_exact_map: Optional[Dict[str, str]] = None,
    overrides: Optional[Dict[str, str]] = None,
    split_sheets: bool = False,
    overwrite: bool = False,
    out_path: Optional[Path] = None,
) -> dict:
    """执行通用规则分类并导出三表（及可选按分类拆分工作表）Excel 结果文件。"""
    result = run_general_classification(
        path=path,
        sheet_name=sheet_name,
        header_row=header_row,
        target_col=target_col,
        profile=profile,
        user_exact_map=user_exact_map,
        overrides=overrides,
    )

    wb = openpyxl.Workbook()
    ws_res = wb.active
    ws_res.title = '分类结果'
    ws_pending = wb.create_sheet('待处理清单')
    ws_stat = wb.create_sheet('分类统计')
    # 大小写不敏感已用表名集合 + 预占 Excel 保留名 history
    used_sheets_lower = {'分类结果', '待处理清单', '分类统计', 'history'}

    orig_header_names = [h['name'] for h in result['headers']]
    res_headers = ['原始行号'] + orig_header_names + ['自动分类', '匹配状态', '命中规则']
    pend_headers = res_headers + ['冲突候选 / 离线推荐']

    def _write_header(ws, cols):
        for c, h in enumerate(cols, 1):
            cell = ws.cell(1, c, h)
            cell.font = _HDR_FONT
            cell.fill = _HDR_FILL
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal='center', vertical='center')

    _write_header(ws_res, res_headers)
    _write_header(ws_pending, pend_headers)

    cat_buckets: Dict[str, List[dict]] = {}
    pend_r = 2

    for idx, row in enumerate(result['rows'], 2):
        status = row['status']
        fill = (
            _OK_FILL if status == 'matched'
            else (_MANUAL_FILL if status == 'manual' else (_ERR_FILL if status == 'conflict' else _WARN_FILL))
        )
        out_vals = [row['row_index']] + list(row['values']) + [
            row['category'] or '',
            row['status_label'],
            row['matched_rule'],
        ]
        for c, v in enumerate(out_vals, 1):
            cell = ws_res.cell(idx, c, v)
            cell.font = _BODY_FONT
            cell.border = _BORDER
            if c >= len(out_vals) - 2:
                cell.fill = fill

        if status in ('matched', 'manual') and row['category']:
            cat_buckets.setdefault(row['category'], []).append(row)
        else:
            hint = ''
            if status == 'conflict':
                hint = '候选：' + ' / '.join(f"{x['category']}({x['rule']})" for x in row['candidates'])
            elif row.get('suggestion'):
                sg = row['suggestion']
                hint = f"离线推荐：{sg['category']}（相似词「{sg['ref']}」，匹配度 {int(sg['score'] * 100)}%）"
            for c, v in enumerate(out_vals + [hint], 1):
                cell = ws_pending.cell(pend_r, c, v)
                cell.font = _BODY_FONT
                cell.border = _BORDER
                if c >= len(out_vals) - 2:
                    cell.fill = fill
            pend_r += 1

    # Sheet 3：分类统计
    summary = result['summary']
    ws_stat.cell(1, 1, f"通用 Excel 自动分类统计 — {profile.get('name', '')}").font = _TITLE_FONT
    ws_stat.cell(2, 1, f"源文件：{Path(path).name}   工作表：{sheet_name}   生成时间：{datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}").font = _BODY_FONT
    for c, h in enumerate(['分类名称', '条数', '占总条数比例'], 1):
        cell = ws_stat.cell(4, c, h)
        cell.font = _HDR_FONT
        cell.fill = _HDR_FILL
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal='center', vertical='center')

    total = summary['total']
    cur = 5
    for cname, cnt in summary['counts'].items():
        ws_stat.cell(cur, 1, cname).font = _BODY_FONT
        ws_stat.cell(cur, 2, cnt).font = _BODY_FONT
        pct = ws_stat.cell(cur, 3, round(cnt / total, 4) if total else 0)
        pct.font = _BODY_FONT
        pct.number_format = '0.0%'
        for c in range(1, 4):
            ws_stat.cell(cur, c).border = _BORDER
        cur += 1

    cur += 1
    meta_rows = [
        ('总数据行数', total),
        ('已分类总计（含人工修正）', summary['matched']),
        ('规则冲突待确认', summary['conflict']),
        ('未匹配待补充规则', summary['unmatched']),
        ('自动/人工总覆盖率', f"{summary['coverage_rate'] * 100:.1f}%"),
    ]
    for lbl, val in meta_rows:
        ws_stat.cell(cur, 1, lbl).font = _HDR_FONT
        ws_stat.cell(cur, 2, val).font = _BODY_FONT
        for c in range(1, 3):
            ws_stat.cell(cur, c).border = _BORDER
        cur += 1

    # 可选：按分类自动拆分独立工作表
    split_sheet_names = []
    if split_sheets:
        for cname in summary['counts'].keys():
            items = cat_buckets.get(cname)
            if not items:
                continue
            sname = _safe_sheet_name(cname, used_sheets_lower)
            split_sheet_names.append(sname)
            ws_cat = wb.create_sheet(sname)
            _write_header(ws_cat, res_headers)
            for r_i, row in enumerate(items, 2):
                out_vals = [row['row_index']] + list(row['values']) + [
                    row['category'] or '',
                    row['status_label'],
                    row['matched_rule'],
                ]
                for c, v in enumerate(out_vals, 1):
                    cell = ws_cat.cell(r_i, c, v)
                    cell.font = _BODY_FONT
                    cell.border = _BORDER
            ws_cat.freeze_panes = 'A2'
            _auto_fit(ws_cat)

    ws_res.freeze_panes = 'A2'
    ws_pending.freeze_panes = 'A2'
    ws_stat.freeze_panes = 'A5'
    for ws in (ws_res, ws_pending, ws_stat):
        _auto_fit(ws)

    # 安全保存（默认不静默覆盖旧导出；若目标目录不可写则抛出明确权限异常供前端回退另存为）
    src_p = Path(path)
    if out_path is not None:
        final_out = Path(out_path)
        final_out.parent.mkdir(parents=True, exist_ok=True)
    else:
        target_dir = Path(out_dir) if out_dir is not None else src_p.parent
        target_dir.mkdir(parents=True, exist_ok=True)
        final_out = _resolve_non_clobber_path(target_dir, src_p.stem, overwrite=overwrite)

    try:
        wb.save(final_out)
    except PermissionError as e:
        stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        alt_out = final_out.parent / f"{src_p.stem}_分类结果_{stamp}.xlsx"
        try:
            wb.save(alt_out)
            final_out = alt_out
        except PermissionError as e2:
            raise PermissionError(f'目录无写入权限，请点击另存为选择其他保存目录：{final_out.parent}') from e2
    finally:
        wb.close()

    return {
        'out_path': str(final_out),
        'out_name': final_out.name,
        'summary': summary,
        'split_sheets': split_sheet_names,
    }
