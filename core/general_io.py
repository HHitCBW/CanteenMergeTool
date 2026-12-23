# -*- coding: utf-8 -*-
"""通用 Excel 探测、分类预览与三表/分表导出模块（v1.3.8-beta）。

兼容 .xls / .xlsx，绝不修改原始输入文件；导出默认包含：
- Sheet 1: 分类结果（保留原始行号与全部原始列，追加 自动分类 / 匹配状态 / 命中规则）
- Sheet 2: 待处理清单（集中列出规则冲突与未匹配记录，附带冲突候选或离线推荐）
- Sheet 3: 分类统计（品类计数、占比、自动覆盖率与冲突/未匹配统计）
- 可选: 按分类自动拆分独立工作表（split_sheets=True）
"""
from collections import Counter
from contextlib import contextmanager
import datetime
from pathlib import Path
import re
import tempfile
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.engine import ClassificationEngine
from core.reader import to_xlsx_if_needed

_HEADER_HINTS = ('品名', '名称', '商品', '物料', '货品', '项目', '菜名', '物资', '摘要', 'name', 'item', 'product', 'title')
_SHEET_INVALID_RE = re.compile(r'[\\/*?:\[\]]')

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


@contextmanager
def _open_workbook_any(path, data_only: bool = True):
    """兼容打开 .xls 与 .xlsx；若为 .xls 则在自动清理的临时目录中无损转换。"""
    p = Path(path)
    if p.suffix.lower() == '.xls':
        with tempfile.TemporaryDirectory(prefix='general_xls_') as td:
            conv = to_xlsx_if_needed(p, Path(td))
            wb = openpyxl.load_workbook(conv, data_only=data_only)
            try:
                yield wb
            finally:
                wb.close()
    else:
        wb = openpyxl.load_workbook(p, data_only=data_only)
        try:
            yield wb
        finally:
            wb.close()


def _detect_header_row(ws) -> Tuple[int, List[dict], int]:
    """在前 10 行中自动探测表头行及推荐分类列。"""
    max_scan = min(ws.max_row or 1, 10)
    max_col = min(ws.max_column or 1, 50)

    best_row = 1
    best_score = -1
    for r in range(1, max_scan + 1):
        vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        non_empty = [str(v).strip() for v in vals if v is not None and str(v).strip() != '']
        if not non_empty:
            continue
        str_cnt = sum(1 for v in vals if isinstance(v, str) and v.strip())
        hint_hits = sum(
            1 for s in non_empty
            if any(h in s.lower() for h in _HEADER_HINTS)
        )
        # 表头行通常文本列数多且命中常见表头关键字
        score = str_cnt * 2 + hint_hits * 8
        if len(non_empty) == 1 and max_col > 2:
            score -= 5  # 很可能是单格大标题行
        if score > best_score:
            best_score = score
            best_row = r

    columns = []
    rec_col = 1
    rec_score = -1
    for c in range(1, max_col + 1):
        v = ws.cell(best_row, c).value
        col_letter = get_column_letter(c)
        label = str(v).strip() if v is not None and str(v).strip() else f'列 {col_letter}'
        # 跳过完全空白的尾部冗余列
        has_data = v is not None and str(v).strip() != ''
        if not has_data:
            for rr in range(best_row + 1, min((ws.max_row or 1) + 1, best_row + 15)):
                if ws.cell(rr, c).value is not None and str(ws.cell(rr, c).value).strip() != '':
                    has_data = True
                    break
        if not has_data:
            continue
        columns.append({'col': c, 'letter': col_letter, 'name': label})

        # 推荐分类列评分
        low = label.lower()
        c_score = 0
        for idx, h in enumerate(_HEADER_HINTS):
            if h in low:
                c_score = max(c_score, 100 - idx)
        if c_score > rec_score:
            rec_score = c_score
            rec_col = c

    if not columns:
        columns = [{'col': 1, 'letter': 'A', 'name': '列 A'}]
        rec_col = 1
    elif rec_score <= 0:
        rec_col = columns[0]['col']

    return best_row, columns, rec_col


def inspect_excel(path: str) -> dict:
    """探测任意 .xls/.xlsx 文件的工作表、表头行、列信息与样例数据。"""
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f'找不到文件：{path}')

    sheets = []
    with _open_workbook_any(p, data_only=True) as wb:
        for ws in wb.worksheets:
            hdr_row, columns, rec_col = _detect_header_row(ws)
            col_indices = [c['col'] for c in columns]
            data_rows = 0
            samples = []
            for r in range(hdr_row + 1, (ws.max_row or hdr_row) + 1):
                vals = [ws.cell(r, c).value for c in col_indices]
                if all(v is None or str(v).strip() == '' for v in vals):
                    continue
                data_rows += 1
                if len(samples) < 5:
                    samples.append({
                        'row_index': r,
                        'values': ['' if v is None else str(v) for v in vals],
                    })
            sheets.append({
                'name': ws.title,
                'header_row': hdr_row,
                'columns': columns,
                'recommended_col': rec_col,
                'data_rows': data_rows,
                'samples': samples,
            })

    if not sheets:
        raise ValueError('该 Excel 文件不包含任何工作表。')

    # 默认优先选择数据行最多的工作表
    default_sheet = max(sheets, key=lambda s: s['data_rows'])['name']
    return {
        'file_name': p.name,
        'file_path': str(p),
        'default_sheet': default_sheet,
        'sheets': sheets,
    }


def _read_sheet_table(path: str, sheet_name: str, header_row: int):
    with _open_workbook_any(path, data_only=True) as wb:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f'工作表不存在：{sheet_name}')
        ws = wb[sheet_name]
        header_row = max(1, int(header_row))
        max_col = ws.max_column or 1

        # 确定有效列集合（表头或数据有内容）
        valid_cols = []
        for c in range(1, max_col + 1):
            hv = ws.cell(header_row, c).value
            if hv is not None and str(hv).strip() != '':
                valid_cols.append(c)
                continue
            for r in range(header_row + 1, min((ws.max_row or header_row) + 1, header_row + 50)):
                if ws.cell(r, c).value is not None and str(ws.cell(r, c).value).strip() != '':
                    valid_cols.append(c)
                    break
        if not valid_cols:
            valid_cols = [1]

        headers = []
        for c in valid_cols:
            hv = ws.cell(header_row, c).value
            lbl = str(hv).strip() if hv is not None and str(hv).strip() else f'列 {get_column_letter(c)}'
            headers.append({'col': c, 'letter': get_column_letter(c), 'name': lbl})

        records = []
        for r in range(header_row + 1, (ws.max_row or header_row) + 1):
            vals = [ws.cell(r, c).value for c in valid_cols]
            if all(v is None or str(v).strip() == '' for v in vals):
                continue
            records.append((r, vals))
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
    """对指定工作表与字段运行通用规则分类，返回完整预览结构（不写文件）。"""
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
        raw_text = '' if raw_val is None else str(raw_val).strip()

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


def _auto_fit(ws, min_width=10, max_width=36):
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        best = min_width
        for r in range(1, min(ws.max_row + 1, 300)):
            v = ws.cell(r, col_idx).value
            if v is None:
                continue
            s = str(v)
            w = sum(2 if ord(ch) > 127 else 1 for ch in s) + 3
            if w > best:
                best = w
        ws.column_dimensions[letter].width = min(best, max_width)


def _safe_sheet_name(name: str, used: set) -> str:
    clean = _SHEET_INVALID_RE.sub('_', str(name or '未命名')).strip() or '未命名'
    clean = clean[:28]
    cand = clean
    idx = 2
    while cand in used:
        cand = f"{clean[:25]}_{idx}"
        idx += 1
    used.add(cand)
    return cand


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
    used_sheets = {'分类结果', '待处理清单', '分类统计'}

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
            sname = _safe_sheet_name(cname, used_sheets)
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

    # 安全另存为新文件（不覆盖源文件，遇占用自动加时间戳）
    src_p = Path(path)
    target_dir = Path(out_dir) if out_dir is not None else src_p.parent
    target_dir.mkdir(parents=True, exist_ok=True)
    default_out = target_dir / f"{src_p.stem}_分类结果.xlsx"
    try:
        wb.save(default_out)
        out_path = default_out
    except PermissionError:
        stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        out_path = target_dir / f"{src_p.stem}_分类结果_{stamp}.xlsx"
        wb.save(out_path)
    finally:
        wb.close()

    return {
        'out_path': str(out_path),
        'out_name': out_path.name,
        'summary': summary,
        'split_sheets': split_sheet_names,
    }
