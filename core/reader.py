# -*- coding: utf-8 -*-
"""采购清单源表读取与 .xls 兼容转换模块（v1.3.8-stable）。"""
import datetime
from pathlib import Path
import re
import tempfile
import openpyxl


def _valid_date(year: int, month: int, day: int):
    try:
        datetime.date(year, month, day)
        return True
    except ValueError:
        return False


def sheet_date(name: str, default_year: int = None, target_max_month: int = None):
    """从工作表名解析标准日期 'YYYY.MM.DD'。

    支持格式：
    - 2025年3月9日 / 2025-03-09 / 2025.3.9 / 2025/03/09
    - 11月2日 / 11.2 / 11-02 / 11/2
    跨年推断：若未显式带年份、目标表最大月份为 12 月且当前工作表为 1~2 月，自动年份 +1。
    """
    s = str(name or '').strip()
    if not s:
        return None

    # 1. 带 4 位年份的中文日期：如 2025年3月9日
    m_full_cn = re.search(r'(\d{4})\D+(\d{1,2})月(\d{1,2})日', s)
    if m_full_cn:
        y, mo, d = int(m_full_cn.group(1)), int(m_full_cn.group(2)), int(m_full_cn.group(3))
        if _valid_date(y, mo, d):
            return f"{y:04d}.{mo:02d}.{d:02d}"

    # 2. 带 4 位年份的分隔符日期：如 2025-03-09 / 2025.3.9 / 2025/03/09
    m_full_sep = re.search(r'(?<!\d)(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?!\d)', s)
    if m_full_sep:
        y, mo, d = int(m_full_sep.group(1)), int(m_full_sep.group(2)), int(m_full_sep.group(3))
        if _valid_date(y, mo, d):
            return f"{y:04d}.{mo:02d}.{d:02d}"

    # 3. 无年份中文日期：如 11月2日
    m_cn = re.search(r'(\d{1,2})月(\d{1,2})日', s)
    mo = d = None
    if m_cn:
        mo, d = int(m_cn.group(1)), int(m_cn.group(2))
    else:
        # 4. 纯无年份分隔符日期：如 11.2 / 11-02 / 11/2（整表名主干匹配，避免误伤版本号）
        m_sep = re.match(r'^(\d{1,2})[-./](\d{1,2})(?:号|日)?$', s)
        if m_sep:
            mo, d = int(m_sep.group(1)), int(m_sep.group(2))

    if mo is None or d is None:
        return None

    yr = default_year if default_year is not None else datetime.date.today().year
    if default_year is not None and target_max_month == 12 and mo in (1, 2):
        yr += 1
    if not _valid_date(yr, mo, d):
        return None
    return f"{yr:04d}.{mo:02d}.{d:02d}"


def to_xlsx_if_needed(path, workdir):
    """若源文件为旧版 .xls，使用 xlrd 无损转为临时 .xlsx 工作簿并返回路径。"""
    p = Path(path)
    workdir = Path(workdir)
    if p.suffix.lower() == '.xls':
        import xlrd
        book = xlrd.open_workbook(str(p))
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for sh in book.sheets():
            ws = wb.create_sheet(sh.name)
            for r in range(sh.nrows):
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    v = cell.value
                    if cell.ctype == 3:  # Excel date serial
                        try:
                            v = datetime.datetime(*xlrd.xldate_as_tuple(v, book.datemode))
                        except Exception:
                            pass
                    ws.cell(r + 1, c + 1, v)
        out = workdir / (p.stem + '_converted.xlsx')
        wb.save(out)
        wb.close()
        return out
    return p


def _parse_seq(val) -> bool:
    if val is None:
        return False
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return val > 0 and float(val).is_integer()
    return bool(re.match(r'^\d+(?:\.0+)?$', str(val).strip()))


def read_source(path, workdir, default_year: int = None, target_max_month: int = None, skipped_sheets: list = None):
    """读取采购清单所有日期工作表的明细行，返回标准字典列表。

    若源文件为 .xls，转换将在临时目录中完成并在读取结束后自动清理，不在用户目录残留临时文件。
    """
    p = Path(path)
    if p.suffix.lower() == '.xls':
        with tempfile.TemporaryDirectory(prefix='canteen_xls_') as td:
            converted = to_xlsx_if_needed(p, Path(td))
            return _read_xlsx_rows(converted, default_year, target_max_month, skipped_sheets)
    return _read_xlsx_rows(p, default_year, target_max_month, skipped_sheets)


def _read_xlsx_rows(xlsx_path: Path, default_year: int, target_max_month: int, skipped_sheets: list):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    rows = []
    try:
        for ws in wb.worksheets:
            d = sheet_date(ws.title, default_year=default_year, target_max_month=target_max_month)
            if not d:
                if skipped_sheets is not None:
                    skipped_sheets.append(ws.title)
                continue
            for r in range(4, ws.max_row + 1):
                a = ws.cell(r, 1).value
                n = ws.cell(r, 2).value
                if a is None or n is None:
                    continue
                if not _parse_seq(a):
                    continue
                name_str = str(n).strip()
                if not name_str:
                    continue
                rows.append({
                    'date': d,
                    'sheet': ws.title,
                    'source_row': r,
                    'name': name_str,
                    'spec': ws.cell(r, 3).value,
                    'unit': ws.cell(r, 4).value,
                    'qty': ws.cell(r, 5).value,
                    'price': ws.cell(r, 6).value,
                    'raw_amount': ws.cell(r, 7).value,
                })
    finally:
        wb.close()
    return rows
