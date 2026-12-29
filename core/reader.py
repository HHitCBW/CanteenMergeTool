# -*- coding: utf-8 -*-
"""采购清单源表读取与 .xls / 假 .xls 兼容转换模块（v1.3.9）。"""
import datetime
from html.parser import HTMLParser
from pathlib import Path
import re
import shutil
import tempfile
import openpyxl

_XLRD_ERR_MAP = {
    0x00: '#NULL!',
    0x07: '#DIV/0!',
    0x0F: '#VALUE!',
    0x17: '#REF!',
    0x1D: '#NAME?',
    0x24: '#NUM!',
    0x2A: '#N/A',
}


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


def detect_excel_format(path: Path) -> str:
    """基于文件头魔数探测真实表格格式，兼容业务系统导出的“假 .xls”（实为 xlsx 或 HTML 表格）。"""
    p = Path(path)
    sfx = p.suffix.lower()
    if sfx == '.csv':
        return 'csv'
    try:
        with open(p, 'rb') as f:
            head = f.read(64)
    except Exception:
        return 'xls' if sfx == '.xls' else 'xlsx'

    if head.startswith(b'PK\x03\x04'):
        return 'xlsx'
    if head.startswith(b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1'):
        return 'xls'
    stripped = head.lstrip(b'\xef\xbb\xbf \t\r\n')
    if stripped.startswith(b'<'):
        return 'html_xls'
    return 'xls' if sfx == '.xls' else 'xlsx'


class _HtmlTableParser(HTMLParser):
    """纯标准库 HTML 表格解析器，用于兼容国内 ERP/财务系统导出的 HTML 伪 .xls 文件。"""

    def __init__(self):
        super().__init__()
        self.tables = []
        self._cur_table = None
        self._cur_row = None
        self._in_cell = False
        self._buf = []

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == 'table':
            self._cur_table = []
        elif t == 'tr':
            if self._cur_table is None:
                self._cur_table = []
            self._cur_row = []
        elif t in ('td', 'th'):
            if self._cur_row is None:
                self._cur_row = []
            self._in_cell = True
            self._buf = []

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ('td', 'th') and self._in_cell:
            text = ''.join(self._buf).strip()
            self._cur_row.append(text)
            self._in_cell = False
            self._buf = []
        elif t == 'tr' and self._cur_row is not None:
            if any(x != '' for x in self._cur_row):
                self._cur_table.append(self._cur_row)
            self._cur_row = None
        elif t == 'table' and self._cur_table is not None:
            if self._cur_table:
                self.tables.append(self._cur_table)
            self._cur_table = None

    def handle_data(self, data):
        if self._in_cell:
            self._buf.append(data)


def read_html_xls_rows(path: Path):
    """读取 HTML 伪 .xls 文件中的所有表格，返回 [(sheet_name, rows), ...]。"""
    raw = Path(path).read_bytes()
    text = None
    for enc in ('utf-8-sig', 'gb18030', 'utf-8'):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw.decode('utf-8', errors='replace')
    parser = _HtmlTableParser()
    parser.feed(text)
    if not parser.tables:
        raise ValueError('未能从 HTML 伪 .xls 文件中解析出任何表格数据。')
    if len(parser.tables) == 1:
        return [(Path(path).stem[:28] or 'Sheet1', parser.tables[0])]
    return [(f'Sheet{i}', tbl) for i, tbl in enumerate(parser.tables, 1)]


def clean_xlrd_cell_value(cell, datemode: int):
    """清洗 xlrd 单元格值：正确处理日期、布尔值、错误码与整数型浮点（避免 1001 变成 1001.0）。"""
    v = cell.value
    if cell.ctype == 0:  # XL_CELL_EMPTY
        return None
    if cell.ctype == 2:  # XL_CELL_NUMBER
        if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
            return int(v)
        return v
    if cell.ctype == 3:  # XL_CELL_DATE
        import xlrd
        try:
            return datetime.datetime(*xlrd.xldate_as_tuple(v, datemode))
        except Exception:
            return v
    if cell.ctype == 4:  # XL_CELL_BOOLEAN
        return bool(v)
    if cell.ctype == 5:  # XL_CELL_ERROR
        return _XLRD_ERR_MAP.get(int(v), '#ERR!')
    return v


def to_xlsx_if_needed(path, workdir):
    """若源文件为旧版 .xls 或假 .xls（HTML / 改后缀的 xlsx），无损转为临时 .xlsx 并返回路径。"""
    p = Path(path)
    workdir = Path(workdir)
    fmt = detect_excel_format(p)
    if fmt == 'xlsx':
        if p.suffix.lower() != '.xlsx':
            out = workdir / (p.stem + '_converted.xlsx')
            shutil.copy2(p, out)
            return out
        return p

    if fmt == 'html_xls':
        tables = read_html_xls_rows(p)
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for sname, rows in tables:
            ws = wb.create_sheet(sname[:28])
            for r_i, row in enumerate(rows, 1):
                for c_i, val in enumerate(row, 1):
                    ws.cell(r_i, c_i, val)
        out = workdir / (p.stem + '_converted.xlsx')
        wb.save(out)
        wb.close()
        return out

    if fmt == 'xls':
        import xlrd
        book = xlrd.open_workbook(str(p))
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for sh in book.sheets():
            ws = wb.create_sheet(sh.name)
            for r in range(sh.nrows):
                for c in range(sh.ncols):
                    v = clean_xlrd_cell_value(sh.cell(r, c), book.datemode)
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

    若源文件为 .xls 或假 .xls，转换将在临时目录中完成并在读取结束后自动清理，不在用户目录残留临时文件。
    """
    p = Path(path)
    fmt = detect_excel_format(p)
    if fmt != 'xlsx' or p.suffix.lower() != '.xlsx':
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
