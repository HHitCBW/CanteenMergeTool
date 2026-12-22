# -*- coding: utf-8 -*-
"""采购清单源表读取与 .xls 兼容转换模块。"""
import datetime
from pathlib import Path
import re
import openpyxl


def sheet_date(name: str, default_year: int = None):
    """从工作表名解析日期（如 '11月2日' -> '2026.11.02'）；支持工作表自带年份或默认取当前年份。"""
    m_full = re.search(r'(\d{4})\D+(\d{1,2})月(\d{1,2})日', name)
    if m_full:
        return f"{int(m_full.group(1)):04d}.{int(m_full.group(2)):02d}.{int(m_full.group(3)):02d}"
    m = re.search(r'(\d{1,2})月(\d{1,2})日', name)
    if not m:
        return None
    yr = default_year if default_year is not None else datetime.date.today().year
    return f"{yr:04d}.{int(m.group(1)):02d}.{int(m.group(2)):02d}"


def to_xlsx_if_needed(path, workdir):
    """若源文件为旧版 .xls，使用 xlrd 无损转为临时 .xlsx 工作簿。"""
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


def read_source(path, workdir, default_year: int = None):
    """读取采购清单所有日期工作表的明细行，返回标准字典列表。"""
    p = to_xlsx_if_needed(path, workdir)
    wb = openpyxl.load_workbook(p, data_only=True)
    rows = []
    for ws in wb.worksheets:
        d = sheet_date(ws.title, default_year=default_year)
        if not d:
            continue
        for r in range(4, ws.max_row + 1):
            a = ws.cell(r, 1).value
            n = ws.cell(r, 2).value
            if a is None or n is None:
                continue
            if not re.match(r'^\d+$', str(a).strip()):
                continue
            rows.append({
                'date': d,
                'name': str(n).strip(),
                'spec': ws.cell(r, 3).value,
                'unit': ws.cell(r, 4).value,
                'qty': ws.cell(r, 5).value,
                'price': ws.cell(r, 6).value,
            })
    wb.close()
    return rows
