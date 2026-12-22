# -*- coding: utf-8 -*-
"""自造脱敏最小测试表格，验证 merge_core.py 合并与统计逻辑（零外部文件依赖）。"""
import tempfile
from pathlib import Path
import openpyxl
from merge_core import CATS, merge_with_stats


def run_selftest():
    with tempfile.TemporaryDirectory(prefix='canteen_merge_test_') as td:
        work = Path(td)
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        sample = {
            '蔬菜类': [('香葱', '斤', 1, 6)],
            '肉类': [('鸡蛋', '斤', 2, 7)],
            '米面粮油调料类': [('米粉', '斤', 5, 1.5), ('圆粉', '斤', 4, 2.8)],
            '易耗品类': [('卷纸', '包', 1, 10)],
            '水果酸奶酒水': [('苹果', '斤', 3, 5)],
        }
        for cat, rows in sample.items():
            ws = wb.create_sheet(cat)
            ws.cell(1, 1, '示例农产品配送有限公司送货单')
            ws.cell(2, 1, '收货单位：示例食堂')
            heads = ['序号', '名称', '规格', '单位', '数量', '单价', '金额', '送货日期']
            for c, h in enumerate(heads, 1):
                ws.cell(3, c, h)
            for i, (n, u, q, p) in enumerate(rows, 1):
                r = 3 + i
                vals = [i, n, '\\', u, q, p, f'=E{r}*F{r}', '2026.10.8']
                for c, v in enumerate(vals, 1):
                    cell = ws.cell(r, c, v)
                    cell.font = openpyxl.styles.Font(name='宋体', sz=14)
                if cat == '米面粮油调料类':
                    ws.cell(r, 8).font = openpyxl.styles.Font(name='宋体', sz=11)
                    ws.merge_cells(f'H{r}:I{r}')
        tgt = work / '示例目标表.xlsx'
        wb.save(tgt)

        swb = openpyxl.Workbook()
        swb.remove(swb.active)
        source_data = [
            ('11月2日 ', [('香葱', '斤', 2, 6), ('牛肉', '斤', 3, 42), ('一次性手套', '包', 2, 10), ('桔子', '斤', 4, 6)]),
            ('11月3日 ', [('苹果', '斤', 5, 5), ('米粉', '斤', 3, 1.5)]),
        ]
        for dname, rows in source_data:
            ws = swb.create_sheet(dname)
            for c, h in enumerate(['序号', '名称', '规格', '单位', '数量', '单价', '金额'], 1):
                ws.cell(3, c, h)
            for i, (n, u, q, p) in enumerate(rows, 1):
                r = 3 + i
                for c, v in enumerate([i, n, '\\', u, q, p, f'=E{r}*F{r}'], 1):
                    ws.cell(r, c, v)
        src = work / '示例采购清单.xlsx'
        swb.save(src)

        logs = []
        out, unknown, stats = merge_with_stats(str(src), str(tgt), work, {}, logs.append)
        assert unknown is None, f'Expected no unknown items, got {unknown}'
        assert out and out.exists(), 'Output xlsx not created'
        assert stats['total_rows'] == 6, f"Expected 6 rows, got {stats['total_rows']}"
        assert stats['counts']['水果酸奶酒水'] == 2, f"Expected 2 fruit/drink rows, got {stats['counts']}"
        assert abs(stats['total_amount'] - (12 + 126 + 20 + 24 + 25 + 4.5)) < 1e-6

        wb2 = openpyxl.load_workbook(out, data_only=False)
        ws_rice = wb2['米面粮油调料类']
        merged_ranges = {str(x) for x in ws_rice.merged_cells.ranges}
        assert 'H6:I6' in merged_ranges, f'Missing H6:I6 merge: {merged_ranges}'
        assert ws_rice.cell(6, 7).value == '=E6*F6'
        assert ws_rice.cell(6, 2).font.sz == 14
        wb2.close()
        print('SELFTEST PASS:', stats)


if __name__ == '__main__':
    run_selftest()
