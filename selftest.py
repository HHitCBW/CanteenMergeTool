# -*- coding: utf-8 -*-
"""分层单元测试：验证 core.rules / core.reader / core.writer / storage.StateStore。"""
import tempfile
from pathlib import Path
import openpyxl

from core.rules import CATS, classify
from core.reader import sheet_date
from core.writer import merge_with_stats
from storage import StateStore


def test_rules():
    assert classify('未知测试菜品', {}, {'未知测试菜品': '蔬菜类'}) == '蔬菜类'
    assert classify('香葱', {'香葱': '肉类'}, {}) == '肉类'  # 历史映射优先于关键词
    assert classify('鸡米花', {}, {}) == '肉类'
    assert classify('鲜木耳', {}, {}) == '蔬菜类'
    assert classify('冰镇可乐', {}, {}) == '水果酸奶酒水'
    assert classify('纯未知物料XYZ', {}, {}) is None


def test_reader_date():
    assert sheet_date('11月2日', default_year=2027) == '2027.11.02'
    assert sheet_date('2025年3月9日') == '2025.03.09'
    assert sheet_date('汇总说明') is None


def test_storage():
    with tempfile.TemporaryDirectory(prefix='canteen_store_test_') as td:
        p = Path(td) / 'state.json'
        st = StateStore(p)
        st.save_ui_pref('linear', True)
        st.set_custom_rule('手撕包菜', '蔬菜类')
        for i in range(25):
            st.append_history({'idx': i}, limit=20)

        st2 = StateStore(p)
        snap = st2.snapshot()
        assert snap['theme'] == 'linear' and snap['dark'] is True
        assert snap['custom_rules']['手撕包菜'] == '蔬菜类'
        assert len(snap['history']) == 20 and snap['history'][0]['idx'] == 24
        st2.delete_custom_rule('手撕包菜')
        assert '手撕包菜' not in st2.custom_rules()


def test_writer_merge():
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
            for c, h in enumerate(['序号', '名称', '规格', '单位', '数量', '单价', '金额', '送货日期'], 1):
                ws.cell(3, c, h)
            for i, (n, u, q, p) in enumerate(rows, 1):
                r = 3 + i
                for c, v in enumerate([i, n, '\\', u, q, p, f'=E{r}*F{r}', '2026.10.8'], 1):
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
        assert out and out.exists()
        assert stats['total_rows'] == 6
        assert stats['counts']['水果酸奶酒水'] == 2
        assert abs(stats['total_amount'] - 211.5) < 1e-6

        wb2 = openpyxl.load_workbook(out, data_only=False)
        ws_rice = wb2['米面粮油调料类']
        assert 'H6:I6' in {str(x) for x in ws_rice.merged_cells.ranges}
        assert ws_rice.cell(6, 7).value == '=E6*F6'
        assert ws_rice.cell(6, 2).font.sz == 14
        wb2.close()
        print('ALL SELFTESTS PASS:', stats)


if __name__ == '__main__':
    test_rules()
    test_reader_date()
    test_storage()
    test_writer_merge()
