# -*- coding: utf-8 -*-
"""分层单元测试（v1.3.8-stable）：验证规则防误伤、日期跨年、表尾合计行、重复防呆、原子持久化等。"""
from pathlib import Path
import tempfile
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
    # v1.3.8 防误伤与品名归一化测试
    assert classify('西瓜', {}, {}) == '水果酸奶酒水'
    assert classify('甜瓜(本地)', {}, {}) == '水果酸奶酒水'
    assert classify('牛油果', {}, {}) == '水果酸奶酒水'
    assert classify('鸡毛菜（净重500g）', {}, {}) == '蔬菜类'
    assert classify('保鲜大白菜', {}, {}) == '蔬菜类'
    assert classify('保鲜膜', {}, {}) == '易耗品类'


def test_reader_date():
    assert sheet_date('11月2日', default_year=2027) == '2027.11.02'
    assert sheet_date('2025年3月9日') == '2025.03.09'
    assert sheet_date('2026-04-05') == '2026.04.05'
    assert sheet_date('11.2', default_year=2026) == '2026.11.02'
    assert sheet_date('11-08', default_year=2026) == '2026.11.08'
    # 跨年推断：目标表最大月份为 12 月，源表为 1 月自动年份 +1
    assert sheet_date('1月3日', default_year=2025, target_max_month=12) == '2026.01.03'
    assert sheet_date('汇总说明') is None
    assert sheet_date('13.40', default_year=2026) is None


def test_storage():
    with tempfile.TemporaryDirectory(prefix='canteen_store_test_') as td:
        p = Path(td) / 'state.json'
        st = StateStore(p)
        st.save_ui_pref('linear', True)
        st.set_custom_rule('手撕包菜', '蔬菜类')
        for i in range(25):
            st.append_history({'idx': i}, limit=20)

        # 导出与重新导入验证
        exp = Path(td) / 'backup.json'
        assert st.export_rules_file(exp) == 1

        st2 = StateStore(p)
        snap = st2.snapshot()
        assert snap['theme'] == 'linear' and snap['dark'] is True
        assert snap['custom_rules']['手撕包菜'] == '蔬菜类'
        assert len(snap['history']) == 20 and snap['history'][0]['idx'] == 24
        st2.delete_custom_rule('手撕包菜')
        assert '手撕包菜' not in st2.custom_rules()

        added, rules = st2.import_rules_file(exp)
        assert added == 1 and rules['手撕包菜'] == '蔬菜类'


def _make_target_workbook(path: Path, with_summary_row: bool = False, padded_date: bool = False):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    dt_str = '2026.10.08' if padded_date else '2026.10.8'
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
            for c, v in enumerate([i, n, '\\', u, q, p, f'=E{r}*F{r}', dt_str], 1):
                cell = ws.cell(r, c, v)
                cell.font = openpyxl.styles.Font(name='宋体', sz=14)
            if cat == '米面粮油调料类':
                ws.cell(r, 8).font = openpyxl.styles.Font(name='宋体', sz=11)
                ws.merge_cells(f'H{r}:I{r}')
        if with_summary_row:
            sr = 4 + len(rows)
            ws.cell(sr, 2, '合计')
            ws.cell(sr, 7, f'=SUM(G4:G{sr - 1})')
    wb.save(path)
    wb.close()


def _make_source_workbook(path: Path, sheets_data: list):
    swb = openpyxl.Workbook()
    swb.remove(swb.active)
    for dname, rows in sheets_data:
        ws = swb.create_sheet(dname)
        for c, h in enumerate(['序号', '名称', '规格', '单位', '数量', '单价', '金额'], 1):
            ws.cell(3, c, h)
        for i, row in enumerate(rows, 1):
            n, u, q, p = row[:4]
            amt = row[4] if len(row) > 4 else f'=E{3 + i}*F{3 + i}'
            r = 3 + i
            for c, v in enumerate([i, n, '\\', u, q, p, amt], 1):
                ws.cell(r, c, v)
    swb.save(path)
    swb.close()


def test_writer_merge_and_hardening():
    with tempfile.TemporaryDirectory(prefix='canteen_merge_test_') as td:
        work = Path(td)
        tgt = work / '示例目标表.xlsx'
        _make_target_workbook(tgt, with_summary_row=True, padded_date=True)

        src = work / '示例采购清单.xlsx'
        _make_source_workbook(src, [
            ('汇总说明', []),
            ('11月2日 ', [('香葱', '斤', 2, 6), ('牛肉', '斤', 3, 42), ('一次性手套', '包', 2, 10), ('桔子', '斤', 4, 6)]),
            ('11.3', [('苹果', '斤', 5, 5), ('米粉', '斤', 3, 1.5, 99.0)]),  # 故意制造金额差异提醒
        ])

        logs = []
        out, unknown, stats = merge_with_stats(str(src), str(tgt), work, {}, logs.append, duplicate_policy='ask')
        assert unknown is None, f'Expected no unknown items, got {unknown}'
        assert out and out.exists()
        assert stats['total_rows'] == 6
        assert stats['counts']['水果酸奶酒水'] == 2
        assert abs(stats['total_amount'] - 211.5) < 1e-6
        assert '汇总说明' in stats['skipped_sheets']
        assert len(stats['amount_warnings']) == 1

        # 校验合计行被安全下移且 SUM 公式范围自动扩展
        wb2 = openpyxl.load_workbook(out, data_only=False)
        ws_rice = wb2['米面粮油调料类']
        assert 'H6:I6' in {str(x) for x in ws_rice.merged_cells.ranges}
        assert ws_rice.cell(6, 7).value == '=E6*F6'
        assert ws_rice.cell(6, 8).value == '2026.11.03'  # 两位补零延续
        assert ws_rice.cell(7, 2).value == '合计'
        assert ws_rice.cell(7, 7).value == '=SUM(G4:G6)'
        wb2.close()

        # 校验重复合并防呆：再次用同一源表合并到已合并结果
        out_dup, unk_dup, dup_info = merge_with_stats(str(src), str(out), work, {}, duplicate_policy='ask')
        assert out_dup is None and unk_dup is None and 'duplicates' in dup_info
        assert dup_info['duplicates']['exact_count'] == 6

        # 校验跳过重复项模式
        out_skip, _, st_skip = merge_with_stats(str(src), str(out), work, {}, duplicate_policy='skip')
        assert out_skip and st_skip['total_rows'] == 0 and st_skip['skipped_duplicates'] == 6

        # 校验未分类品名暂缓跳过模式（不再死循环）
        src_unk = work / '含新品名清单.xlsx'
        _make_source_workbook(src_unk, [('11月5日', [('香葱', '斤', 1, 6), ('神秘新品X', '份', 2, 10)])])
        out_u1, unk_u1, _ = merge_with_stats(str(src_unk), str(tgt), work, {}, skip_unknown=False)
        assert out_u1 is None and unk_u1 == ['神秘新品X']
        out_u2, unk_u2, st_u2 = merge_with_stats(str(src_unk), str(tgt), work, {}, skip_unknown=True)
        assert out_u2 and unk_u2 is None and st_u2['total_rows'] == 1 and st_u2['skipped_unknown'] == ['神秘新品X']

        print('ALL v1.3.8-stable SELFTESTS PASS:', stats)


if __name__ == '__main__':
    test_rules()
    test_reader_date()
    test_storage()
    test_writer_merge_and_hardening()
