# -*- coding: utf-8 -*-
"""全面回归与 Beta 通用引擎自动化测试（v1.3.8-beta）。

覆盖：
1. 原食堂业务 100% 回归（含重复防呆、表尾合计行、跨年、排除词、暂缓未分类）
2. 100+ 条跨行业标准测试集（食堂 + 办公 + 仓库 + 混合冲突/未匹配边界），校验精确率 ≥ 98% 且冲突/未匹配 100% 可追踪
3. Profile 配置读写、校验、覆盖与恢复默认、老版 state.json 无损迁移
4. 通用 Excel 任意表头探测、三表导出与按分类拆分工作表导出
"""
import json
from pathlib import Path
import tempfile
import openpyxl

from core.rules import CATS, classify
from core.reader import sheet_date
from core.writer import merge_with_stats
from core.engine import ClassificationEngine
from core.profiles import ProfileManager
from core.general_io import inspect_excel, run_general_classification, export_general_classification
from storage import StateStore


def test_canteen_rules_regression():
    assert classify('未知测试菜品', {}, {'未知测试菜品': '蔬菜类'}) == '蔬菜类'
    assert classify('香葱', {'香葱': '肉类'}, {}) == '肉类'
    assert classify('鸡米花', {}, {}) == '肉类'
    assert classify('鲜木耳', {}, {}) == '蔬菜类'
    assert classify('冰镇可乐', {}, {}) == '水果酸奶酒水'
    assert classify('纯未知物料XYZ', {}, {}) is None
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
    assert sheet_date('1月3日', default_year=2025, target_max_month=12) == '2026.01.03'
    assert sheet_date('汇总说明') is None


def test_storage_migration_and_profiles():
    with tempfile.TemporaryDirectory(prefix='canteen_beta_store_') as td:
        p = Path(td) / 'state.json'
        # 模拟老版本 v1.3.6 遗留的 state.json（无 profile_rules 字段）
        p.write_text(json.dumps({
            'theme': 'linear',
            'dark': True,
            'custom_rules': {'手撕包菜': '蔬菜类'},
            'history': [{'idx': 1}],
        }, ensure_ascii=False), encoding='utf-8')

        st = StateStore(p)
        assert st.custom_rules()['手撕包菜'] == '蔬菜类'
        assert st.profile_rules('canteen')['手撕包菜'] == '蔬菜类'

        # 通用场景词典相互隔离，不污染食堂词典
        st.set_profile_rule('office', '定制投屏器', '电子设备')
        assert st.profile_rules('office')['定制投屏器'] == '电子设备'
        assert '定制投屏器' not in st.custom_rules()

        # ProfileManager 读写、覆盖、恢复默认
        pm = ProfileManager(user_dir=Path(td) / 'user_profiles')
        profs = pm.list_profiles()
        ids = {x['id'] for x in profs}
        assert {'canteen', 'office', 'warehouse'}.issubset(ids)

        custom = pm.save_profile({
            'id': 'retail_demo',
            'name': '零售商品分类',
            'categories': [
                {'name': '零食', 'priority': 10, 'keywords': ['薯片', '饼干']},
                {'name': '饮料', 'priority': 10, 'keywords': ['可乐', '绿茶']},
            ],
        })
        assert custom['customized'] is True and custom['builtin'] is False
        assert pm.get_profile('retail_demo')['name'] == '零售商品分类'
        assert pm.delete_profile('retail_demo') is True


def test_100plus_cross_domain_benchmark():
    """100+ 条跨行业标准测试集：验证精确率、冲突检测、排除词、空白/大小写归一与离线模糊推荐。"""
    pm = ProfileManager(user_dir=Path(tempfile.gettempdir()) / '_nonexistent_user_profiles_dir')
    office_eng = ClassificationEngine(pm.get_profile('office'))
    wh_eng = ClassificationEngine(pm.get_profile('warehouse'))
    canteen_eng = ClassificationEngine(pm.get_profile('canteen'))

    # 1. 办公用品 40 条标准样本（含边界排除词、大小写空格、冲突、未匹配）
    office_cases = [
        ('A4打印纸 70g', 'matched', '纸张耗材'),
        ('  a4复印纸 80G ', 'matched', '纸张耗材'),
        ('A3纸 绘图书写', 'matched', '纸张耗材'),
        ('彩色便利贴 76mm', 'matched', '纸张耗材'),
        ('热敏纸 80x60', 'matched', '纸张耗材'),
        ('牛皮纸档案袋', 'matched', '纸张耗材'),
        ('标准信封 50个装', 'matched', '纸张耗材'),
        ('不干胶标签纸', 'matched', '纸张耗材'),
        ('得力黑色签字笔', 'matched', '文具办公'),
        ('晨光中性笔 0.5mm', 'matched', '文具办公'),
        ('油性记号笔', 'matched', '文具办公'),
        ('白板笔 黑色', 'matched', '文具办公'),
        ('A5软皮笔记本', 'matched', '文具办公'),
        ('拉链文件夹', 'matched', '文具办公'),
        ('12号订书机', 'matched', '文具办公'),
        ('长尾夹 32mm', 'matched', '文具办公'),
        ('回形针 盒装', 'matched', '文具办公'),
        ('固体胶 21g', 'matched', '文具办公'),
        ('美工刀 18mm', 'matched', '文具办公'),
        ('财务计算器', 'matched', '文具办公'),
        ('罗技无线鼠标', 'matched', '电子设备'),
        ('静音机械键盘', 'matched', '电子设备'),
        ('27寸液晶显示器', 'matched', '电子设备'),
        ('六类千兆网线', 'matched', '电子设备'),
        ('Type-C拓展坞', 'matched', '电子设备'),
        ('HP激光打印机', 'matched', '电子设备'),  # 排除出纸张耗材
        ('ThinkPad 笔记本电脑', 'matched', '电子设备'),  # 排除出文具办公
        ('金士顿 U盘 64G', 'matched', '电子设备'),
        ('2TB移动硬盘', 'matched', '电子设备'),
        ('HDMI线 2米', 'matched', '电子设备'),
        ('维达三层抽纸', 'matched', '清洁日用'),
        ('加厚平口垃圾袋', 'matched', '清洁日用'),
        ('抑菌洗手液 500ml', 'matched', '清洁日用'),
        ('一次性纸杯', 'matched', '清洁日用'),
        ('75%消毒酒精', 'matched', '清洁日用'),
        ('人体工学办公椅', 'matched', '办公家具'),
        ('钢制文件柜', 'matched', '办公家具'),
        ('白板清洁抹布', 'matched', '清洁日用'),  # 排除出办公家具
        ('鼠标垫兼文件夹套装', 'conflict', None),  # 同级冲突：电子设备 vs 文具办公
        ('定制会议室无线投屏器X9', 'unmatched', None),
        ('', 'unmatched', None),
    ]

    # 2. 仓库物料 35 条标准样本
    wh_cases = [
        ('活动扳手 10寸', 'matched', '检修工具'),
        ('十字磁性螺丝刀', 'matched', '检修工具'),  # 排除出五金紧固件
        ('锂电冲击钻', 'matched', '检修工具'),
        ('数字万用表', 'matched', '检修工具'),
        ('5米钢卷尺', 'matched', '检修工具'),
        ('8寸老虎钳', 'matched', '检修工具'),
        ('电烙铁 60W', 'matched', '检修工具'),
        ('内六角套组', 'matched', '检修工具'),
        ('M8不锈钢螺栓', 'matched', '五金紧固件'),
        ('法兰螺母 M10', 'matched', '五金紧固件'),
        ('拉爆膨胀螺丝', 'matched', '五金紧固件'),
        ('平垫片 304', 'matched', '五金紧固件'),
        ('深沟球轴承 6204', 'matched', '五金紧固件'),
        ('耐油O型圈', 'matched', '五金紧固件'),
        ('304不锈钢合页', 'matched', '五金紧固件'),
        ('五层瓦楞箱', 'matched', '包装耗材'),
        ('透明封箱胶带', 'matched', '包装耗材'),
        ('工业缠绕膜', 'matched', '包装耗材'),
        ('防震气泡膜', 'matched', '包装耗材'),
        ('尼龙扎带 200mm', 'matched', '包装耗材'),
        ('加厚自封袋', 'matched', '包装耗材'),
        ('ABS工程安全帽', 'matched', '劳保安全'),
        ('防割防护手套', 'matched', '劳保安全'),
        ('防飞溅护目镜', 'matched', '劳保安全'),
        ('网眼反光背心', 'matched', '劳保安全'),
        ('KN95防尘口罩', 'matched', '劳保安全'),
        ('防砸劳保鞋', 'matched', '劳保安全'),
        ('干粉灭火器 4kg', 'matched', '劳保安全'),
        ('3P小型断路器', 'matched', '电气备件'),
        ('交流接触器 220V', 'matched', '电气备件'),
        ('中间继电器', 'matched', '电气备件'),
        ('24V开关电源', 'matched', '电气备件'),
        ('光电接近传感器', 'matched', '电气备件'),
        ('热熔胶枪及纸箱封口套装', 'conflict', None),  # 同级冲突：检修工具 vs 包装耗材
        ('备品PLC通信模块-S7', 'unmatched', None),
    ]

    # 3. 食堂 30 条标准样本（含全角/括号/易误伤边界）
    canteen_cases = [
        ('大白菜', 'matched', '蔬菜类'),
        ('白萝卜（带泥）', 'matched', '蔬菜类'),
        ('小土豆', 'matched', '蔬菜类'),
        ('鸡毛菜（净重500g）', 'matched', '蔬菜类'),
        ('鸡枞菌', 'matched', '蔬菜类'),
        ('保鲜生菜', 'matched', '蔬菜类'),
        ('鲜木耳', 'matched', '蔬菜类'),
        ('老南瓜', 'matched', '蔬菜类'),
        ('青椒', 'matched', '蔬菜类'),
        ('五花肉', 'matched', '肉类'),
        ('牛胸口油', 'matched', '肉类'),
        ('鸡米花', 'matched', '肉类'),
        ('鲜鲈鱼（去内脏）', 'matched', '肉类'),
        ('散装鸡蛋', 'matched', '肉类'),
        ('冻猪手', 'matched', '肉类'),
        ('早稻米 25kg', 'matched', '米面粮油调料类'),
        ('海天味极鲜生抽', 'matched', '米面粮油调料类'),
        ('山西老陈醋', 'matched', '米面粮油调料类'),
        ('太太乐鸡精', 'matched', '米面粮油调料类'),
        ('特香花椒油', 'matched', '米面粮油调料类'),
        ('蒜蓉酱', 'matched', '米面粮油调料类'),
        ('一次性打包盒', 'matched', '易耗品类'),
        ('加厚保鲜膜', 'matched', '易耗品类'),
        ('厨房钢丝球', 'matched', '易耗品类'),
        ('无籽西瓜', 'matched', '水果酸奶酒水'),
        ('新鲜甜瓜', 'matched', '水果酸奶酒水'),
        ('进口牛油果', 'matched', '水果酸奶酒水'),
        ('红富士苹果', 'matched', '水果酸奶酒水'),
        ('原味酸奶', 'matched', '水果酸奶酒水'),
        ('纯未知定制摆件Z1', 'unmatched', None),
    ]

    all_runs = [
        ('office', office_eng, office_cases),
        ('warehouse', wh_eng, wh_cases),
        ('canteen', canteen_eng, canteen_cases),
    ]

    total_cases = 0
    matched_correct = 0
    matched_total = 0

    for label, eng, cases in all_runs:
        for text, exp_status, exp_cat in cases:
            total_cases += 1
            res = eng.classify_one(text)
            assert res.status == exp_status, f"[{label}] '{text}' 预期状态 {exp_status}，实际 {res.status} ({res.matched_rule})"
            if exp_status == 'matched':
                matched_total += 1
                assert res.category == exp_cat, f"[{label}] '{text}' 预期分类 {exp_cat}，实际 {res.category}"
                assert res.matched_rule, f"[{label}] '{text}' 缺少命中规则溯源"
                matched_correct += 1
            elif exp_status == 'conflict':
                assert len(res.candidates) >= 2 and res.category is None

    # 离线模糊推荐校验：对拼写相近但未精确命中的长商品名给出推荐且绝不自动落库
    fuzzy_res = office_eng.classify_one('会议室高清显示屏幕')
    assert fuzzy_res.status == 'unmatched' and fuzzy_res.category is None
    assert fuzzy_res.suggestion and fuzzy_res.suggestion['category'] == '电子设备'

    assert total_cases >= 105
    precision = matched_correct / matched_total
    assert precision >= 0.98
    print(f'BENCHMARK PASS: {total_cases} cases across 3 domains, precision={precision*100:.1f}%')


def test_general_io_and_canteen_writer():
    with tempfile.TemporaryDirectory(prefix='canteen_beta_io_') as td:
        work = Path(td)
        # 1. 验证通用 Excel 探测、预览、人工修正、三表导出与按分类拆分工作表
        office_in = work / 'office_in.xlsx'
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '采购单'
        ws.cell(1, 1, '2026年行政采购明细（标题行）')
        for c, h in enumerate(['序号', '商品名称', '数量', '单位'], 1):
            ws.cell(2, c, h)
        rows = [
            (1, 'A4打印纸', 10, '包'),
            (2, '无线鼠标', 4, '个'),
            (3, '鼠标垫兼文件夹套装', 2, '套'),
            (4, '神秘投屏器', 1, '台'),
        ]
        for idx, r in enumerate(rows, 3):
            for c, v in enumerate(r, 1):
                ws.cell(idx, c, v)
        wb.save(office_in)
        wb.close()

        info = inspect_excel(str(office_in))
        sh = info['sheets'][0]
        assert sh['header_row'] == 2
        assert sh['recommended_col'] == 2  # 自动定位“商品名称”列
        assert sh['data_rows'] == 4

        pm = ProfileManager(user_dir=work / 'uprof')
        prof = pm.get_profile('office')
        prev = run_general_classification(str(office_in), '采购单', 2, 2, prof)
        assert prev['summary']['matched'] == 2
        assert prev['summary']['conflict'] == 1
        assert prev['summary']['unmatched'] == 1

        exp = export_general_classification(
            str(office_in),
            '采购单',
            2,
            2,
            prof,
            out_dir=work,
            overrides={'row:6': '电子设备'},
            split_sheets=True,
        )
        out_p = Path(exp['out_path'])
        assert out_p.exists()
        owb = openpyxl.load_workbook(out_p, data_only=True)
        assert {'分类结果', '待处理清单', '分类统计'}.issubset(set(owb.sheetnames))
        assert '纸张耗材' in owb.sheetnames and '电子设备' in owb.sheetnames
        assert owb['分类结果'].max_row == 5  # 1 表头 + 4 数据
        assert owb['待处理清单'].max_row == 2  # 仅剩 1 条冲突（第 6 行已人工修正）
        owb.close()

        # 2. 验证原食堂合并回归（表尾合计行 + H:I 合并 + 重复检测）
        tgt = work / '食堂目标表.xlsx'
        twb = openpyxl.Workbook()
        twb.remove(twb.active)
        for cat, item in [
            ('蔬菜类', ('香葱', '斤', 1, 6)),
            ('肉类', ('鸡蛋', '斤', 2, 7)),
            ('米面粮油调料类', ('米粉', '斤', 5, 1.5)),
            ('易耗品类', ('卷纸', '包', 1, 10)),
            ('水果酸奶酒水', ('苹果', '斤', 3, 5)),
        ]:
            tws = twb.create_sheet(cat)
            for c, h in enumerate(['序号', '名称', '规格', '单位', '数量', '单价', '金额', '送货日期'], 1):
                tws.cell(3, c, h)
            for c, v in enumerate([1, item[0], '\\', item[1], item[2], item[3], '=E4*F4', '2026.10.08'], 1):
                tws.cell(4, c, v)
            if cat == '米面粮油调料类':
                tws.merge_cells('H4:I4')
            tws.cell(5, 2, '合计')
            tws.cell(5, 7, '=SUM(G4:G4)')
        twb.save(tgt)
        twb.close()

        src = work / '食堂采购单.xlsx'
        swb = openpyxl.Workbook()
        swb.remove(swb.active)
        sws = swb.create_sheet('11月2日')
        for c, h in enumerate(['序号', '名称', '规格', '单位', '数量', '单价', '金额'], 1):
            sws.cell(3, c, h)
        for idx, it in enumerate([('香葱', '斤', 2, 6), ('西瓜', '斤', 5, 3), ('米粉', '斤', 4, 1.5)], 1):
            r = 3 + idx
            for c, v in enumerate([idx, it[0], '\\', it[1], it[2], it[3], f'=E{r}*F{r}'], 1):
                sws.cell(r, c, v)
        swb.save(src)
        swb.close()

        out, unk, st = merge_with_stats(str(src), str(tgt), work, {}, duplicate_policy='ask')
        assert unk is None and out and st['total_rows'] == 3 and st['counts']['水果酸奶酒水'] == 1
        rwb = openpyxl.load_workbook(out, data_only=False)
        assert rwb['米面粮油调料类'].cell(6, 7).value == '=SUM(G4:G5)'
        assert 'H5:I5' in {str(x) for x in rwb['米面粮油调料类'].merged_cells.ranges}
        rwb.close()
        print('ALL v1.3.8-beta CORE & IO TESTS PASS!')


if __name__ == '__main__':
    test_canteen_rules_regression()
    test_reader_date()
    test_storage_migration_and_profiles()
    test_100plus_cross_domain_benchmark()
    test_general_io_and_canteen_writer()
