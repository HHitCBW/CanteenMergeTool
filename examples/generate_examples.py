# -*- coding: utf-8 -*-
"""生成 CanteenMergeTool 脱敏示例文件（食堂 Stable 真实合并 + 办公/仓库 Beta 通用分类演示）。

用法：
    python examples/generate_examples.py
"""
from collections import Counter
from pathlib import Path
import sys
import tempfile

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core.writer import merge_with_stats

EXAMPLES_DIR = Path(__file__).resolve().parent

THIN_SIDE = Side(style='thin', color='D0D7DE')
BORDER_THIN = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HEADER_FILL = PatternFill('solid', fgColor='EDF2F7')
HEADER_FONT = Font(name='微软雅黑', size=11, bold=True, color='1F2937')
BODY_FONT = Font(name='微软雅黑', size=10.5, color='1F2937')
TITLE_FONT = Font(name='微软雅黑', size=13, bold=True, color='111827')
SUB_FONT = Font(name='微软雅黑', size=10, color='4B5563')
WARN_FILL = PatternFill('solid', fgColor='FEF3C7')
ERR_FILL = PatternFill('solid', fgColor='FEE2E2')
OK_FILL = PatternFill('solid', fgColor='DCFCE7')


def _auto_fit(ws, min_width=10, max_width=32):
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        best = min_width
        for r in range(1, ws.max_row + 1):
            v = ws.cell(r, col_idx).value
            if v is None:
                continue
            s = str(v)
            if s.startswith('='):
                continue
            # 粗略按中文双宽度估算
            w = sum(2 if ord(ch) > 127 else 1 for ch in s) + 3
            if w > best:
                best = w
        ws.column_dimensions[letter].width = min(best, max_width)


def build_canteen_examples():
    """生成食堂采购清单（输入）、配送分析表模板（合并前）、以及经真实引擎跑出的合并输出。"""
    out_dir = EXAMPLES_DIR / 'canteen'
    out_dir.mkdir(parents=True, exist_ok=True)

    # 1. 目标配送分析表（合并前历史台账，彻底脱敏）
    tgt_wb = openpyxl.Workbook()
    tgt_wb.remove(tgt_wb.active)

    history_rows = {
        '蔬菜类': [
            ('上海青', '散装', '斤', 28, 2.8, '2026.10.28'),
            ('白萝卜', '散装', '斤', 35, 1.6, '2026.10.28'),
            ('土豆', '散装', '斤', 40, 2.2, '2026.10.29'),
            ('香葱', '散装', '斤', 4, 6.0, '2026.10.30'),
            ('西红柿', '散装', '斤', 22, 4.2, '2026.10.30'),
        ],
        '肉类': [
            ('五花肉', '鲜肉', '斤', 25, 16.5, '2026.10.28'),
            ('鸡蛋', '箱装', '斤', 30, 5.6, '2026.10.29'),
            ('鸡腿', '冷冻', '斤', 20, 9.8, '2026.10.30'),
        ],
        '米面粮油调料类': [
            ('早稻米', '25kg/袋', '袋', 4, 118.0, '2026.10.28'),
            ('生抽', '1.9L/桶', '桶', 3, 18.5, '2026.10.29'),
            ('食用盐', '500g/包', '包', 10, 2.0, '2026.10.30'),
        ],
        '易耗品类': [
            ('一次性打包盒', '50套/条', '条', 4, 18.0, '2026.10.28'),
            ('洗洁精', '2kg/桶', '桶', 2, 16.0, '2026.10.29'),
            ('加厚垃圾袋', '卷', '卷', 6, 8.5, '2026.10.30'),
        ],
        '水果酸奶酒水': [
            ('红富士苹果', '箱装', '斤', 20, 5.2, '2026.10.28'),
            ('原味酸奶', '12杯/提', '提', 5, 24.0, '2026.10.30'),
        ],
    }

    song_hdr = Font(name='宋体', size=12, bold=True)
    song_body = Font(name='宋体', size=11)
    song_title = Font(name='宋体', size=14, bold=True)
    center = Alignment(horizontal='center', vertical='center')

    for cat, rows in history_rows.items():
        ws = tgt_wb.create_sheet(cat)
        ws.cell(1, 1, '示例农产品配送有限公司配送分析表（脱敏示例）').font = song_title
        ws.cell(2, 1, f'收货单位：示例机关食堂   品类：{cat}').font = SUB_FONT
        headers = ['序号', '名称', '规格', '单位', '数量', '单价', '金额', '送货日期']
        for c, h in enumerate(headers, 1):
            cell = ws.cell(3, c, h)
            cell.font = song_hdr
            cell.fill = HEADER_FILL
            cell.border = BORDER_THIN
            cell.alignment = center
        if cat == '米面粮油调料类':
            ws.merge_cells('H3:I3')

        for idx, (name, spec, unit, qty, price, dt) in enumerate(rows, 1):
            r = 3 + idx
            vals = [idx, name, spec, unit, qty, price, f'=E{r}*F{r}', dt]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r, c, v)
                cell.font = song_body
                cell.border = BORDER_THIN
                cell.alignment = center if c in (1, 4, 8) else Alignment(vertical='center')
                if c in (6, 7):
                    cell.number_format = '#,##0.00'
            if cat == '米面粮油调料类':
                ws.merge_cells(f'H{r}:I{r}')
        ws.freeze_panes = 'A4'
        _auto_fit(ws)

    tgt_path = out_dir / '02_配送分析表_合并前模板.xlsx'
    tgt_wb.save(tgt_path)
    tgt_wb.close()

    # 2. 采购清单（按日期分工作表的脱敏输入文件）
    src_wb = openpyxl.Workbook()
    src_wb.remove(src_wb.active)

    daily_orders = [
        ('11月2日', [
            ('大白菜', '散装', '斤', 32, 1.8),
            ('莲藕', '散装', '斤', 18, 4.5),
            ('瘦肉', '鲜肉', '斤', 22, 17.0),
            ('鲈鱼', '去内脏', '斤', 14, 21.0),
            ('蚝油', '700g/瓶', '瓶', 4, 11.5),
            ('一次性手套', '100只/包', '包', 5, 6.0),
            ('脐橙', '散装', '斤', 25, 4.8),
        ]),
        ('11月3日', [
            ('莴笋', '散装', '斤', 24, 2.6),
            ('香干', '散装', '斤', 12, 5.5),
            ('鲜木耳', '散装', '斤', 6, 8.0),
            ('牛胸口油', '鲜切', '斤', 8, 38.0),
            ('白糖', '500g/包', '包', 6, 4.5),
            ('钢丝球', '6个/袋', '袋', 3, 9.0),
            ('香蕉', '散装', '斤', 18, 3.8),
        ]),
        ('11月4日', [
            ('老南瓜', '散装', '斤', 26, 2.0),
            ('青椒', '散装', '斤', 15, 3.6),
            ('鸡蛋', '箱装', '斤', 30, 5.5),
            ('鸡米花', '1kg/袋', '袋', 4, 22.0),
            ('陈醋', '1.9L/桶', '桶', 2, 14.0),
            ('卷纸', '10卷/提', '提', 3, 19.5),
            ('纯牛奶', '12盒/箱', '箱', 3, 36.0),
        ]),
    ]

    for sheet_name, items in daily_orders:
        ws = src_wb.create_sheet(sheet_name)
        ws.cell(1, 1, f'示例采购清单（{sheet_name} · 脱敏示例）').font = song_title
        ws.cell(2, 1, '供货商：示例农产品配送有限公司').font = SUB_FONT
        headers = ['序号', '名称', '规格', '单位', '数量', '单价', '金额']
        for c, h in enumerate(headers, 1):
            cell = ws.cell(3, c, h)
            cell.font = song_hdr
            cell.fill = HEADER_FILL
            cell.border = BORDER_THIN
            cell.alignment = center
        for idx, (name, spec, unit, qty, price) in enumerate(items, 1):
            r = 3 + idx
            vals = [idx, name, spec, unit, qty, price, f'=E{r}*F{r}']
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r, c, v)
                cell.font = song_body
                cell.border = BORDER_THIN
                if c in (6, 7):
                    cell.number_format = '#,##0.00'
        ws.freeze_panes = 'A4'
        _auto_fit(ws)

    src_path = out_dir / '01_采购清单_示例输入.xlsx'
    src_wb.save(src_path)
    src_wb.close()

    # 3. 使用真实引擎跑出合并后示例输出（不造假）
    with tempfile.TemporaryDirectory(prefix='canteen_example_') as td:
        out_path, unknown, stats = merge_with_stats(str(src_path), str(tgt_path), Path(td))
        if unknown:
            raise RuntimeError(f'食堂脱敏示例出现未分类项：{unknown}')
        final_out = out_dir / '03_配送分析表_合并后示例输出.xlsx'
        final_out.write_bytes(Path(out_path).read_bytes())

    return stats


def _simulate_general_classify(text, rules, exact_map):
    """用于生成 Beta 通用示例输出文件的纯规则判定（含冲突检测与溯源）。"""
    raw = '' if text is None else str(text)
    norm = raw.strip().lower()
    if not norm:
        return None, '未匹配', '空值', []
    if raw.strip() in exact_map:
        return exact_map[raw.strip()], '已分类', f'精确词典:{raw.strip()}', [exact_map[raw.strip()]]

    # 按优先级分组匹配
    by_prio = {}
    for r in rules:
        by_prio.setdefault(r['priority'], []).append(r)

    for prio in sorted(by_prio.keys()):
        hits = []
        for r in by_prio[prio]:
            if any(ex.lower() in norm for ex in r.get('exclude', [])):
                continue
            for kw in r['keywords']:
                if kw.lower() in norm:
                    hits.append((r['category'], kw))
                    break
        if len(hits) == 1:
            return hits[0][0], '已分类', f'关键词:{hits[0][1]}', [hits[0][0]]
        if len(hits) > 1:
            cats = [h[0] for h in hits]
            detail = ' / '.join(f'{c}({k})' for c, k in hits)
            return None, '规则冲突', detail, cats

    return None, '未匹配', '无命中规则', []


def build_general_example(folder_name, title, headers, rows, rules, exact_map):
    """生成通用 Excel 自动分类示例（输入表 + 三表结构目标输出表）。"""
    out_dir = EXAMPLES_DIR / folder_name
    out_dir.mkdir(parents=True, exist_ok=True)

    # 1. 输入文件
    in_wb = openpyxl.Workbook()
    in_ws = in_wb.active
    in_ws.title = '待分类清单'
    for c, h in enumerate(headers, 1):
        cell = in_ws.cell(1, c, h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = BORDER_THIN
        cell.alignment = Alignment(horizontal='center', vertical='center')
    for idx, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            cell = in_ws.cell(idx, c, v)
            cell.font = BODY_FONT
            cell.border = BORDER_THIN
    in_ws.freeze_panes = 'A2'
    _auto_fit(in_ws)
    in_path = out_dir / 'input_sample.xlsx'
    in_wb.save(in_path)
    in_wb.close()

    # 2. 输出文件（三表结构：分类结果 / 待处理清单 / 分类统计）
    out_wb = openpyxl.Workbook()
    ws_res = out_wb.active
    ws_res.title = '分类结果'
    ws_pending = out_wb.create_sheet('待处理清单')
    ws_stat = out_wb.create_sheet('分类统计')

    res_headers = ['原始行号'] + headers + ['自动分类', '匹配状态', '命中规则']
    for ws in (ws_res, ws_pending):
        for c, h in enumerate(res_headers, 1):
            cell = ws.cell(1, c, h)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.border = BORDER_THIN
            cell.alignment = Alignment(horizontal='center', vertical='center')

    cat_counter = Counter()
    status_counter = Counter()
    pending_r = 2

    for idx, row in enumerate(rows, 2):
        cat, status, rule_info, _ = _simulate_general_classify(row[0], rules, exact_map)
        status_counter[status] += 1
        cat_counter[cat or f'[{status}]'] += 1

        out_row = [idx] + list(row) + [cat or '', status, rule_info]
        fill = OK_FILL if status == '已分类' else (ERR_FILL if status == '规则冲突' else WARN_FILL)

        for c, v in enumerate(out_row, 1):
            cell = ws_res.cell(idx, c, v)
            cell.font = BODY_FONT
            cell.border = BORDER_THIN
            if c >= len(out_row) - 2:
                cell.fill = fill

        if status != '已分类':
            for c, v in enumerate(out_row, 1):
                cell = ws_pending.cell(pending_r, c, v)
                cell.font = BODY_FONT
                cell.border = BORDER_THIN
                if c >= len(out_row) - 2:
                    cell.fill = fill
            pending_r += 1

    # Sheet 3：分类统计
    ws_stat.cell(1, 1, f'{title} — 分类统计摘要（v1.3.8-beta 目标输出格式）').font = TITLE_FONT
    stat_headers = ['分类 / 状态', '条数', '占比']
    for c, h in enumerate(stat_headers, 1):
        cell = ws_stat.cell(3, c, h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = BORDER_THIN
        cell.alignment = Alignment(horizontal='center', vertical='center')

    total = len(rows)
    r_cur = 4
    for k, v in sorted(cat_counter.items(), key=lambda kv: (-kv[1], kv[0])):
        ws_stat.cell(r_cur, 1, k).font = BODY_FONT
        ws_stat.cell(r_cur, 2, v).font = BODY_FONT
        pct_cell = ws_stat.cell(r_cur, 3, round(v / total, 4) if total else 0)
        pct_cell.font = BODY_FONT
        pct_cell.number_format = '0.0%'
        for c in range(1, 4):
            ws_stat.cell(r_cur, c).border = BORDER_THIN
        r_cur += 1

    r_cur += 1
    summary_rows = [
        ('总记录数', total),
        ('自动已分类', status_counter['已分类']),
        ('规则冲突待确认', status_counter['规则冲突']),
        ('未匹配待补充规则', status_counter['未匹配']),
    ]
    for label, val in summary_rows:
        ws_stat.cell(r_cur, 1, label).font = HEADER_FONT
        ws_stat.cell(r_cur, 2, val).font = BODY_FONT
        for c in range(1, 3):
            ws_stat.cell(r_cur, c).border = BORDER_THIN
        r_cur += 1

    for ws in (ws_res, ws_pending, ws_stat):
        ws.freeze_panes = 'A2' if ws != ws_stat else 'A4'
        _auto_fit(ws)

    out_path = out_dir / 'output_sample.xlsx'
    out_wb.save(out_path)
    out_wb.close()
    return dict(status_counter)


def main():
    canteen_stats = build_canteen_examples()
    print('食堂示例生成完成:', canteen_stats)

    office_rules = [
        {'category': '纸张耗材', 'priority': 10, 'keywords': ['打印纸', '复印纸', 'a4纸', '便利贴', '热敏纸', '档案袋'], 'exclude': ['打印机']},
        {'category': '文具办公', 'priority': 10, 'keywords': ['签字笔', '中性笔', '记号笔', '笔记本', '文件夹', '订书机', '回形针', '固体胶'], 'exclude': ['笔记本电脑']},
        {'category': '电子设备', 'priority': 10, 'keywords': ['鼠标', '键盘', '显示器', '网线', '拓展坞', '打印机', 'u盘', '笔记本电脑', '充电器'], 'exclude': []},
        {'category': '清洁日用', 'priority': 10, 'keywords': ['抽纸', '垃圾袋', '洗洁精', '洗手液', '抹布', '湿巾', '一次性纸杯'], 'exclude': []},
    ]
    office_rows = [
        ('A4打印纸 70g', '500张/包', 10, '包', 22.0),
        ('得力黑色签字笔 0.5mm', '12支/盒', 6, '盒', 14.5),
        ('罗技无线鼠标', '个', 4, '个', 89.0),
        ('A4拉链文件夹', '10个/包', 5, '包', 18.0),
        ('六类千兆网线 3米', '条', 8, '条', 12.0),
        ('维达三层抽纸', '24包/箱', 3, '箱', 62.0),
        ('加厚平口垃圾袋', '卷', 12, '卷', 6.5),
        ('彩色便利贴 76x76mm', '本', 20, '本', 3.5),
        ('机械键盘 有线静音', '把', 2, '把', 199.0),
        ('HP 激光打印机 碳粉盒兼容机型', '台', 1, '台', 1280.0),
        ('  a4复印纸 80g  ', '500张/包', 8, '包', 26.0),
        ('Type-C 多功能拓展坞', '个', 3, '个', 115.0),
        ('A5 软皮笔记本', '本', 15, '本', 8.0),
        ('ThinkPad 笔记本电脑 14寸', '台', 1, '台', 5499.0),
        ('24英寸办公显示器', '台', 2, '台', 799.0),
        ('洗手液 500ml', '瓶', 6, '瓶', 15.0),
        ('订书机 12号', '个', 5, '个', 11.0),
        ('一次性纸杯 50只装', '条', 10, '条', 7.5),
        ('无线鼠标键盘套装', '套', 2, '套', 129.0),
        ('高速 U盘 64GB', '个', 5, '个', 38.0),
        ('白板清洁抹布', '条', 10, '条', 4.0),
        ('鼠标垫兼文件夹收纳套装', '套', 2, '套', 35.0),  # 故意设计的同级规则冲突样本
        ('会议室无线投屏器（定制型号X9）', '套', 1, '套', 399.0),  # 故意设计的未匹配样本
        ('人体工学脚踏板', '个', 2, '个', 68.0),  # 故意设计的未匹配样本
    ]
    office_stats = build_general_example(
        'office',
        '办公用品采购清单',
        ['商品名称', '规格', '数量', '单位', '参考单价(元)'],
        office_rows,
        office_rules,
        {},
    )
    print('办公用品示例生成完成:', office_stats)

    wh_rules = [
        {'category': '检修工具', 'priority': 10, 'keywords': ['扳手', '螺丝刀', '电钻', '万用表', '卷尺', '老虎钳', '热熔胶枪'], 'exclude': []},
        {'category': '五金紧固件', 'priority': 10, 'keywords': ['螺栓', '螺母', '膨胀螺丝', '垫片', '角铁', '轴承', '密封圈'], 'exclude': []},
        {'category': '包装耗材', 'priority': 10, 'keywords': ['纸箱', '封箱胶带', '缠绕膜', '气泡膜', '扎带', '标签纸'], 'exclude': []},
        {'category': '劳保安全', 'priority': 10, 'keywords': ['安全帽', '防护手套', '护目镜', '反光背心', '防尘口罩', '绝缘鞋'], 'exclude': []},
    ]
    wh_rows = [
        ('活动扳手 10寸', '工具区A1', 4, '把'),
        ('M8不锈钢六角螺栓', '货架B2', 200, '颗'),
        ('透明封箱胶带 45mm', '耗材区C1', 36, '卷'),
        ('ABS工程安全帽 黄色', '劳保区D1', 10, '顶'),
        ('数字万用表', '工具区A2', 2, '台'),
        ('拉爆膨胀螺丝 M10*80', '货架B3', 100, '套'),
        ('工业缠绕膜 50cm宽', '耗材区C2', 12, '卷'),
        ('防割防护手套', '劳保区D2', 30, '双'),
        ('十字磁性螺丝刀', '工具区A1', 8, '把'),
        ('五层瓦楞纸箱 40x30x30', '耗材区C3', 50, '个'),
        ('尼龙扎带 4*200mm', '耗材区C1', 20, '包'),
        ('3M 防尘口罩 KN95', '劳保区D3', 40, '只'),
        ('深沟球轴承 6204', '货架B4', 15, '套'),
        ('耐油丁腈密封圈', '货架B4', 60, '个'),
        ('手电钻 锂电无刷', '工具区A3', 2, '套'),
        ('护目镜 防飞溅', '劳保区D2', 12, '副'),
        ('5米钢卷尺', '工具区A1', 6, '把'),
        ('反光背心 网眼型', '劳保区D1', 8, '件'),
        ('气泡膜 防震包装卷', '耗材区C2', 6, '卷'),
        ('热熔胶枪及纸箱封口套装', '暂存区', 2, '套'),  # 故意设计的同级冲突样本
        ('备品PLC通信模块-S7', '电控柜', 1, '块'),  # 故意设计的未匹配样本
        ('定制不锈钢铭牌', '待检区', 20, '片'),  # 故意设计的未匹配样本
    ]
    wh_stats = build_general_example(
        'warehouse',
        '仓库物料入库清单',
        ['物料名称', '库位', '入库数量', '单位'],
        wh_rows,
        wh_rules,
        {},
    )
    print('仓库物料示例生成完成:', wh_stats)


if __name__ == '__main__':
    main()
