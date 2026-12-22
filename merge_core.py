# -*- coding: utf-8 -*-
"""核心合并逻辑，供现代 UI 与单测调用。
完全保留原版 Excel 样式、公式、众数字号与 H:I 合并单元格算法，
并新增结构化品类统计（修复原版日志正则漏计“水果酸奶酒水”的问题）。
"""
from collections import Counter, defaultdict
from copy import copy
from pathlib import Path
import re
import openpyxl

CATS = ['蔬菜类', '肉类', '米面粮油调料类', '易耗品类', '水果酸奶酒水']

# 新品名关键词规则（按优先级），与此前人工确认过的一致
RULES = [
    ('易耗品类', ['打包盒','打包袋','四方格','酱料盒','手套','水管','炒锅','地拖把','拖把','锅铲','挂钩','桌布','湿毛巾','毛巾','卷纸','一次性','可降解','保鲜','垃圾袋','洗洁精','钢丝球','补差价']),
    ('米面粮油调料类', ['酱油','生抽','醋','麻油','沙拉酱','千岛酱','油醋汁','卤料','全麦粉','辣椒壳','辣椒节','辣椒粉','泡打粉','吉士粉','孜然','腐竹','芸豆','银耳','稻米','早稻米','盐','面包糠','粉丝','荞麦面','酵母','陈醋','黑芝麻','意面','花椒','八角','桂皮','香叶','蚝油','豆瓣','豆豉','鸡精','味精','淀粉','生粉','白糖','红糖','冰糖','枸杞','饺子皮','千张皮']),
    ('水果酸奶酒水', ['人参果','哈密瓜','雪碧','可乐','橙子','脐橙','猕猴桃','桔子','苹果','香蕉','雪梨','冬枣','葡萄','提子','柚子','芒果','菠萝','荔枝','龙眼','桃','莓','酸奶','牛奶','啤酒','白酒']),
    ('肉类', ['鸡','鸭','鹅','猪','牛','羊','鱼','虾','蟹','花甲','鳝','鱿鱼','鲈鱼','龙利','腊肉','香肠','烤鸭','肥肠','胸口油','脚筋','鸡米花','肥膘','瘦肉','五花肉','前夹肉','肉片','肉泥','净重','去内脏','骨头','鱼丸','鱼糕','鱼肚','猪手','耳尖','风吹肉']),
    ('蔬菜类', ['萝卜','白菜','包菜','菜心','菜苗','快菜','菊花菜','莴笋','山药','马蹄','毛芋头','芋头','土豆','小土豆','豆腐','干子','香干','豆芽','豆角','玉米','莲藕','湖藕','田藕','海带','木耳','香菇','白玉菇','蘑菇','椒','姜','蒜','葱','笋','薯','茄','韭','芹','瓜','老南瓜','酸菜','梅干菜','香酥椒','堤蒿','甘蓝','雪芽']),
]
FIX = {
    '老南瓜': '蔬菜类', '鲜木耳': '蔬菜类', '牛胸口油': '肉类', '鸡米花': '肉类',
}


def sheet_date(name):
    m = re.search(r'(\d+)月(\d+)日', name)
    return f"2026.{int(m.group(1)):02d}.{int(m.group(2)):02d}" if m else None


def to_xlsx_if_needed(path, workdir):
    p = Path(path)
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
                    if cell.ctype == 3:  # date
                        try:
                            import datetime
                            v = datetime.datetime(*xlrd.xldate_as_tuple(v, book.datemode))
                        except Exception:
                            pass
                    ws.cell(r + 1, c + 1, v)
        out = workdir / (p.stem + '_converted.xlsx')
        wb.save(out)
        return out
    return p


def read_source(path, workdir):
    p = to_xlsx_if_needed(path, workdir)
    wb = openpyxl.load_workbook(p, data_only=True)
    rows = []
    for ws in wb.worksheets:
        d = sheet_date(ws.title)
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


def classify(name, name2cat):
    if name in name2cat:
        return name2cat[name]
    if name in FIX:
        return FIX[name]
    for cat, kws in RULES:
        for kw in kws:
            if kw in name:
                return cat
    return None


def _to_float(v):
    try:
        return float(v) if v is not None else 0.0
    except Exception:
        return 0.0


def merge_with_stats(source_path, target_path, workdir, manual=None, progress=None):
    """执行合并并返回 (out_path, unknown_list, stats_dict)。"""
    manual = manual or {}
    workdir = Path(workdir)

    def log(s):
        if progress:
            progress(s)

    src = read_source(source_path, workdir)
    log(f"源文件读出 {len(src)} 条采购记录")
    wb = openpyxl.load_workbook(target_path, data_only=False)

    # 名称->品类映射 + 真实数据末行
    name2cat = {}
    last_row = {}
    for ws in wb.worksheets:
        if ws.title not in CATS:
            continue
        last = 3
        for r in range(4, ws.max_row + 1):
            n = ws.cell(r, 2).value
            d = ws.cell(r, 8).value
            if (n is not None and str(n).strip()) or (d is not None and str(d).strip()):
                last = r
            if n and d:
                key = str(d)
                if '.10.' in key or '.11.' in key:
                    name2cat[str(n).strip()] = ws.title
        last_row[ws.title] = last

    missing_sheets = [c for c in CATS if c not in wb.sheetnames]
    if missing_sheets:
        wb.close()
        raise ValueError(f"目标配送分析表缺少品类工作表：{', '.join(missing_sheets)}")

    # 分类
    buckets = defaultdict(list)
    unknown = set()
    for row in src:
        n = row['name']
        cat = manual.get(n) or classify(n, name2cat)
        if cat is None:
            unknown.add(n)
        else:
            buckets[cat].append(row)

    if unknown:
        wb.close()
        return None, sorted(unknown), None

    counts = {c: 0 for c in CATS}
    amounts = {c: 0.0 for c in CATS}
    dates_seen = set()

    # 写入
    for cat in CATS:
        rows = buckets.get(cat, [])
        if not rows:
            continue
        ws = wb[cat]
        style_row = last_row[cat]
        merged = {str(x) for x in ws.merged_cells.ranges}
        has_hi_merge = any(m.startswith('H') and ':I' in m for m in merged)

        # 每列已有众数字号
        mode_sz = {}
        for c in range(1, ws.max_column + 1):
            cnt = Counter()
            for r in range(4, style_row + 1):
                v = ws.cell(r, c).value
                if v is None:
                    continue
                sz = ws.cell(r, c).font.sz
                if sz:
                    cnt[sz] += 1
            if cnt:
                mode_sz[c] = cnt.most_common(1)[0][0]

        cur = last_row[cat]
        seq = 0
        for r in range(4, style_row + 1):
            a = ws.cell(r, 1).value
            if a is not None and str(a).strip().isdigit():
                seq = max(seq, int(a))

        # 日期格式：看原数据段是否补零
        pad = False
        for r in range(4, style_row + 1):
            d = ws.cell(r, 8).value
            if d:
                p = str(d).split('.')
                if len(p) >= 3 and len(p[2]) == 2 and p[2].startswith('0'):
                    pad = True
                break

        def fmt_date(d):
            p = d.split('.')
            return f"{p[0]}.{int(p[1])}.{int(p[2]):02d}" if pad else f"{p[0]}.{int(p[1])}.{int(p[2])}"

        rows_sorted = sorted(rows, key=lambda x: x['date'])
        cat_amt = 0.0
        for row in rows_sorted:
            cur += 1
            seq += 1
            dates_seen.add(row['date'])
            cat_amt += _to_float(row['qty']) * _to_float(row['price'])
            vals = [seq, row['name'], row['spec'], row['unit'], row['qty'], row['price'],
                    f"=E{cur}*F{cur}", fmt_date(row['date'])]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(cur, c, v)
                src_cell = ws.cell(style_row, c)
                if src_cell.has_style:
                    cell.font = copy(src_cell.font)
                    cell.border = copy(src_cell.border)
                    cell.fill = copy(src_cell.fill)
                    cell.alignment = copy(src_cell.alignment)
                    cell.number_format = src_cell.number_format
                if c in mode_sz and cell.font.sz != mode_sz[c]:
                    f = copy(cell.font)
                    f.sz = mode_sz[c]
                    cell.font = f
            if has_hi_merge:
                key = f"H{cur}:I{cur}"
                if key not in merged:
                    ws.merge_cells(key)
                    merged.add(key)

        counts[cat] = len(rows_sorted)
        amounts[cat] = round(cat_amt, 2)
        log(f"  {cat}: 追加 {len(rows_sorted)} 条（预估 ¥{amounts[cat]:,.2f}）")

    out = workdir / (Path(target_path).stem + '_已合并.xlsx')
    wb.save(out)
    wb.close()

    stats = {
        'total_rows': sum(counts.values()),
        'total_amount': round(sum(amounts.values()), 2),
        'days_count': len(dates_seen),
        'counts': counts,
        'amounts': amounts,
        'out_path': str(out),
    }
    return out, None, stats


def merge(source_path, target_path, workdir, manual=None, progress=None):
    """向后兼容原版签名：返回 (out_path, unknown_list)。"""
    out, unknown, _ = merge_with_stats(source_path, target_path, workdir, manual=manual, progress=progress)
    return out, unknown
