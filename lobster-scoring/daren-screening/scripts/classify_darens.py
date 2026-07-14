# -*- coding: utf-8 -*-
"""
鑫义祥达人分级脚本（V3版）
输入：达人台账Excel文件
输出：含分级、预估出单量、邀约话术的Excel文件

使用方式：
    python classify_darens.py <input.xlsx> [output.xlsx]
    
默认输入：从工作目录的达人台账文件读取
默认输出：鑫义祥铁锅达人分级表_{日期}.xlsx
"""

import sys
import os
import re
import json
from datetime import datetime

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

# ========= 配置区 =========

PRODUCT_PRICES = {
    '章丘臻锤鱼鳞铁锅（平底）': 129,
    '鱼鳞老铁锅（圆底）': 199
}
AVG_PRICE = 164  # 产品均价

LEVEL_THRESHOLDS = {
    'S级': {'total_score': 72, 'product_match': 65},
    'A级': {'total_score': 62, 'product_match': 55},
    'B级': {'total_score': 50, 'product_match': 45},
    'C级': {'total_score': 38, 'product_match': 35},
    'D级': {'total_score': 0, 'product_match': 0}
}

# ========= 工具函数 =========

def parse_settlement(text):
    """解析结算额文本为元"""
    if not text or text == '达人未授权': return 0
    text = str(text)
    nums = re.findall(r'(\d+(?:\.\d+)?)', text)
    if len(nums) >= 2:
        return (float(nums[0]) + float(nums[1])) / 2 * 10000
    elif len(nums) == 1:
        return float(nums[0]) * 10000
    return 0

def parse_view_count(text):
    """解析观看人数文本"""
    if not text: return 0
    text = str(text)
    if '万' in text:
        nums = re.findall(r'(\d+(?:\.\d+)?)', text)
        if nums: return float(nums[0]) * 10000
    else:
        nums = re.findall(r'(\d+)', text)
        if nums: return int(nums[0])
    return 0

# ========= 评分函数 =========

def calc_aov_match(settlement, goods_count, category):
    """客单价匹配度"""
    score = 50
    cat_lower = category.lower()
    if any(kw in cat_lower for kw in ['厨具', '锅', '厨房用品']):
        score = 95
    elif any(kw in cat_lower for kw in ['智能家居']) or ('家居' in cat_lower and '百货' in cat_lower):
        score = 85
    elif any(kw in cat_lower for kw in ['母婴', '个护家清']):
        score = 70
    elif any(kw in cat_lower for kw in ['食品饮料', '生鲜']):
        score = 55
    
    if settlement >= 100000 and goods_count > 0:
        est_aov = settlement / max(goods_count, 1)
        if 80 <= est_aov <= 500:
            score = min(score + 10, 100)
        elif est_aov > 500:
            score -= 5
        elif est_aov < 80:
            score -= 10
    
    return max(min(score, 100), 0)

def calc_product_match(row):
    """产品匹配度（100分制）"""
    cat = str(row[9] or '')
    goods = str(row[27] or '')
    name = str(row[0] or '')
    pref = str(row[26] or '')
    settlement = parse_settlement(row[15])
    goods_count = int(row[23]) if isinstance(row[23], (int, float)) else 0
    
    score = 0
    
    # 1. 类目匹配（30分）
    cu, ji, jia, mu, ge, qi = '厨具' in cat or '锅' in cat or '厨房' in cat, '智能家居' in cat, '家居' in cat or '百货' in cat, '母婴' in cat, '个护家清' in cat, False
    if cu: score += 30
    elif '智能家居' in cat: score += 22
    elif jia: score += 18
    elif mu: score += 15
    elif ge: score += 10
    else: score += 6
    
    # 2. 名称匹配（15分）
    if any(kw in name for kw in ['锅', '厨具', '厨品', '厨房']):
        score += 15
    elif any(kw in name for kw in ['家居', '百货', '好物']):
        score += 8
    
    # 3. 商品清单匹配（25分）
    g = goods.lower()
    if goods and goods != 'None':
        if any(kw in g for kw in ['锅', '厨具', '炒锅', '平底锅', '炖锅']):
            score += 25
        elif any(kw in g for kw in ['家居', '厨房', '餐具', '锅铲']):
            score += 16
        elif any(kw in g for kw in ['日用百货', '生活用品']):
            score += 12
    
    # 4. 粉丝偏好匹配（10分）
    p = str(pref)
    if pref and pref != 'None':
        if any(kw in p for kw in ['家居', '厨具', '日用百货', '生活用品', '厨房']):
            score += 10
        elif any(kw in p for kw in ['母婴', '家庭', '宝妈']):
            score += 7
    
    # 5. 客单价匹配（20分）
    aov = calc_aov_match(settlement, goods_count, cat)
    score += int(aov * 0.2)
    
    return min(score, 100)

def calc_sales_ability(row):
    """带货能力（100分制）"""
    fans = int(row[13]) if isinstance(row[13], (int, float)) else 0
    settlement = parse_settlement(row[15])
    content_count = int(row[22]) if isinstance(row[22], (int, float)) else 0
    goods_count = int(row[23]) if isinstance(row[23], (int, float)) else 0
    view_count = parse_view_count(row[24])
    
    score = 0
    
    # 粉丝数（20）
    if fans >= 10000: score += 20
    elif fans >= 8000: score += 16
    elif fans >= 5000: score += 12
    elif fans >= 3000: score += 8
    else: score += 4
    
    # 结算总额（35）
    if settlement >= 200000: score += 35
    elif settlement >= 100000: score += 30
    elif settlement >= 50000: score += 25
    elif settlement >= 25000: score += 16
    elif settlement >= 10000: score += 8
    else: score += 3
    
    # 带货商品数（18）
    if goods_count >= 100: score += 18
    elif goods_count >= 50: score += 14
    elif goods_count >= 20: score += 9
    elif goods_count >= 10: score += 5
    else: score += 2
    
    # 内容数（12）
    if content_count >= 200: score += 12
    elif content_count >= 100: score += 9
    elif content_count >= 50: score += 5
    else: score += 2
    
    # 观看量（15）
    if view_count >= 50000: score += 15
    elif view_count >= 20000: score += 11
    elif view_count >= 10000: score += 6
    elif view_count >= 5000: score += 3
    else: score += 1
    
    return min(score, 100)

def estimate_orders(row, sability):
    """预估出单量"""
    settlement = parse_settlement(row[15])
    fans = int(row[13]) if isinstance(row[13], (int, float)) else 0
    goods_count = int(row[23]) if isinstance(row[23], (int, float)) else 0
    
    if settlement > 0:
        base = settlement / AVG_PRICE
    else:
        base = fans * 0.01
    
    estimated = int(base * sability / 100 * 0.3)
    if estimated >= 1000: return f'{estimated // 1000}k+'
    elif estimated >= 100: return str(estimated)
    elif estimated >= 20: return str(estimated)
    else: return str(max(estimated, 5))

# ========= 分级 =========

def classify(pmatch, sability):
    total = pmatch * 0.45 + sability * 0.55
    if total >= 72 and pmatch >= 65:
        return 'S级', round(total, 1)
    elif total >= 62 and pmatch >= 55:
        return 'A级', round(total, 1)
    elif total >= 50 and pmatch >= 45:
        return 'B级', round(total, 1)
    elif total >= 38 and pmatch >= 35:
        return 'C级', round(total, 1)
    else:
        return 'D级', round(total, 1)

# ========= 话术生成 =========

def generate_script(name, level, category, fans, est_orders):
    is_kitchen = any(kw in name + category for kw in ['锅', '厨具', '厨品'])
    is_mother_baby = '母婴' in category
    
    scripts = {
        'S级': f"""【{name}老师好！鑫义祥章丘铁锅品牌方】
您的账号数据优秀，与我们产品匹配度极高！

【产品信息】
• 章丘臻锤鱼鳞铁锅（平底）：32cm/深10cm/1.4kg → 活动价¥129
• 鱼鳞老铁锅（圆底）：32cm/1.6kg → 活动价¥199
• 四代非遗传承，CCTV央视上榜，36000次手工锻打

【合作支持】
• 提供试用样品 + 专属佣金 + 联合推广资源
• 客单价¥129-199，转化门槛低，易出量
• 预估出单潜力：{est_orders}单
• 一年只换不修，售后无忧

诚邀深度合作，共创爆款！""",

        'A级': f"""【{name}老师好！鑫义祥章丘铁锅品牌方】
关注您的内容很久，想邀请您体验我们的非遗铁锅！

【产品&价格】
• 平底鱼鳞铁锅：32cm/1.4kg → ¥129
• 圆底老铁锅：32cm/1.6kg → ¥199
• 物理不粘无涂层，锅气十足，一年只换不修

【合作方案】
• 提供试用样品 + 佣金支持 + 脚本素材
• 客单价亲民（129元起），粉丝容易下单
• 预估出单潜力：{est_orders}单

期待合作共赢！""",

        'B级': f"""【{name}老师好！鑫义祥章丘铁锅品牌方】
诚邀您体验我们的非遗手工铁锅！

【产品】32cm鱼鳞铁锅，活动价¥129起，物理不粘无涂层。
【支持】提供试用样品 + 佣金 + 话术素材
【优势】客单价低易转化，售后只换不修。

期待回复！""",

        'C级': f"""【{name}老师好】鑫义祥非遗铁锅，32cm鱼鳞锅¥129起，央视品牌。提供试用样品+佣金，欢迎了解合作！""",

        'D级': f"""【{name}老师好】鑫义祥章丘铁锅，¥129-199，提供试用样品+佣金，欢迎合作！"""
    }
    return scripts.get(level, scripts['D级'])

# ========= 主流程 =========

def process_file(input_path, output_path=None):
    """处理达人台账Excel，生成分级表"""
    wb = openpyxl.load_workbook(input_path)
    ws = wb.active
    max_col = ws.max_column
    
    if not output_path:
        date_str = datetime.now().strftime('%Y%m%d')
        output_path = f'鑫义祥铁锅达人分级表_{date_str}.xlsx'
    
    # 新增列头
    headers = ['客单价匹配度', '产品匹配度', '带货能力', '综合得分',
               '达人分级', '预估出单量', '分级说明', '邀约话术']
    
    hfill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
    for i, h in enumerate(headers):
        c = ws.cell(row=1, column=max_col+i+1, value=h)
        c.fill = hfill
        c.font = Font(bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    
    lcolors = {'S级': 'C00000', 'A级': 'E36A09', 'B级': 'ED7D31', 'C级': 'FFC000', 'D级': 'BDD7EE'}
    lexpl = {
        'S级': '爆款潜力：高匹配+强带货+客单价契合',
        'A级': '优质达人：双项达标，预计稳定出量',
        'B级': '潜力达人：有培养价值',
        'C级': '待开发：可尝试触达',
        'D级': '低优先级：暂不建议重点投入'
    }
    
    counts = {'S级': 0, 'A级': 0, 'B级': 0, 'C级': 0, 'D级': 0}
    
    for ri in range(2, ws.max_row + 1):
        rd = [ws.cell(row=ri, column=c).value for c in range(1, max_col+1)]
        if not rd[0]: continue
        
        name = str(rd[0])
        category = str(rd[9] or '')
        fans = int(rd[13]) if isinstance(rd[13], (int, float)) else 0
        settlement = parse_settlement(rd[15])
        goods_count = int(rd[23]) if isinstance(rd[23], (int, float)) else 0
        
        pmatch = calc_product_match(rd)
        sability = calc_sales_ability(rd)
        level, total = classify(pmatch, sability)
        
        aov = calc_aov_match(settlement, goods_count, category)
        est = estimate_orders(rd, sability)
        script = generate_script(name, level, category, fans, est)
        
        ws.cell(row=ri, column=max_col+1, value=f'{aov}分')
        ws.cell(row=ri, column=max_col+2, value=f'{pmatch}分')
        ws.cell(row=ri, column=max_col+3, value=f'{sability}分')
        ws.cell(row=ri, column=max_col+4, value=f'{total}分')
        
        lc = ws.cell(row=ri, column=max_col+5, value=level)
        lc.fill = PatternFill(start_color=lcolors[level], end_color=lcolors[level], fill_type='solid')
        lc.font = Font(bold=True, color='FFFFFF' if level in ['S','A','B'] else '000000')
        lc.alignment = Alignment(horizontal='center', vertical='center')
        
        ws.cell(row=ri, column=max_col+6, value=est)
        ws.cell(row=ri, column=max_col+7, value=lexpl[level])
        
        sc = ws.cell(row=ri, column=max_col+8, value=script)
        sc.alignment = Alignment(wrap_text=True, vertical='top')
        
        counts[level] += 1
    
    # 列宽
    for i, w in enumerate([14, 14, 14, 12, 12, 12, 28, 70]):
        ws.column_dimensions[openpyxl.utils.get_column_letter(max_col+i+1)].width = w
    
    wb.save(output_path)
    return output_path, counts

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('用法: python classify_darens.py <输入Excel文件> [输出Excel文件]')
        print('示例: python classify_darens.py 达人台账.xlsx')
        sys.exit(1)
    
    inp = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else None
    
    if not os.path.exists(inp):
        print(f'错误：文件不存在 - {inp}')
        sys.exit(1)
    
    output, counts = process_file(inp, out)
    print(f'✅ 分级完成！')
    for lv in ['S级', 'A级', 'B级', 'C级', 'D级']:
        print(f'   {lv}: {counts[lv]}位')
    print(f'📁 输出: {output}')
