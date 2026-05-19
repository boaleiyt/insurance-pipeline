"""
Phase 3 — 地址分类 + 街道解析
使用正则 + FALLBACK 别名表将联系地址归类到北京街道

北京街道名常见问题：
- OCR 识别不全（"大栅栏"缺字）
- 同义别名（"西城区广渠门"= "东城区广渠门内大街"）
- 不规则格式（"北京市朝阳区豆各庄乡"）

解法：FALLBACK_STREET_ALIAS 表 + 分层匹配策略

用法: python phase3_address_classify.py <14字段结果.xlsx>
"""

import os
import sys
import re

# ============================================================
# FALLBACK 街道别名表
# 解决北京街道名的同义/别名/O CR缺失问题
# 包含 80+ 条映射，持续扩展
# ============================================================
FALLBACK_STREET_ALIAS = {
    # --- 东城区 ---
    '大栅栏': '大栅栏街道',
    '大栅栏西街': '大栅栏街道',
    '大栅栏东街': '大栅栏街道',
    '天坛': '天坛街道',
    '天坛东里': '天坛街道',
    '永定门': '永定门外街道',
    '崇文门外': '崇文门外街道',
    '东花市': '东花市街道',
    '东四': '东四街道',
    '东四北': '东四街道',
    '交道口': '交道口街道',
    '安定门': '安定门街道',
    '和平里': '和平里街道',
    '和平里北街': '和平里街道',

    # --- 西城区 ---
    '金融街': '金融街街道',
    '月坛': '月坛街道',
    '什刹海': '什刹海街道',
    '展览路': '展览路街道',
    '广安门内': '广安门内街道',
    '广安门外': '广安门外街道',
    '广外': '广安门外街道',
    '马连道': '广安门外街道',
    '新街口': '新街口街道',
    '西长安街': '西长安街街道',

    # --- 朝阳区 ---
    '国贸': '建外街道',
    '建外': '建外街道',
    '大望路': '建外街道',
    '三里屯': '三里屯街道',
    '望京': '望京街道',
    '望京西': '望京街道',
    '酒仙桥': '酒仙桥街道',
    '双井': '双井街道',
    '劲松': '劲松街道',
    '潘家园': '潘家园街道',
    '团结湖': '团结湖街道',
    '朝外': '朝外街道',
    '呼家楼': '呼家楼街道',
    '左家庄': '左家庄街道',
    '安贞': '安贞街道',
    '亚运村': '亚运村街道',
    '小关': '小关街道',
    '奥运村': '奥运村街道',
    '来广营': '来广营地区',
    '常营': '常营地区',
    '豆各庄': '豆各庄地区',
    '十八里店': '十八里店地区',
    '王四营': '王四营地区',
    '高碑店': '高碑店地区',

    # --- 海淀区 ---
    '中关村': '中关村街道',
    '五道口': '学院路街道',
    '学院路': '学院路街道',
    '知春路': '中关村街道',
    '上地': '上地街道',
    '西二旗': '上地街道',
    '清河': '清河街道',
    '西三旗': '西三旗街道',
    '万柳': '海淀街道',
    '双榆树': '中关村街道',
    '清华': '清华园街道',
    '北大': '燕园街道',

    # --- 丰台区 ---
    '方庄': '方庄街道',
    '刘家窑': '东铁匠营街道',
    '蒲黄榆': '东铁匠营街道',
    '六里桥': '六里桥街道',
    '丰台镇': '丰台街道',
    '马家堡': '马家堡街道',

    # --- 石景山区 ---
    '古城': '古城街道',
    '八角': '八角街道',
    '苹果园': '苹果园街道',
    '鲁谷': '鲁谷街道',

    # --- 通州区 ---
    '梨园': '梨园镇',
    '九棵树': '梨园镇',
    '通州北苑': '北苑街道',
    '新华大街': '新华街道',
    '万达': '北苑街道',

    # --- 大兴区 ---
    '黄村': '黄村镇',
    '亦庄': '亦庄镇',
    '旧宫': '旧宫镇',
    '西红门': '西红门镇',

    # --- 其它区 ---
    '京汉': '京汉大道',
    '新发地': '花乡街道',
}


# ============================================================
# 北京行政区正则模式
# ============================================================
DISTRICT_PATTERN = r'(东城区|西城区|朝阳区|海淀区|丰台区|石景山区|通州区|大兴区|房山区|门头沟区|昌平区|顺义区|平谷区|怀柔区|密云区|延庆区)'


def parse_street_class(address: str) -> str:
    """
    解析联系地址 → 街道分类名
    匹配策略（逐级回退）:
      1. 完整街道名匹配
      2. FALLBACK 别名匹配
      3. 区名 + 街道名模式
      4. 区名 + 地标名模式
      5. 返回"未归类"
    """
    if not address or len(address) < 6:
        return '未归类'

    # 策略 1: 尝试匹配已有的街道名格式
    # 如"朝阳区望京街道"、"大栅栏街道"
    for street in sorted(FALLBACK_STREET_ALIAS.values(), key=len, reverse=True):
        if street in address:
            district_match = re.search(DISTRICT_PATTERN, address)
            district = district_match.group(1) if district_match else ''
            return f"{district}{street}" if district else street

    # 策略 2: 通过别名查找
    for alias, street in sorted(FALLBACK_STREET_ALIAS.items(), key=lambda x: len(x[0]), reverse=True):
        if alias in address:
            district_match = re.search(DISTRICT_PATTERN, address)
            district = district_match.group(1) if district_match else ''
            return f"{district}{street}" if district else street

    # 策略 3: 提取"XX区 + 关键词"
    district_match = re.search(DISTRICT_PATTERN, address)
    if district_match:
        district = district_match.group(1)
        # 提取区名后的地名关键词
        remaining = address[address.index(district) + len(district):]
        # 去掉门牌号和邮编
        remaining = re.sub(r'\d+号.*$', '', remaining)
        remaining = re.sub(r'\d{6}', '', remaining)
        # 取前 4 个有效字符
        if remaining.strip():
            key = remaining.strip()[:4]
            # 去掉"路"、"街"、"巷"后的无关内容
            key = re.sub(r'[^\u4e00-\u9fa5]', '', key)
            if key:
                return f"{district}{key}"

    # 策略 4: 直接用地标名
    for road in ['环路', '高速', '快速路']:
        if road in address:
            m = re.search(rf'([\u4e00-\u9fa5]+{road})', address)
            if m:
                return m.group(1)

    return '未归类'


def main():
    if len(sys.argv) < 2:
        print("用法: python phase3_address_classify.py <Excel文件路径>")
        sys.exit(1)

    excel_path = os.path.abspath(sys.argv[1])
    if not os.path.isfile(excel_path):
        print(f"文件不存在: {excel_path}")
        sys.exit(1)

    import openpyxl
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    # 找"联系地址"列和最后列
    headers = [cell.value for cell in ws[1]]
    if '联系地址' not in headers:
        print("错误: 未找到'联系地址'列")
        sys.exit(1)

    addr_col = headers.index('联系地址') + 1

    # 添加"街道分类"列
    classify_col = len(headers) + 1
    ws.cell(1, classify_col, '街道分类')

    classified_count = 0
    unclassified_count = 0

    for row in range(2, ws.max_row + 1):
        addr = ws.cell(row, addr_col).value or ''
        street_class = parse_street_class(str(addr))
        ws.cell(row, classify_col, street_class)

        if street_class == '未归类':
            unclassified_count += 1
        else:
            classified_count += 1

    # 保存为 _已分类.xlsx
    base, ext = os.path.splitext(excel_path)
    output_path = f"{base}_已分类{ext}"
    wb.save(output_path)

    print(f"完成: {classified_count} 已分类, {unclassified_count} 未归类")
    print(f"输出: {output_path}")


if __name__ == "__main__":
    main()
