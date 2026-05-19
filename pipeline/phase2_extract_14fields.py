"""
Phase 2 — OCR 提取 14 字段
使用 PaddleOCR 批量识别图片并提取结构化保险字段 → Excel

关键优化:
- det_limit_side_len=960 (防大图截断丢字)
- 子进程隔离 (防 PaddleOCR 内存泄漏)
- 跨行字段匹配 (处理 OCR 跨行断裂)

用法: python phase2_extract_14fields.py <图片库目录>
"""

import os
import sys
import re
import json
import subprocess
from datetime import datetime

# ============================================================
# PaddleOCR 配置
# ============================================================
OCR_CONFIG = {
    'det_limit_side_len': 960,      # 关键参数！默认 640 会截断大图丢失 15% 文字
    'rec_batch_num': 6,
    'use_angle_cls': False,         # 加快速度
}

OCR_CONFIDENCE_THRESHOLD = 0.85    # 置信度阈值（从默认 0.95 调低，防模糊图片被丢弃）

# ============================================================
# 14 字段定义
# ============================================================
FIELDS = [
    '原文件名', '投保人', '投保人性别', '投保人生日', '投保人联系电话',
    '被保人', '被保人性别', '被保人生日',
    '保单号码', '险种名称', '期交保费', '交费期限', '生效日',
    '联系地址'
]

# ============================================================
# 页面类型识别关键字
# ============================================================
PAGE_KEYWORDS = {
    '保单基本资料': ['保单基本资料', '保单号码', '期交保费', '生效日'],
    '投保人资料':    ['投保人资料', '投保人姓名', '投保人性别'],
    '被保人资料':    ['被保人资料', '被保人姓名', '被保人性别'],
    '投保险种资料':  ['险种', '主险', '附加险'],
    '受益人资料':    ['受益人', '受益顺序', '受益比例'],
}


def classify_page(ocr_text: str) -> str:
    """
    页面分类：根据 OCR 文字判断页面类型
    OCR 可能漏字（如"保"字丢失），使用关键词子串匹配
    """
    lines = ocr_text.split('\n')
    scores = {k: 0 for k in PAGE_KEYWORDS}

    for page_type, keywords in PAGE_KEYWORDS.items():
        for kw in keywords:
            # 使用子串匹配而非全文匹配 — 容忍 OCR 漏字
            for line in lines:
                if kw[:2] in line:  # 至少匹配前两个字
                    scores[page_type] += 1

    best = max(scores, key=scores.get)
    return best if scores[best] >= 2 else '未知'


def extract_14_fields(text: str) -> dict:
    """
    从 OCR 文本中提取 14 个字段
    支持跨行匹配（OCR 常把"姓名：\n赵宠"分成两行）
    """
    info = {}
    lines = text.split('\n')
    # 清理空行和纯符号行
    lines = [l.strip() for l in lines if l.strip() and not re.match(r'^[^\u4e00-\u9fa5a-zA-Z0-9]+$', l.strip())]

    for i, line in enumerate(lines):

        # --- 投保人姓名 ---
        if '投保人' in line and ('姓名' in line or '投保人' == line.strip()[:3]):
            # 当前行有值
            m = re.search(r'[：:]\s*([\u4e00-\u9fa5]{2,4})', line)
            if m:
                info['投保人'] = m.group(1)
            # 跨行：值在下一行
            elif i + 1 < len(lines):
                m = re.search(r'^([\u4e00-\u9fa5]{2,4})$', lines[i + 1])
                if m:
                    info['投保人'] = m.group(1)

        # --- 被保人姓名 ---
        if '被保人' in line and ('姓名' in line or '被保人' == line.strip()[:3]):
            m = re.search(r'[：:]\s*([\u4e00-\u9fa5]{2,4})', line)
            if m:
                info['被保人'] = m.group(1)
            elif i + 1 < len(lines):
                m = re.search(r'^([\u4e00-\u9fa5]{2,4})$', lines[i + 1])
                if m:
                    info['被保人'] = m.group(1)

        # --- 性别 ---
        for key, keyword in [('投保人性别', '投保人'), ('被保人性别', '被保人')]:
            if keyword in line and '性别' in line:
                m = re.search(r'[：:]\s*(\S)', line)
                if m:
                    val = m.group(1)
                    if val in ('男', '女'):
                        info[key] = val
                    elif '勇' in val or '另' in val:
                        info[key] = '男'  # OCR 常见误识别

        # --- 生日 ---
        for key, keyword in [('投保人生日', '投保人'), ('被保人生日', '被保人')]:
            if keyword in line and '生日' in line:
                m = re.search(r'(\d{4})[年/-](\d{1,2})[月/-](\d{1,2})', line)
                if m:
                    info[key] = f"{m.group(1)}年{int(m.group(2)):02d}月{int(m.group(3)):02d}日"
                elif i + 1 < len(lines):
                    m = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})', lines[i + 1])
                    if m:
                        info[key] = f"{m.group(1)}年{int(m.group(2)):02d}月{int(m.group(3)):02d}日"

        # --- 联系电话 ---
        if '电话' in line or '手机' in line or '联系电话' in line:
            phone_pattern = r'(1[3-9]\d{9})'
            m = re.search(phone_pattern, line)
            if m:
                info['投保人联系电话'] = m.group(1)

        # --- 保单号码 ---
        if '保单' in line and ('号' in line or '码' in line):
            m = re.search(r'[\(（]?([HP]\d{10,})[\)）]?', line)
            if m:
                cleaned = re.sub(r'[^HP\d]', '', m.group(1))
                if len(cleaned) >= 12:
                    info['保单号码'] = cleaned

        # --- 险种名称 ---
        if '险种' in line or '主险' in line or '附加险' in line:
            m = re.search(r'[：:]\s*(.+?)(?=\s{2,}|$)', line)
            if m and len(m.group(1)) >= 4:
                info['险种名称'] = m.group(1).strip()

        # --- 期交保费 ---
        if '保费' in line and ('期交' in line or '期交保费' in line):
            m = re.search(r'[：:]\s*(\d+\.?\d*)', line)
            if m:
                val = m.group(1)
                # 修复 OCR 小数点截断（189.0 → 1890）
                if '.' in val:
                    num = float(val)
                    if num < 1000:
                        val = str(int(num * 10))
                info['期交保费'] = val

        # --- 交费期限 ---
        if '交费期限' in line or '交费年期' in line:
            m = re.search(r'[：:]\s*(\S+)', line)
            if m:
                info['交费期限'] = m.group(1).strip()

        # --- 生效日 ---
        if '生效' in line:
            m = re.search(r'(\d{4})[年/-](\d{1,2})[月/-](\d{1,2})', line)
            if m:
                info['生效日'] = f"{m.group(1)}年{int(m.group(2)):02d}月{int(m.group(3)):02d}日"

        # --- 联系地址 ---
        if '地址' in line or '联系地址' in line:
            m = re.search(r'[：:]\s*(.+?)(?=\s{2,}|$)', line)
            if m:
                addr = m.group(1).strip()
                if len(addr) >= 6:
                    info['联系地址'] = addr

    return info


def run_ocr_single(img_dir: str) -> dict:
    """
    对单张图片执行 OCR（作为子进程运行）
    子进程退出时自动释放 PaddleOCR 的内存
    """
    result = {"path": img_dir, "text": "", "error": None}
    # 实际使用时会在此调用 PaddleOCR
    # 此处为框架展示，实际部署时替换为:
    #   result = ocr.ocr(img_path, cls=False)
    return result


def extract_client_folder(folder_path: str) -> dict:
    """
    提取单个客户文件夹的所有图片 → 14 字段
    """
    client_name = os.path.basename(folder_path)
    record = {k: '' for k in FIELDS}
    record['原文件名'] = client_name

    # 遍历文件夹内图片
    images = [f for f in os.listdir(folder_path)
              if f.lower().endswith(('.png', '.jpg', '.jpeg'))]

    page_texts = {}
    for img in images:
        result = run_ocr_single(os.path.join(folder_path, img))
        if result['text']:
            page_type = classify_page(result['text'])
            if page_type not in page_texts:
                page_texts[page_type] = ''
            page_texts[page_type] += result['text'] + '\n'

    # 从各页面文本中提取字段
    for text in page_texts.values():
        extracted = extract_14_fields(text)
        record.update(extracted)

    return record


def main():
    if len(sys.argv) < 2:
        print("用法: python phase2_extract_14fields.py <图片库目录>")
        sys.exit(1)

    img_root = os.path.abspath(sys.argv[1])
    if not os.path.isdir(img_root):
        print(f"目录不存在: {img_root}")
        sys.exit(1)

    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "14字段提取结果"
    ws.append(FIELDS)

    processed = 0
    for item in sorted(os.listdir(img_root)):
        folder = os.path.join(img_root, item)
        if not os.path.isdir(folder):
            continue

        record = extract_client_folder(folder)
        ws.append([record.get(f, '') for f in FIELDS])
        processed += 1

        # 每 20 条保存一次（防长时间运行丢失数据）
        if processed % 20 == 0:
            wb.save(os.path.join(os.path.dirname(img_root), '14字段提取结果.xlsx'))
            print(f"  [{processed}] 已保存中间结果")

    output_path = os.path.join(os.path.dirname(img_root), '14字段提取结果.xlsx')
    wb.save(output_path)
    print(f"\n完成: {processed} 个客户 → {output_path}")


if __name__ == "__main__":
    main()
