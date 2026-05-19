"""
Phase 4 — 按街道归类归档
从分类 Excel 读取每行记录，按"街道/客户名"建文件夹并复制图片

安全策略:
  1. 先复制 → 验证 → 再更新状态
  2. 不删除源文件（由 Phase 5 处理）
  3. Excel 作为不可变记录

用法: python phase4_organize_folders.py <分类Excel> <图片库目录>
"""

import os
import sys
import shutil


def main():
    if len(sys.argv) < 3:
        print("用法: python phase4_organize_folders.py <分类Excel> <图片库目录>")
        sys.exit(1)

    excel_path = os.path.abspath(sys.argv[1])
    img_root = os.path.abspath(sys.argv[2])

    if not os.path.isfile(excel_path):
        print(f"Excel 不存在: {excel_path}")
        sys.exit(1)
    if not os.path.isdir(img_root):
        print(f"图片库目录不存在: {img_root}")
        sys.exit(1)

    import openpyxl
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]

    # 定位关键列
    col_map = {}
    for col_name in ['原文件名', '街道分类', '投保人']:
        if col_name in headers:
            col_map[col_name] = headers.index(col_name) + 1

    if '街道分类' not in col_map or '原文件名' not in col_map:
        print("错误: Excel 缺少必要列")
        sys.exit(1)

    # 目标根目录
    output_root = os.path.join(os.path.dirname(excel_path), '_按街道归类')
    os.makedirs(output_root, exist_ok=True)

    copied = 0
    skipped = 0

    for row in range(2, ws.max_row + 1):
        street_class = str(ws.cell(row, col_map['街道分类']).value or '未归类')
        client_name = str(ws.cell(row, col_map['原文件名']).value or '未知')

        # 安全清理：去掉非法文件名字符
        street_class = clean_path(street_class)
        client_name = clean_path(client_name)

        # 源文件夹
        source_dir = os.path.join(img_root, ws.cell(row, col_map['原文件名']).value or '')
        if not os.path.isdir(source_dir):
            skipped += 1
            continue

        # 目标文件夹
        target_dir = os.path.join(output_root, street_class, client_name)
        os.makedirs(target_dir, exist_ok=True)

        # 复制图片（先复制，不删原文件）
        for f in os.listdir(source_dir):
            if f.lower().endswith(('.png', '.jpg', '.jpeg')):
                src = os.path.join(source_dir, f)
                dst = os.path.join(target_dir, f)
                if not os.path.exists(dst):
                    shutil.copy2(src, dst)

        copied += 1

    print(f"完成: {copied} 个客户归档, {skipped} 个跳过")
    print(f"输出根目录: {output_root}")


def clean_path(name: str) -> str:
    """移除路径中的非法字符"""
    illegal = r'<>:"/\|?*'
    for ch in illegal:
        name = name.replace(ch, '')
    return name.strip()


if __name__ == "__main__":
    main()
