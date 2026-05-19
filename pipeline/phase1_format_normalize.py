"""
Phase 1 — 格式标准化
将各种格式的源文件（PPTX/DOCX/JPG）统一为 PNG 图片

用法: python phase1_format_normalize.py <输入目录> <输出目录>
"""

import os
import sys
import zipfile
import shutil
from pathlib import Path


def normalize_pptx(input_path: str, output_dir: str) -> list:
    """
    从 PPTX 中提取所有图片
    PPTX 本质是 ZIP 包，图片在 ppt/media/ 目录下
    """
    images = []
    try:
        with zipfile.ZipFile(input_path, 'r') as z:
            for name in z.namelist():
                if name.startswith('ppt/media/') and not name.endswith('/'):
                    ext = os.path.splitext(name)[1].lower()
                    if ext in ('.png', '.jpg', '.jpeg', '.gif', '.bmp'):
                        data = z.read(name)
                        base_name = os.path.splitext(os.path.basename(input_path))[0]
                        img_name = f"{base_name}_{Path(name).stem}.png"
                        img_path = os.path.join(output_dir, img_name)
                        with open(img_path, 'wb') as f:
                            f.write(data)
                        images.append(img_path)
    except zipfile.BadZipFile:
        print(f"  [SKIP] 非 ZIP 格式: {input_path}")
    except Exception as e:
        print(f"  [ERROR] 处理失败: {input_path} — {e}")
    return images


def normalize_docx(input_path: str, output_dir: str) -> list:
    """
    从 DOCX 中提取所有图片
    DOCX 本质是 ZIP 包，图片在 word/media/ 目录下
    """
    images = []
    try:
        with zipfile.ZipFile(input_path, 'r') as z:
            for name in z.namelist():
                if name.startswith('word/media/') and not name.endswith('/'):
                    data = z.read(name)
                    base_name = os.path.splitext(os.path.basename(input_path))[0]
                    img_name = f"{base_name}_{Path(name).stem}.png"
                    img_path = os.path.join(output_dir, img_name)
                    # 如果是 JPG 也存为 PNG 命名，保持统一
                    if name.lower().endswith(('.png', '.jpg', '.jpeg')):
                        with open(img_path, 'wb') as f:
                            f.write(data)
                        images.append(img_path)
    except zipfile.BadZipFile:
        print(f"  [SKIP] 非 ZIP 格式: {input_path}")
    except Exception as e:
        print(f"  [ERROR] 处理失败: {input_path} — {e}")
    return images


def normalize_image(input_path: str, output_dir: str) -> list:
    """直接复制图片文件"""
    ext = os.path.splitext(input_path)[1].lower()
    if ext in ('.jpg', '.jpeg', '.png', '.bmp', '.gif'):
        base_name = os.path.splitext(os.path.basename(input_path))[0]
        out_path = os.path.join(output_dir, f"{base_name}.png")
        try:
            shutil.copy2(input_path, out_path)
            return [out_path]
        except Exception as e:
            print(f"  [ERROR] 复制失败: {input_path} — {e}")
    return []


def main():
    if len(sys.argv) < 3:
        print("用法: python phase1_format_normalize.py <输入目录> <输出目录>")
        sys.exit(1)

    input_root = os.path.abspath(sys.argv[1])
    output_root = os.path.abspath(sys.argv[2])

    if not os.path.isdir(input_root):
        print(f"输入目录不存在: {input_root}")
        sys.exit(1)

    os.makedirs(output_root, exist_ok=True)
    total_files = 0
    total_images = 0

    # 遍历输入目录
    for item in os.listdir(input_root):
        item_path = os.path.join(input_root, item)
        if not os.path.isfile(item_path):
            continue

        # 以文件名建子目录（保留客户维度）
        base_name = os.path.splitext(item)[0]
        client_dir = os.path.join(output_root, base_name)
        os.makedirs(client_dir, exist_ok=True)

        ext = item.lower()
        images = []
        if ext.endswith('.pptx'):
            images = normalize_pptx(item_path, client_dir)
        elif ext.endswith('.docx'):
            images = normalize_docx(item_path, client_dir)
        elif ext.endswith(('.jpg', '.jpeg', '.png', '.bmp', '.gif')):
            images = normalize_image(item_path, client_dir)

        total_files += 1
        total_images += len(images)
        status = "✓" if images else "⏭"
        print(f"  [{status}] {item} → {len(images)} 张图")

    print(f"\n完成: {total_files} 个文件, {total_images} 张图片 → {output_root}")


if __name__ == "__main__":
    main()
