"""
Phase 5 — 安全清理源文件
只清理根目录层级的原始文件，不触碰子目录已归档客户文件夹

安全设计:
  - os.listdir() + os.path.isfile() 双检查
  - 只删根级文件，不递归
  - 支持干跑模式（--dry-run）

用法: python phase5_cleanup.py <工作目录> [--dry-run]
"""

import os
import sys


def main():
    if len(sys.argv) < 2:
        print("用法: python phase5_cleanup.py <工作目录> [--dry-run]")
        sys.exit(1)

    root = os.path.abspath(sys.argv[1])
    dry_run = '--dry-run' in sys.argv

    if not os.path.isdir(root):
        print(f"目录不存在: {root}")
        sys.exit(1)

    # 只删这些扩展名的源文件
    exts = ('.pptx', '.ppt', '.docx', '.doc', '.jpg', '.jpeg', '.png')

    deleted = 0

    # 只扫根目录层
    for f in os.listdir(root):
        fp = os.path.join(root, f)
        if not os.path.isfile(fp):
            continue  # 跳过子目录
        if f.lower().endswith(exts):
            if dry_run:
                print(f"  [干跑] 将删除: {f}")
                deleted += 1
            else:
                try:
                    os.remove(fp)
                    deleted += 1
                except Exception as e:
                    print(f"  [失败] {f} — {e}")

    if dry_run:
        print(f"\n干跑完成: 将删除 {deleted} 个文件（未实际删除）")
        print("去除 --dry-run 执行实际删除")
    else:
        print(f"删除原始文件: {deleted} 个")
        print("注意: 子目录已归档客户文件夹未受影响")


if __name__ == "__main__":
    main()
