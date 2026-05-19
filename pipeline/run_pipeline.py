"""
一键全管道执行
依次运行 Phase 1 → 2 → 3 → 4 → 5

用法: python run_pipeline.py <源文件目录> <输出目录>
"""

import os
import sys
import subprocess


def run_phase(script: str, args: list, phase_name: str) -> bool:
    """执行单阶段"""
    print(f"\n{'='*60}")
    print(f"Phase {phase_name}")
    print(f"{'='*60}")

    cmd = [sys.executable, script] + args
    result = subprocess.run(cmd, capture_output=False)

    if result.returncode != 0:
        print(f"\n[失败] Phase {phase_name} 退出码: {result.returncode}")
        return False

    print(f"\n[完成] Phase {phase_name}")
    return True


def main():
    if len(sys.argv) < 3:
        print("用法: python run_pipeline.py <源文件目录> <输出目录>")
        sys.exit(1)

    src = os.path.abspath(sys.argv[1])
    out = os.path.abspath(sys.argv[2])

    if not os.path.isdir(src):
        print(f"源文件目录不存在: {src}")
        sys.exit(1)

    os.makedirs(out, exist_ok=True)

    script_dir = os.path.dirname(os.path.abspath(__file__))

    phases = [
        ('1-格式标准化',     'phase1_format_normalize.py', [src, out]),
        ('2-OCR提取14字段', 'phase2_extract_14fields.py', [out]),
        ('3-地址分类',       'phase3_address_classify.py', [os.path.join(out, '14字段提取结果.xlsx')]),
        ('4-归档整理',       'phase4_organize_folders.py', [os.path.join(out, '14字段提取结果_已分类.xlsx'), out]),
        ('5-安全清理',       'phase5_cleanup.py',           [src, '--dry-run']),
    ]

    for name, script, args in phases:
        script_path = os.path.join(script_dir, script)
        if not os.path.isfile(script_path):
            print(f"脚本不存在: {script_path}")
            sys.exit(1)

        if not run_phase(script_path, args, name):
            print(f"管道中止于 Phase {name}")
            sys.exit(1)

    print(f"\n{'='*60}")
    print("全部 Phase 执行完成!")
    print(f"输出目录: {out}")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
