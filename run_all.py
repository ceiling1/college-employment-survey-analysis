# -*- coding: utf-8 -*-
"""一键复现：数据清洗 → 统计分析 → 图表输出 → 用户分群结果校验。"""
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SCRIPT = ROOT / "src" / "03_data_cleaning_and_analysis.py"

EXPECTED = [
    ROOT / "outputs" / "01_原始数据审计与清洗工作簿.xlsx",
    ROOT / "data" / "cleaned" / "02_正式清洗后数据集.xlsx",
    ROOT / "data" / "spss" / "02b_SPSS导入数据集.xlsx",
    ROOT / "outputs" / "04b_统计分析结果汇总.xlsx",
    ROOT / "figures" / "图1_技术路线.png",
    ROOT / "figures" / "图12_群体分布.png",
]


def main():
    start = time.time()
    print(f"[1/3] 运行分析脚本: {SCRIPT}")
    subprocess.run([sys.executable, str(SCRIPT)], cwd=str(ROOT), check=True)
    print("[2/3] 校验关键输出文件")
    missing = [str(p.relative_to(ROOT)) for p in EXPECTED if not p.exists() or p.stat().st_size == 0]
    if missing:
        raise SystemExit("缺少输出文件: " + ", ".join(missing))
    print("[3/3] 输出文件齐全")
    print(f"完成，用时 {time.time() - start:.1f} 秒")


if __name__ == "__main__":
    main()