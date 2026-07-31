# run_mineru.py
# -*- coding: utf-8 -*-
"""
一键运行 MinerU。
使用：双击 / 在 mineru_backup 这个 conda 环境里 `python run_mineru.py`
每次只要改下面的 ===== 配置区 ===== 即可。
"""
import sys
from pathlib import Path

# ============== 配置区（每次只改这里） ==============
INPUT_PATH  = r"D:\FelixWang_work\one_page_parse\03_converted_pdf\One Page L202STA1 OUTSIDETABLEVACUUMALARM.pdf"
OUTPUT_DIR  = r"D:\FelixWang_work\one_page_parse\04_mineru_parsed"
BACKEND     = "vlm-transformers"   # 也可以是 'pipeline' 等
SOURCE      = "local"
LANG        = "ch"
DEVICE      = "cuda"               # 没有 GPU 就改成 'cpu'
# ===================================================

def main():
    # 防呆：检查输入存在、输出目录自动建
    in_path = Path(INPUT_PATH)
    if not in_path.exists():
        sys.exit(f"[ERR] 输入不存在: {in_path}")
    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)

    # 拼出和你 cmd 里完全一样的 argv
    sys.argv = [
        "mineru",
        "-p", str(in_path),
        "-o", OUTPUT_DIR,
        "-b", BACKEND,
        "--source", SOURCE,
        "-l", LANG,
        "-d", DEVICE,
    ]
    print("[INFO] argv =", sys.argv)

    # 直接调用 MinerU 的入口函数
    from mineru.cli.client import main as mineru_main
    mineru_main()

if __name__ == "__main__":
    main()