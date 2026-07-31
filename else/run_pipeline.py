r"""
One Page 解析 Pipeline

将文件转换和文档解析集成为一个入口。
每个文件的转换和解析耗时会记录到 logs/pipeline_timing.log。

使用方式:
    # 全流程: 转换 + 解析
    python run_pipeline.py all

    # 单独运行某一步
    python run_pipeline.py convert      # 仅转换 Word/PPT → PDF
    python run_pipeline.py parse        # 仅解析 PDF → content_list.json

    # 指定解析器
    python run_pipeline.py all --parser mineru

    # 跳过转换（如果文件已经是PDF，直接放在 03_converted_pdf/ 即可）
    python run_pipeline.py all --skip-convert
"""

import argparse
import io
import os
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Tuple

# 强制 stdout/stderr 使用 UTF-8 编码，避免 Windows 终端中文输出报错
if sys.stdout.encoding != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
if sys.stderr.encoding != "utf-8":
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")


# ---------------------------------------------------------------------------
# 路径配置
# ---------------------------------------------------------------------------

SCRIPT_DIR = Path(__file__).resolve().parent
SOURCE_DIR = SCRIPT_DIR / "02_source_documents"
PDF_DIR = SCRIPT_DIR / "03_converted_pdf"
KNOWLEDGE_DIR = SCRIPT_DIR / "00_dscm_knowledge"
LOG_DIR = SCRIPT_DIR / "logs"

CONVERT_SCRIPT = SCRIPT_DIR / "convert_to_pdf.py"
PARSER_SCRIPT = SCRIPT_DIR / "DocParser" / "BatchDocParser.py"

# 支持的 Office 文件格式（同 convert_to_pdf.py）
OFFICE_EXTENSIONS = {".docx", ".doc", ".rtf", ".odt", ".pptx", ".ppt"}

# 子进程环境变量：强制 UTF-8 编码，避免中文输出时 charmap 编码错误
SUBPROCESS_ENV = {**os.environ, "PYTHONIOENCODING": "utf-8"}


# ---------------------------------------------------------------------------
# 计时日志
# ---------------------------------------------------------------------------

class TimingLogger:
    """记录每个文件在各步骤的处理耗时，最终写入日志文件。"""

    def __init__(self):
        self.records: List[Dict] = []
        self.start_time: str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def add(self, filename: str, step: str, elapsed: float, status: str):
        self.records.append({
            "filename": filename,
            "step": step,
            "elapsed_sec": round(elapsed, 2),
            "status": status,
        })

    def save(self, log_path: Path):
        """将计时记录写入日志文件。"""
        log_path.parent.mkdir(parents=True, exist_ok=True)

        lines: List[str] = []
        lines.append(f"Pipeline Timing Log")
        lines.append(f"运行时间: {self.start_time}")
        lines.append(f"记录条目: {len(self.records)}")
        lines.append("=" * 80)
        lines.append("")

        # 按步骤分组输出
        for step_name in ["convert", "parse"]:
            step_records = [r for r in self.records if r["step"] == step_name]
            if not step_records:
                continue

            step_label = "文件转换 (PPT → PDF)" if step_name == "convert" else "文档解析 (PDF → JSON)"
            lines.append(f"[{step_label}]")
            lines.append("-" * 80)
            lines.append(f"{'文件名':<55} {'耗时':>10} {'状态':>8}")
            lines.append("-" * 80)

            total_time = 0.0
            success_count = 0
            for r in step_records:
                status_str = "OK" if r["status"] == "success" else "FAIL"
                if r["status"] == "success":
                    success_count += 1
                total_time += r["elapsed_sec"]
                # 文件名过长时截断显示
                name_display = r["filename"] if len(r["filename"]) <= 53 else r["filename"][:50] + "..."
                lines.append(f"{name_display:<55} {r['elapsed_sec']:>8.2f}s {status_str:>6}")

            lines.append("-" * 80)
            lines.append(f"{'合计':<55} {total_time:>8.2f}s  {success_count}/{len(step_records)}")
            lines.append("")

        # 总耗时汇总
        total_all = sum(r["elapsed_sec"] for r in self.records)
        lines.append("=" * 80)
        lines.append(f"总计处理文件: {len(self.records)} 条记录 | 总耗时: {total_all:.2f}s ({total_all/60:.1f}min)")
        lines.append("")

        with log_path.open("w", encoding="utf-8") as f:
            f.write("\n".join(lines))

        print(f"\n计时日志已保存: {log_path}")


# 全局计时器实例
timing = TimingLogger()


# ---------------------------------------------------------------------------
# 各步骤执行函数（逐文件计时）
# ---------------------------------------------------------------------------

def step_convert() -> bool:
    """Step 1: Word/PPT → PDF（逐文件转换并计时）"""
    print("\n" + "=" * 60)
    print("Step 1: 文件转换 (Word/PPT → PDF)")
    print(f"  输入: {SOURCE_DIR}")
    print(f"  输出: {PDF_DIR}")
    print("=" * 60)

    if not SOURCE_DIR.is_dir() or not any(SOURCE_DIR.iterdir()):
        print("  跳过: 02_source_documents/ 为空或不存在")
        return True

    # 收集待转换文件
    files = sorted(
        f for f in SOURCE_DIR.iterdir()
        if f.is_file() and f.suffix.lower() in OFFICE_EXTENSIONS
    )

    if not files:
        print("  跳过: 02_source_documents/ 中没有支持的 Office 文件")
        return True

    PDF_DIR.mkdir(parents=True, exist_ok=True)
    print(f"  找到 {len(files)} 个待转换文件")

    all_ok = True
    for i, file_path in enumerate(files, 1):
        print(f"\n  [{i}/{len(files)}] 转换: {file_path.name} ... ", end="", flush=True)
        start = time.time()

        result = subprocess.run(
            [sys.executable, str(CONVERT_SCRIPT), str(file_path), "--output", str(PDF_DIR)],
            cwd=str(SCRIPT_DIR),
            capture_output=True,
            text=True,
            encoding="utf-8",
            env=SUBPROCESS_ENV,
        )

        elapsed = time.time() - start

        if result.returncode == 0:
            print(f"完成 ({elapsed:.1f}s)")
            timing.add(file_path.name, "convert", elapsed, "success")
        else:
            print(f"失败 ({elapsed:.1f}s)")
            if result.stderr:
                print(f"    错误: {result.stderr.strip()[:200]}")
            timing.add(file_path.name, "convert", elapsed, "failed")
            all_ok = False

    return all_ok


def step_parse(parser: str = "mineru") -> bool:
    """Step 2: PDF → content_list.json（逐文件解析并计时）"""
    print("\n" + "=" * 60)
    print("Step 2: 文档解析 (PDF → content_list.json)")
    print(f"  输入: {PDF_DIR}")
    print(f"  输出: {KNOWLEDGE_DIR}")
    print(f"  解析器: {parser}")
    print("=" * 60)

    if not PDF_DIR.is_dir() or not any(PDF_DIR.glob("*.pdf")):
        print("  跳过: 03_converted_pdf/ 中没有 PDF 文件")
        return True

    # 收集待解析 PDF
    pdf_files = sorted(PDF_DIR.glob("*.pdf"))
    print(f"  找到 {len(pdf_files)} 个待解析 PDF 文件")

    KNOWLEDGE_DIR.mkdir(parents=True, exist_ok=True)

    all_ok = True
    for i, pdf_path in enumerate(pdf_files, 1):
        print(f"\n  [{i}/{len(pdf_files)}] 解析: {pdf_path.name} ... ", flush=True)
        start = time.time()

        result = subprocess.run(
            [
                sys.executable, str(PARSER_SCRIPT),
                str(pdf_path),
                "--output", str(KNOWLEDGE_DIR),
                "--parser", parser,
                "--method", "auto",
                "--source", "local",
            ],
            cwd=str(SCRIPT_DIR),
            capture_output=True,
            text=True,
            encoding="utf-8",
            env=SUBPROCESS_ENV,
        )

        elapsed = time.time() - start

        if result.returncode == 0:
            print(f"    完成 ({elapsed:.1f}s)")
            timing.add(pdf_path.name, "parse", elapsed, "success")
        else:
            print(f"    失败 ({elapsed:.1f}s)")
            if result.stderr:
                # 只显示最后几行错误
                err_lines = result.stderr.strip().split("\n")
                for line in err_lines[-3:]:
                    print(f"    错误: {line}")
            timing.add(pdf_path.name, "parse", elapsed, "failed")
            all_ok = False

    return all_ok


# ---------------------------------------------------------------------------
# 组合模式
# ---------------------------------------------------------------------------

def run_all(parser: str, skip_convert: bool) -> bool:
    """全流程: 转换 + 解析"""
    start = time.time()
    print("\n>>> 运行模式: all (转换 + 解析)")

    if not skip_convert:
        if not step_convert():
            print("\n转换步骤失败，流程中止")
            return False

    if not step_parse(parser):
        print("\n解析步骤失败")
        return False

    elapsed = time.time() - start
    print(f"\n{'=' * 60}")
    print(f"全流程完成 | 总耗时: {elapsed:.1f}s ({elapsed/60:.1f}min)")
    print(f"{'=' * 60}")
    return True


# ---------------------------------------------------------------------------
# CLI 入口
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="One Page 解析 Pipeline",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
运行模式:
  all        全流程 (转换 + 解析)
  convert    仅转换 Word/PPT → PDF
  parse      仅解析 PDF → content_list.json

示例:
  python run_pipeline.py all
  python run_pipeline.py all --parser mineru
  python run_pipeline.py all --skip-convert
  python run_pipeline.py convert
  python run_pipeline.py parse
        """,
    )
    parser.add_argument(
        "mode",
        choices=["all", "convert", "parse"],
        help="运行模式",
    )
    parser.add_argument(
        "--parser",
        choices=["mineru", "docling"],
        default="mineru",
        help="文档解析器 (默认: mineru)",
    )
    parser.add_argument(
        "--skip-convert",
        action="store_true",
        help="跳过转换步骤（PDF已就绪时使用）",
    )

    args = parser.parse_args()

    mode = args.mode
    ok = True

    if mode == "all":
        ok = run_all(args.parser, args.skip_convert)
    elif mode == "convert":
        ok = step_convert()
    elif mode == "parse":
        ok = step_parse(args.parser)

    # 如果有计时记录，保存到日志文件
    if timing.records:
        log_file = LOG_DIR / "pipeline_timing.log"
        timing.save(log_file)

    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
