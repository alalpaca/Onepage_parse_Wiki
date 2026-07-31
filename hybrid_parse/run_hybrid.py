"""
run_hybrid.py - 融合解析管道 CLI 入口
========================================

将 python-pptx + PDF 截图 + VLM 校验三种方法融合，
对 One Page Issue Report 实现精准结构化提取。

管道流程:
    ┌────────────────────────────────────────────────────────┐
    │ 1. PDF 转换: PPTX → PDF (COM 自动化，如果 PDF 不存在)    │
    │ 2. python-pptx 提取: 全量文本 + 元数据 + 图片区域 bbox   │
    │ 3. PDF 区域截图: 对图片区域做高清截图（保留标注）         │
    │ 4. VLM 校验: GPT-4o Vision 检查遗漏/错误并补全           │
    │ 5. 融合输出: 合并三方结果 → 结构化 JSON + Markdown       │
    └────────────────────────────────────────────────────────┘

使用方式:
    # 处理单个文件
    python run_hybrid.py report.pptx

    # 处理整个目录
    python run_hybrid.py 02_source_documents/

    # 指定输出目录
    python run_hybrid.py 02_source_documents/ -o 08_hybrid_output

    # 跳过 VLM 校验（节省 API 费用）
    python run_hybrid.py report.pptx --no-vlm

    # 跳过 PDF 转换（假设 PDF 已存在）
    python run_hybrid.py report.pptx --skip-convert

    # 同时输出 Markdown
    python run_hybrid.py report.pptx --md
"""

import io
import sys
import time
import argparse
import subprocess
from pathlib import Path
from typing import List, Optional

# 强制 UTF-8 输出
if sys.stdout.encoding != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")


# ---------------------------------------------------------------------------
# 路径配置
# ---------------------------------------------------------------------------

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent

DEFAULT_SOURCE_DIR = PROJECT_ROOT / "02_source_documents"
DEFAULT_PDF_DIR = PROJECT_ROOT / "03_converted_pdf"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "08_hybrid_output"
CONVERT_SCRIPT = PROJECT_ROOT / "FIle_transfer" / "convert_to_pdf.py"

# LibreOffice 常见安装路径（Windows）
LIBREOFFICE_PATHS = [
    Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
    Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
    Path(r"D:\Program Files\LibreOffice\program\soffice.exe"),
]


# ---------------------------------------------------------------------------
# Step 1: PDF 转换
# ---------------------------------------------------------------------------

def _find_libreoffice() -> Optional[Path]:
    """查找 LibreOffice 可执行文件路径。"""
    for p in LIBREOFFICE_PATHS:
        if p.exists():
            return p
    # 尝试 PATH 中查找
    import shutil
    soffice = shutil.which("soffice")
    if soffice:
        return Path(soffice)
    return None


def _convert_with_libreoffice(pptx_path: Path, pdf_dir: Path) -> bool:
    """使用 LibreOffice 将文件转换为 PDF。"""
    soffice = _find_libreoffice()
    if not soffice:
        return False

    try:
        result = subprocess.run(
            [str(soffice), "--headless", "--convert-to", "pdf",
             "--outdir", str(pdf_dir), str(pptx_path)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        return result.returncode == 0
    except Exception:
        return False


def _convert_with_com(pptx_path: Path, pdf_dir: Path) -> bool:
    """使用 COM 自动化 (Microsoft Office) 将文件转换为 PDF。"""
    if not CONVERT_SCRIPT.exists():
        return False

    try:
        result = subprocess.run(
            [sys.executable, str(CONVERT_SCRIPT), str(pptx_path), "--output", str(pdf_dir)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        return result.returncode == 0
    except Exception:
        return False


def ensure_pdf(pptx_path: Path, pdf_dir: Path, skip_convert: bool = False) -> Optional[Path]:
    """
    确保对应的 PDF 文件存在。
    优先使用 COM 自动化 (Office)，失败则回退到 LibreOffice。

    Returns:
        PDF 文件路径，如果转换失败返回 None
    """
    pdf_path = pdf_dir / f"{pptx_path.stem}.pdf"

    if pdf_path.exists():
        return pdf_path

    if skip_convert:
        print(f"  [WARN] PDF 不存在且跳过转换: {pdf_path.name}")
        return None

    pdf_dir.mkdir(parents=True, exist_ok=True)

    print(f"  [PDF] 转换中: {pptx_path.name} → PDF ...", end=" ", flush=True)
    start = time.time()

    # 尝试方案 1: COM 自动化 (Microsoft Office)
    if _convert_with_com(pptx_path, pdf_dir) and pdf_path.exists():
        elapsed = time.time() - start
        print(f"完成 [Office] ({elapsed:.1f}s)")
        return pdf_path

    # 尝试方案 2: LibreOffice
    if _convert_with_libreoffice(pptx_path, pdf_dir) and pdf_path.exists():
        elapsed = time.time() - start
        print(f"完成 [LibreOffice] ({elapsed:.1f}s)")
        return pdf_path

    # 都失败了
    elapsed = time.time() - start
    print(f"失败 ({elapsed:.1f}s)")
    libre = _find_libreoffice()
    if not libre:
        print(f"       未找到 Office 或 LibreOffice，请安装其中一个")
    else:
        print(f"       转换异常，请检查文件是否损坏")
    return None


# ---------------------------------------------------------------------------
# Step 2-5: 单文件完整管道
# ---------------------------------------------------------------------------

def process_single_file(
    pptx_path: Path,
    output_dir: Path,
    pdf_dir: Path,
    skip_convert: bool = False,
    no_vlm: bool = False,
    emit_md: bool = False,
) -> dict:
    """
    对单个 PPTX 文件运行完整的融合管道。

    Returns:
        处理结果摘要 dict
    """
    file_stem = pptx_path.stem
    file_output_dir = output_dir / file_stem
    file_output_dir.mkdir(parents=True, exist_ok=True)

    summary = {
        "file": pptx_path.name,
        "steps_completed": [],
        "errors": [],
    }

    # --- Step 1: 确保 PDF 存在 ---
    pdf_path = ensure_pdf(pptx_path, pdf_dir, skip_convert)

    # --- Step 2: python-pptx 全量提取 ---
    print(f"  [PPTX] 提取文本 + 元数据 ...", end=" ", flush=True)
    start = time.time()

    try:
        from hybrid_parse.pptx_extractor import extract_pptx
        pptx_result = extract_pptx(pptx_path)
        elapsed = time.time() - start

        if "error" in pptx_result:
            print(f"警告: {pptx_result['error']} ({elapsed:.1f}s)")
            summary["errors"].append(pptx_result["error"])
            return summary
        else:
            sections = pptx_result.get("sections", {})
            text_len = sum(len(v) for v in sections.values())
            print(f"完成 ({elapsed:.1f}s) | {text_len} 字符, {len(pptx_result.get('image_regions', []))} 图片区域")
            summary["steps_completed"].append("pptx_extract")

    except Exception as e:
        elapsed = time.time() - start
        print(f"失败 ({elapsed:.1f}s) | {e}")
        summary["errors"].append(f"PPTX 提取失败: {e}")
        return summary

    # --- Step 3: PDF 区域截图 ---
    screenshot_results = []
    if pdf_path and pptx_result.get("image_regions"):
        print(f"  [IMG] 截取图片区域 ...", end=" ", flush=True)
        start = time.time()

        try:
            from hybrid_parse.pdf_screenshot import screenshot_multiple_regions

            main_slide_idx = pptx_result.get("main_slide_index", 0)
            regions = pptx_result["image_regions"]

            screenshot_results = screenshot_multiple_regions(
                pdf_path=pdf_path,
                page_index=main_slide_idx,
                regions=regions,
                output_dir=file_output_dir / "images",
                file_stem=file_stem,
            )

            success_count = sum(1 for r in screenshot_results if r.get("success"))
            elapsed = time.time() - start
            print(f"完成 ({elapsed:.1f}s) | {success_count}/{len(regions)} 区域截图成功")
            summary["steps_completed"].append("pdf_screenshot")

        except Exception as e:
            elapsed = time.time() - start
            print(f"失败 ({elapsed:.1f}s) | {e}")
            summary["errors"].append(f"PDF 截图失败: {e}")

    elif not pdf_path:
        print(f"  [IMG] 跳过（无 PDF 文件）")
    else:
        print(f"  [IMG] 跳过（未检测到图片区域）")

    # --- Step 3.5: 提取超链接 ---
    hyperlinks = []
    if pdf_path:
        try:
            from hybrid_parse.pdf_screenshot import extract_hyperlinks
            hyperlinks = extract_hyperlinks(pdf_path)
            if hyperlinks:
                print(f"  [LINK] 提取到 {len(hyperlinks)} 个超链接")
        except Exception as e:
            summary["errors"].append(f"超链接提取失败: {e}")

    # --- Step 4: VLM 校验 ---
    vlm_result = None
    if not no_vlm:
        # VLM 需要页面截图作为输入
        page_screenshot_path = file_output_dir / "images" / f"{file_stem}_full_page.png"

        if pdf_path:
            print(f"  [VLM] 生成页面截图 + 调用校验 ...", end=" ", flush=True)
            start = time.time()

            try:
                from hybrid_parse.pdf_screenshot import screenshot_full_page
                from hybrid_parse.vlm_verifier import verify_extraction_sync

                # 截取整页
                main_slide_idx = pptx_result.get("main_slide_index", 0)
                page_shot = screenshot_full_page(
                    pdf_path, main_slide_idx, page_screenshot_path
                )

                if page_shot.get("success"):
                    vlm_result = verify_extraction_sync(pptx_result, page_screenshot_path)
                    elapsed = time.time() - start

                    status = vlm_result.get("verification_status", "unknown")
                    confidence = vlm_result.get("confidence", 0)
                    print(f"完成 ({elapsed:.1f}s) | 状态: {status}, 置信度: {confidence:.0%}")
                    summary["steps_completed"].append("vlm_verify")
                else:
                    elapsed = time.time() - start
                    print(f"跳过 ({elapsed:.1f}s) | 页面截图失败")

            except Exception as e:
                elapsed = time.time() - start
                print(f"失败 ({elapsed:.1f}s) | {e}")
                summary["errors"].append(f"VLM 校验失败: {e}")
        else:
            print(f"  [VLM] 跳过（无 PDF 文件，无法生成截图）")
    else:
        print(f"  [VLM] 跳过（已禁用）")

    # --- Step 5: 融合输出 ---
    print(f"  [OUT] 生成最终结果 ...", end=" ", flush=True)

    try:
        from hybrid_parse.merger import merge_results, save_final_result, render_markdown

        final_result = merge_results(
            pptx_result=pptx_result,
            screenshot_results=screenshot_results,
            vlm_result=vlm_result,
            hyperlinks=hyperlinks,
        )

        output_path = save_final_result(final_result, file_output_dir, file_stem)
        print(f"完成 → {output_path.name}")
        summary["steps_completed"].append("merge_output")
        summary["output_path"] = str(output_path)

        # 可选 Markdown 输出
        if emit_md:
            md_content = render_markdown(final_result)
            md_path = file_output_dir / f"{file_stem}_hybrid.md"
            md_path.write_text(md_content, encoding="utf-8")
            print(f"       +md → {md_path.name}")

    except Exception as e:
        print(f"失败 | {e}")
        summary["errors"].append(f"融合输出失败: {e}")

    return summary


# ---------------------------------------------------------------------------
# CLI 入口
# ---------------------------------------------------------------------------

def collect_pptx_files(path: Path, recursive: bool = False) -> List[Path]:
    """收集 PPTX 文件。"""
    if path.is_file():
        if path.suffix.lower() in (".pptx", ".ppt"):
            return [path]
        return []
    elif path.is_dir():
        pattern = "**/*.pptx" if recursive else "*.pptx"
        return sorted(path.glob(pattern))
    return []


def main():
    parser = argparse.ArgumentParser(
        description="融合解析管道: python-pptx + PDF截图 + VLM校验",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=f"""
管道流程:
  1. PDF 转换 (PPTX → PDF, 如果 PDF 不存在)
  2. python-pptx 文本提取 (全量结构化)
  3. PDF 区域截图 (保留图片标注)
  4. VLM 校验补漏 (Azure GPT-4o Vision)
  5. 融合输出 (JSON + Markdown)

默认路径:
  输入: {DEFAULT_SOURCE_DIR}
  PDF:  {DEFAULT_PDF_DIR}
  输出: {DEFAULT_OUTPUT_DIR}

示例:
  python run_hybrid.py                            # 处理默认目录
  python run_hybrid.py report.pptx               # 处理单文件
  python run_hybrid.py 02_source_documents/ --md  # 批量 + Markdown
  python run_hybrid.py report.pptx --no-vlm      # 跳过 VLM 校验
        """,
    )
    parser.add_argument(
        "path", nargs="?", default=None,
        help=f"PPTX 文件或目录 (默认: {DEFAULT_SOURCE_DIR})",
    )
    parser.add_argument(
        "-o", "--output", type=str, default=None,
        help=f"输出目录 (默认: {DEFAULT_OUTPUT_DIR})",
    )
    parser.add_argument(
        "--pdf-dir", type=str, default=None,
        help=f"PDF 文件目录 (默认: {DEFAULT_PDF_DIR})",
    )
    parser.add_argument(
        "--no-vlm", action="store_true",
        help="禁用 VLM 校验步骤（节省 API 费用）",
    )
    parser.add_argument(
        "--skip-convert", action="store_true",
        help="跳过 PDF 转换（假设 PDF 已存在）",
    )
    parser.add_argument(
        "--md", action="store_true",
        help="同时输出 Markdown 报告",
    )
    parser.add_argument(
        "-r", "--recursive", action="store_true",
        help="递归搜索目录",
    )

    args = parser.parse_args()

    # 解析路径
    input_path = Path(args.path) if args.path else DEFAULT_SOURCE_DIR
    output_dir = Path(args.output) if args.output else DEFAULT_OUTPUT_DIR
    pdf_dir = Path(args.pdf_dir) if args.pdf_dir else DEFAULT_PDF_DIR

    # 收集文件
    if not input_path.exists():
        print(f"路径不存在: {input_path}")
        sys.exit(1)

    files = collect_pptx_files(input_path, args.recursive)
    if not files:
        print(f"未找到 PPTX 文件: {input_path}")
        sys.exit(1)

    # 开始处理
    print("=" * 70)
    print("  融合解析管道 (Hybrid Parse Pipeline)")
    print("=" * 70)
    print(f"  输入: {input_path} ({len(files)} 文件)")
    print(f"  PDF:  {pdf_dir}")
    print(f"  输出: {output_dir}")
    print(f"  VLM:  {'启用' if not args.no_vlm else '禁用'}")
    print(f"  转换: {'启用' if not args.skip_convert else '跳过'}")
    print("=" * 70)

    pdf_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    total_start = time.time()
    results = []

    for i, pptx_file in enumerate(files, 1):
        print(f"\n[{i}/{len(files)}] {pptx_file.name}")
        print("-" * 50)

        result = process_single_file(
            pptx_path=pptx_file,
            output_dir=output_dir,
            pdf_dir=pdf_dir,
            skip_convert=args.skip_convert,
            no_vlm=args.no_vlm,
            emit_md=args.md,
        )
        results.append(result)

    # 汇总
    total_elapsed = time.time() - total_start
    success_count = sum(1 for r in results if not r["errors"])
    fail_count = sum(1 for r in results if r["errors"])

    print(f"\n{'=' * 70}")
    print(f"  处理完成 | {success_count} 成功, {fail_count} 有错误, 总耗时 {total_elapsed:.1f}s")
    print(f"  输出目录: {output_dir}")
    print(f"{'=' * 70}")

    if fail_count > 0:
        print(f"\n  有错误的文件:")
        for r in results:
            if r["errors"]:
                print(f"    - {r['file']}: {'; '.join(r['errors'])}")


if __name__ == "__main__":
    main()
