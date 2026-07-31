r"""
Office 文件转 PDF 工具

通过 COM 自动化调用本机 Microsoft Office 将 Word/PPT 文件转换为 PDF。
转换效果与手动"另存为 PDF"完全一致，保留格式、超链接等。

依赖:
    pip install comtypes

使用方式:
    # 默认模式: 从 02_source_documents/ 读取，输出到 03_converted_pdf/
    python convert_to_pdf.py

    # 转换单个文件
    python convert_to_pdf.py "C:\path\to\file.docx"

    # 转换多个文件
    python convert_to_pdf.py file1.docx file2.pptx file3.doc

    # 指定输出目录
    python convert_to_pdf.py input.pptx --output ./pdf_output

    # 转换整个目录下的所有 Office 文件
    python convert_to_pdf.py "C:\path\to\folder" --recursive
"""

import argparse
import sys
import time
from pathlib import Path
from typing import List, Tuple

try:
    import comtypes.client
except ImportError:
    print("错误: 需要安装 comtypes 库")
    print("运行: pip install comtypes")
    sys.exit(1)


# 支持的文件格式
WORD_EXTENSIONS = {".docx", ".doc", ".rtf", ".odt"}
PPT_EXTENSIONS = {".pptx", ".ppt"}
ALL_EXTENSIONS = WORD_EXTENSIONS | PPT_EXTENSIONS

# COM 重试配置
MAX_RETRIES = 3
RETRY_DELAY = 3  # 秒


def _retry_on_com_error(func, *args, retries=MAX_RETRIES, delay=RETRY_DELAY):
    """对 COM 调用添加重试机制，处理 'Call was rejected by callee' 等瞬态错误。"""
    for attempt in range(1, retries + 1):
        try:
            return func(*args)
        except Exception as e:
            # -2147418111 = RPC_E_CALL_REJECTED (Call was rejected by callee)
            # -2147417848 = RPC_E_SERVERCALL_RETRYLATER
            error_code = getattr(e, "args", [None])[0] if hasattr(e, "args") else None
            if error_code in (-2147418111, -2147417848) and attempt < retries:
                print(f"重试 ({attempt}/{retries}, {delay}s后)... ", end="", flush=True)
                time.sleep(delay)
            else:
                raise


def word_to_pdf(input_path: str, output_path: str) -> None:
    """将 Word 文档转换为 PDF。"""
    word = None
    doc = None
    try:
        word = comtypes.client.CreateObject("Word.Application")
        word.Visible = False
        time.sleep(1)  # 等待 Office 就绪
        doc = word.Documents.Open(input_path)
        doc.SaveAs(output_path, FileFormat=17)  # 17 = wdFormatPDF
    finally:
        if doc:
            doc.Close(SaveChanges=False)
        if word:
            word.Quit()


def ppt_to_pdf(input_path: str, output_path: str) -> None:
    """将 PowerPoint 文件转换为 PDF。"""
    ppt = None
    presentation = None
    try:
        ppt = comtypes.client.CreateObject("PowerPoint.Application")
        time.sleep(1)  # 等待 Office 就绪
        presentation = ppt.Presentations.Open(input_path, WithWindow=False)
        presentation.SaveAs(output_path, FileFormat=32)  # 32 = ppSaveAsPDF
    finally:
        if presentation:
            presentation.Close()
        if ppt:
            ppt.Quit()


def convert_file(input_path: Path, output_dir: Path) -> Tuple[bool, str]:
    """
    转换单个文件为 PDF。

    Returns:
        (成功标志, 消息)
    """
    if not input_path.is_file():
        return False, f"文件不存在: {input_path}"

    ext = input_path.suffix.lower()
    if ext not in ALL_EXTENSIONS:
        return False, f"不支持的格式: {ext}"

    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{input_path.stem}.pdf"

    # 转为绝对路径（COM 要求）
    abs_input = str(input_path.resolve())
    abs_output = str(output_path.resolve())

    try:
        if ext in WORD_EXTENSIONS:
            _retry_on_com_error(word_to_pdf, abs_input, abs_output)
        elif ext in PPT_EXTENSIONS:
            _retry_on_com_error(ppt_to_pdf, abs_input, abs_output)

        return True, str(output_path)
    except Exception as e:
        return False, f"转换失败: {e}"


def collect_files(paths: List[str], recursive: bool = False) -> List[Path]:
    """从输入路径列表中收集所有待转换文件。"""
    files = []
    for p in paths:
        path = Path(p)
        if path.is_file():
            if path.suffix.lower() in ALL_EXTENSIONS:
                files.append(path)
            else:
                print(f"  跳过 (不支持): {path.name}")
        elif path.is_dir():
            pattern = "**/*" if recursive else "*"
            for ext in ALL_EXTENSIONS:
                files.extend(path.glob(f"{pattern}{ext}"))
        else:
            print(f"  路径不存在: {path}")
    return sorted(set(files))


def main():
    # 默认路径
    script_dir = Path(__file__).resolve().parent.parent
    default_input = script_dir / "02_source_documents"
    default_output = script_dir / "03_converted_pdf"

    parser = argparse.ArgumentParser(
        description="将 Word/PPT 文件转换为 PDF (通过 COM 自动化)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=f"""
默认行为:
  输入目录: {default_input}
  输出目录: {default_output}

示例:
  python convert_to_pdf.py                          # 使用默认目录
  python convert_to_pdf.py report.docx
  python convert_to_pdf.py slides.pptx --output ./pdfs
  python convert_to_pdf.py ./docs_folder --recursive
        """,
    )
    parser.add_argument(
        "paths",
        nargs="*",
        help=f"待转换的文件或目录路径 (默认: {default_input})",
    )
    parser.add_argument(
        "--output", "-o",
        type=str,
        default=None,
        help=f"输出目录 (默认: {default_output})",
    )
    parser.add_argument(
        "--recursive", "-r",
        action="store_true",
        help="递归搜索目录中的文件",
    )

    args = parser.parse_args()

    # 未指定路径时使用默认目录
    if not args.paths:
        if not default_input.is_dir():
            print(f"默认输入目录不存在: {default_input}")
            print("请创建目录并放入 Word/PPT 文件，或手动指定路径")
            sys.exit(1)
        args.paths = [str(default_input)]
        args.recursive = True  # 默认模式下递归搜索

    # 未指定输出目录时使用默认输出
    if args.output is None:
        if not args.paths or args.paths == [str(default_input)]:
            args.output = str(default_output)

    # 收集文件
    files = collect_files(args.paths, args.recursive)
    if not files:
        print("未找到可转换的文件")
        print(f"支持的格式: {', '.join(sorted(ALL_EXTENSIONS))}")
        sys.exit(1)

    print(f"找到 {len(files)} 个待转换文件")
    print(f"支持的格式: {', '.join(sorted(ALL_EXTENSIONS))}")
    print("-" * 60)

    # 逐个转换
    success_count = 0
    fail_count = 0
    total_start = time.time()

    for i, file_path in enumerate(files, 1):
        output_dir = Path(args.output) if args.output else file_path.parent
        print(f"[{i}/{len(files)}] {file_path.name} ... ", end="", flush=True)

        start = time.time()
        ok, msg = convert_file(file_path, output_dir)
        elapsed = time.time() - start

        if ok:
            success_count += 1
            print(f"完成 ({elapsed:.1f}s) -> {Path(msg).name}")
        else:
            fail_count += 1
            print(f"失败 ({elapsed:.1f}s) | {msg}")

    # 汇总
    total_elapsed = time.time() - total_start
    print("-" * 60)
    print(f"完成: {success_count} 成功, {fail_count} 失败, 总耗时 {total_elapsed:.1f}s")


if __name__ == "__main__":
    main()
