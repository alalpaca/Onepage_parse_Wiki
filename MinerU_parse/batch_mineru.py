# batch_mineru.py
# -*- coding: utf-8 -*-
"""
批量 MinerU 文档解析 - 直接调用 MinerU CLI 入口，绕过 raganything 封装层。

功能：
- 批量处理：支持文件夹递归扫描，自动过滤支持的文件类型
- 并行处理：多进程并行解析（基于 ProcessPoolExecutor，每个子进程独立 GPU 负载）
- 进度可视化：tqdm 进度条
- 超时控制：单文件超时自动跳过
- 错误处理：完善的异常捕获与汇总
- 结果持久化：处理结果保存为 JSON
- 断点续跑：跳过已成功解析的文件

使用方式：
  1. 命令行:  python batch_mineru.py -i <输入路径> -o <输出目录> [选项]
  2. 脚本配置: 直接修改底部 DEFAULT_CONFIG 区域，然后 python batch_mineru.py
  3. 双击 batch_mineru.bat(需根据MinerU配置路径对应修改)
"""

import sys
import os
import json
import time
import logging
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from concurrent.futures import ProcessPoolExecutor, as_completed
from dataclasses import dataclass, field, asdict

# ============================================================================
# 默认配置区（命令行不传参数时使用这些默认值）
# ============================================================================

DEFAULT_CONFIG = {
    "input_path": r"D:\FelixWang_work\raganything-main\03_to_parse_file",
    "output_dir": r"D:\FelixWang_work\raganything-main\00_dscm_knowledge",
    "backend": "vlm-transformers",
    "source": "local",
    "lang": "ch",
    "device": "cuda",
    "max_workers": 1,           # 并行进程数（GPU 显存有限时建议 1）
    "timeout": 3600,             # 单文件超时秒数, for the most file 1800s is enough
    "recursive": True,          # 是否递归扫描子目录
    "resume": True,             # 是否断点续跑（跳过已完成的文件）
}

# ============================================================================
# 支持的文件格式
# ============================================================================

SUPPORTED_EXTENSIONS = {
    ".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif",
    ".gif", ".webp", ".svg",
    ".doc", ".docx", ".ppt", ".pptx", ".xls", ".xlsx",
}

# ============================================================================
# 日志配置
# ============================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("batch_mineru")


# ============================================================================
# 数据类：处理结果
# ============================================================================

@dataclass
class FileResult:
    file_path: str
    status: str             # "success" | "failed" | "timeout" | "skipped"
    time_sec: float = 0.0
    error: str = ""


@dataclass
class BatchResult:
    total_files: int = 0
    successful: List[str] = field(default_factory=list)
    failed: List[str] = field(default_factory=list)
    skipped: List[str] = field(default_factory=list)
    errors: Dict[str, str] = field(default_factory=dict)
    total_time_sec: float = 0.0
    details: List[dict] = field(default_factory=list)

    @property
    def success_rate(self) -> float:
        processed = self.total_files - len(self.skipped)
        if processed == 0:
            return 0.0
        return (len(self.successful) / processed) * 100

    def summary(self) -> str:
        lines = [
            "",
            "=" * 60,
            "批量解析完成",
            "=" * 60,
            f"  总文件数:     {self.total_files}",
            f"  成功:         {len(self.successful)}",
            f"  失败:         {len(self.failed)}",
            f"  跳过(已完成): {len(self.skipped)}",
            f"  成功率:       {self.success_rate:.1f}%",
            f"  总耗时:       {self.total_time_sec:.1f}s ({self.total_time_sec/60:.1f}min)",
            "=" * 60,
        ]
        if self.failed:
            lines.append("  失败文件:")
            for f in self.failed:
                err = self.errors.get(f, "unknown")
                lines.append(f"    - {Path(f).name}: {err[:80]}")
        return "\n".join(lines)

    def save(self, path: str | Path):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8") as f:
            json.dump(asdict(self), f, ensure_ascii=False, indent=2)
        logger.info(f"结果已保存: {path}")

    @classmethod
    def load(cls, path: str | Path) -> "BatchResult":
        path = Path(path)
        if not path.is_file():
            return cls()
        with path.open("r", encoding="utf-8") as f:
            data = json.load(f)
        result = cls()
        result.total_files = data.get("total_files", 0)
        result.successful = data.get("successful", [])
        result.failed = data.get("failed", [])
        result.skipped = data.get("skipped", [])
        result.errors = data.get("errors", {})
        result.total_time_sec = data.get("total_time_sec", 0.0)
        result.details = data.get("details", [])
        return result


# ============================================================================
# 核心：单文件解析（在子进程中运行）
# ============================================================================

def parse_single_file(
    file_path: str,
    output_dir: str,
    backend: str,
    source: str,
    lang: str,
    device: str,
) -> FileResult:
    """
    解析单个文件。在子进程中运行，直接调用 MinerU CLI 入口。

    Returns:
        FileResult 数据对象
    """
    start = time.time()
    file_path_obj = Path(file_path)

    try:
        # 每个文件的输出放在 output_dir/<stem>/ 下
        file_output = Path(output_dir) / file_path_obj.stem
        file_output.mkdir(parents=True, exist_ok=True)

        # 构造 sys.argv 模拟 CLI 调用
        sys.argv = [
            "mineru",
            "-p", str(file_path_obj),
            "-o", str(file_output),
            "-b", backend,
            "--source", source,
            "-l", lang,
            "-d", device,
        ]

        # 直接调用 MinerU CLI 入口
        from mineru.cli.client import main as mineru_main
        mineru_main()

        elapsed = time.time() - start
        return FileResult(
            file_path=file_path,
            status="success",
            time_sec=elapsed,
        )

    except SystemExit as e:
        # MinerU CLI 可能调用 sys.exit(0) 表示正常结束
        elapsed = time.time() - start
        if e.code == 0 or e.code is None:
            return FileResult(
                file_path=file_path,
                status="success",
                time_sec=elapsed,
            )
        return FileResult(
            file_path=file_path,
            status="failed",
            time_sec=elapsed,
            error=f"MinerU exit code: {e.code}",
        )

    except Exception as e:
        elapsed = time.time() - start
        return FileResult(
            file_path=file_path,
            status="failed",
            time_sec=elapsed,
            error=str(e),
        )


# ============================================================================
# 文件扫描与过滤
# ============================================================================

def scan_files(input_path: str, recursive: bool = True) -> List[str]:
    """
    扫描输入路径，返回所有支持的文件列表。

    Args:
        input_path: 文件或目录路径
        recursive: 是否递归子目录

    Returns:
        排序后的文件路径列表
    """
    path = Path(input_path)
    files = []

    if path.is_file():
        if path.suffix.lower() in SUPPORTED_EXTENSIONS:
            files.append(str(path))
        else:
            logger.warning(f"不支持的文件类型: {path.suffix} ({path.name})")
    elif path.is_dir():
        pattern_iter = path.rglob("*") if recursive else path.glob("*")
        for f in pattern_iter:
            if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS:
                files.append(str(f))
    else:
        logger.error(f"路径不存在: {path}")

    files.sort()
    return files


def get_completed_files(output_dir: str, result_path: str) -> set:
    """
    获取已成功完成的文件集合（用于断点续跑）。

    策略：读取上次的 batch_result.json 中的 successful 列表。
    """
    result = BatchResult.load(result_path)
    return set(result.successful)


# ============================================================================
# 批量处理主逻辑
# ============================================================================

def run_batch(
    input_path: str,
    output_dir: str,
    backend: str = "vlm-transformers",
    source: str = "local",
    lang: str = "ch",
    device: str = "cuda",
    max_workers: int = 1,
    timeout: int = 600,
    recursive: bool = True,
    resume: bool = True,
) -> BatchResult:
    """
    批量解析文档主函数。

    Args:
        input_path: 输入文件或目录
        output_dir: 输出目录
        backend: MinerU 解析后端
        source: 模型来源
        lang: 文档语言
        device: 推理设备
        max_workers: 并行进程数
        timeout: 单文件超时秒数
        recursive: 是否递归扫描
        resume: 是否断点续跑

    Returns:
        BatchResult 汇总结果
    """
    # 准备输出目录
    Path(output_dir).mkdir(parents=True, exist_ok=True)
    result_path = str(Path(output_dir) / "batch_result.json")

    # 扫描文件
    all_files = scan_files(input_path, recursive)
    if not all_files:
        logger.warning("未找到任何支持的文件")
        return BatchResult()

    logger.info(f"扫描到 {len(all_files)} 个文件")

    # 断点续跑：过滤已完成文件
    skipped_files = []
    pending_files = all_files

    if resume:
        completed = get_completed_files(output_dir, result_path)
        if completed:
            pending_files = [f for f in all_files if f not in completed]
            skipped_files = [f for f in all_files if f in completed]
            logger.info(f"断点续跑: 跳过 {len(skipped_files)} 个已完成文件，"
                       f"剩余 {len(pending_files)} 个待处理")

    if not pending_files:
        logger.info("所有文件已处理完毕，无需重复执行")
        result = BatchResult(
            total_files=len(all_files),
            skipped=skipped_files,
            successful=skipped_files,
        )
        return result

    # 导入 tqdm（可选依赖）
    try:
        from tqdm import tqdm
        has_tqdm = True
    except ImportError:
        has_tqdm = False
        logger.info("未安装 tqdm，将使用简单日志输出进度")

    # 开始批量处理
    batch_start = time.time()
    batch_result = BatchResult(total_files=len(all_files), skipped=skipped_files)

    if has_tqdm:
        pbar = tqdm(total=len(pending_files), desc="MinerU 解析", unit="file")
    else:
        pbar = None

    # 并行处理
    if max_workers <= 1:
        # 串行模式（GPU 显存有限时推荐）
        for i, file_path in enumerate(pending_files):
            logger.info(f"[{i+1}/{len(pending_files)}] 处理: {Path(file_path).name}")

            # 使用简单的超时机制（通过子进程）
            result = _run_with_timeout(
                file_path, output_dir, backend, source, lang, device, timeout
            )

            _record_result(batch_result, result)
            if pbar:
                pbar.update(1)
                pbar.set_postfix(ok=len(batch_result.successful), fail=len(batch_result.failed))
            else:
                status_icon = "OK" if result.status == "success" else "FAIL"
                logger.info(f"  [{status_icon}] {result.time_sec:.1f}s - {Path(file_path).name}")
    else:
        # 并行模式
        with ProcessPoolExecutor(max_workers=max_workers) as executor:
            future_map = {
                executor.submit(
                    parse_single_file,
                    file_path, output_dir, backend, source, lang, device
                ): file_path
                for file_path in pending_files
            }

            for future in as_completed(future_map):
                file_path = future_map[future]
                try:
                    result = future.result(timeout=timeout)
                except TimeoutError:
                    result = FileResult(
                        file_path=file_path,
                        status="timeout",
                        error=f"超时 ({timeout}s)",
                    )
                except Exception as e:
                    result = FileResult(
                        file_path=file_path,
                        status="failed",
                        error=str(e),
                    )

                _record_result(batch_result, result)
                if pbar:
                    pbar.update(1)
                    pbar.set_postfix(ok=len(batch_result.successful), fail=len(batch_result.failed))

    if pbar:
        pbar.close()

    batch_result.total_time_sec = time.time() - batch_start

    # 合并断点续跑的 successful 列表（包含本次 + 之前跳过的）
    batch_result.successful = list(set(batch_result.successful) | set(skipped_files))

    # 保存结果
    batch_result.save(result_path)
    print(batch_result.summary())

    return batch_result


def _run_with_timeout(
    file_path: str,
    output_dir: str,
    backend: str,
    source: str,
    lang: str,
    device: str,
    timeout: int,
) -> FileResult:
    """
    串行模式下，用单独的进程 + 超时来执行单个文件解析。
    这样即使 MinerU 卡死，也能超时跳过。
    """
    from concurrent.futures import ProcessPoolExecutor, TimeoutError as FuturesTimeout

    with ProcessPoolExecutor(max_workers=1) as executor:
        future = executor.submit(
            parse_single_file,
            file_path, output_dir, backend, source, lang, device,
        )
        try:
            return future.result(timeout=timeout)
        except FuturesTimeout:
            logger.warning(f"超时跳过 ({timeout}s): {Path(file_path).name}")
            return FileResult(
                file_path=file_path,
                status="timeout",
                error=f"超时 ({timeout}s)",
            )
        except Exception as e:
            return FileResult(
                file_path=file_path,
                status="failed",
                error=str(e),
            )


def _record_result(batch_result: BatchResult, file_result: FileResult):
    """将单文件结果记录到批量结果中"""
    batch_result.details.append(asdict(file_result))

    if file_result.status == "success":
        batch_result.successful.append(file_result.file_path)
    elif file_result.status == "timeout":
        batch_result.failed.append(file_result.file_path)
        batch_result.errors[file_result.file_path] = file_result.error
    else:
        batch_result.failed.append(file_result.file_path)
        batch_result.errors[file_result.file_path] = file_result.error


# ============================================================================
# 命令行入口
# ============================================================================

def parse_args():
    """解析命令行参数，未传参时使用 DEFAULT_CONFIG"""
    import argparse

    parser = argparse.ArgumentParser(
        description="批量 MinerU 文档解析（直接调用 CLI，绕过 raganything 封装）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  # 解析单个文件
  python batch_mineru.py -i document.pdf -o ./output

  # 解析整个目录（递归）
  python batch_mineru.py -i ./pdf_folder -o ./output --recursive

  # 多进程并行（需要足够 GPU 显存）
  python batch_mineru.py -i ./pdf_folder -o ./output --workers 2

  # 不传参数，使用脚本顶部的 DEFAULT_CONFIG
  python batch_mineru.py
        """,
    )

    parser.add_argument("-i", "--input", default=None,
                        help="输入文件或目录路径")
    parser.add_argument("-o", "--output", default=None,
                        help="输出目录")
    parser.add_argument("-b", "--backend", default=None,
                        choices=["pipeline", "vlm-transformers", "vlm-http-client",
                                 "vlm-auto-engine", "hybrid-http-client", "hybrid-auto-engine"],
                        help="MinerU 解析后端")
    parser.add_argument("--source", default=None,
                        choices=["huggingface", "modelscope", "local"],
                        help="模型来源")
    parser.add_argument("-l", "--lang", default=None,
                        help="文档语言 (ch/en/ja 等)")
    parser.add_argument("-d", "--device", default=None,
                        help="推理设备 (cuda/cpu/cuda:0/mps)")
    parser.add_argument("--workers", type=int, default=None,
                        help="并行进程数 (GPU 显存有限时建议 1)")
    parser.add_argument("--timeout", type=int, default=None,
                        help="单文件超时秒数")
    parser.add_argument("--recursive", action="store_true", default=None,
                        help="递归扫描子目录")
    parser.add_argument("--no-recursive", action="store_true",
                        help="不递归扫描子目录")
    parser.add_argument("--no-resume", action="store_true",
                        help="禁用断点续跑，重新处理所有文件")

    args = parser.parse_args()

    # 合并：命令行参数 > DEFAULT_CONFIG
    config = dict(DEFAULT_CONFIG)

    if args.input is not None:
        config["input_path"] = args.input
    if args.output is not None:
        config["output_dir"] = args.output
    if args.backend is not None:
        config["backend"] = args.backend
    if args.source is not None:
        config["source"] = args.source
    if args.lang is not None:
        config["lang"] = args.lang
    if args.device is not None:
        config["device"] = args.device
    if args.workers is not None:
        config["max_workers"] = args.workers
    if args.timeout is not None:
        config["timeout"] = args.timeout
    if args.recursive is not None:
        config["recursive"] = True
    if args.no_recursive:
        config["recursive"] = False
    if args.no_resume:
        config["resume"] = False

    return config


def main():
    config = parse_args()

    # 验证输入路径
    input_path = config["input_path"]
    if not Path(input_path).exists():
        logger.error(f"输入路径不存在: {input_path}")
        sys.exit(1)

    logger.info("=" * 60)
    logger.info("MinerU 批量解析")
    logger.info("=" * 60)
    logger.info(f"  输入:     {input_path}")
    logger.info(f"  输出:     {config['output_dir']}")
    logger.info(f"  后端:     {config['backend']}")
    logger.info(f"  模型来源: {config['source']}")
    logger.info(f"  语言:     {config['lang']}")
    logger.info(f"  设备:     {config['device']}")
    logger.info(f"  并行数:   {config['max_workers']}")
    logger.info(f"  超时:     {config['timeout']}s")
    logger.info(f"  递归:     {config['recursive']}")
    logger.info(f"  断点续跑: {config['resume']}")
    logger.info("=" * 60)

    result = run_batch(
        input_path=config["input_path"],
        output_dir=config["output_dir"],
        backend=config["backend"],
        source=config["source"],
        lang=config["lang"],
        device=config["device"],
        max_workers=config["max_workers"],
        timeout=config["timeout"],
        recursive=config["recursive"],
        resume=config["resume"],
    )

    # 退出码：有失败则返回 1
    sys.exit(1 if result.failed else 0)


if __name__ == "__main__":
    main()
