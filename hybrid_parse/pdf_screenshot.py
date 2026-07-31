"""
pdf_screenshot.py - PDF 区域截图工具
=====================================

从 PDF 文件中截取指定区域的高清图片。
支持两种模式:
1. 按 EMU bbox 截取（与 python-pptx 坐标对接）
2. 按相对坐标 (0~1) 截取

依赖: pymupdf (PyMuPDF)
"""

import sys
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple

try:
    import pymupdf
except ImportError:
    print("错误: 需要安装 pymupdf")
    print("运行: pip install pymupdf")
    sys.exit(1)


# ---------------------------------------------------------------------------
# 核心截图函数
# ---------------------------------------------------------------------------

def screenshot_region(
    pdf_path: str | Path,
    page_index: int,
    bbox_relative: Tuple[float, float, float, float],
    output_path: str | Path,
    zoom: float = 3.0,
) -> Dict[str, Any]:
    """
    从 PDF 指定页面截取一个区域。

    Args:
        pdf_path: PDF 文件路径
        page_index: 页面索引 (0-based)
        bbox_relative: 相对坐标 (x0, y0, x1, y1)，范围 0~1
        output_path: 截图保存路径
        zoom: 放大倍数（默认 3x = 216 DPI）

    Returns:
        {
            "success": bool,
            "output_path": str,
            "width": int, "height": int,  # 像素尺寸
            "error": str (如果失败)
        }
    """
    pdf_path = Path(pdf_path)
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        doc = pymupdf.open(str(pdf_path))

        if page_index >= len(doc):
            doc.close()
            return {"success": False, "error": f"页面索引 {page_index} 超出范围 (共 {len(doc)} 页)"}

        page = doc[page_index]
        page_rect = page.rect

        x0, y0, x1, y1 = bbox_relative
        clip_rect = pymupdf.Rect(
            page_rect.x0 + x0 * page_rect.width,
            page_rect.y0 + y0 * page_rect.height,
            page_rect.x0 + x1 * page_rect.width,
            page_rect.y0 + y1 * page_rect.height,
        )

        mat = pymupdf.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat, clip=clip_rect)
        pix.save(str(output_path))

        result = {
            "success": True,
            "output_path": str(output_path),
            "width": pix.width,
            "height": pix.height,
        }

        doc.close()
        return result

    except Exception as e:
        return {"success": False, "error": str(e)}


def screenshot_full_page(
    pdf_path: str | Path,
    page_index: int,
    output_path: str | Path,
    zoom: float = 2.0,
) -> Dict[str, Any]:
    """
    截取 PDF 整页为图片（用于 VLM 输入）。

    Args:
        pdf_path: PDF 文件路径
        page_index: 页面索引 (0-based)
        output_path: 截图保存路径
        zoom: 放大倍数（默认 2x = 144 DPI，VLM 足够）

    Returns:
        {"success": bool, "output_path": str, "width": int, "height": int}
    """
    pdf_path = Path(pdf_path)
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        doc = pymupdf.open(str(pdf_path))

        if page_index >= len(doc):
            doc.close()
            return {"success": False, "error": f"页面索引 {page_index} 超出范围"}

        page = doc[page_index]
        mat = pymupdf.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat)
        pix.save(str(output_path))

        result = {
            "success": True,
            "output_path": str(output_path),
            "width": pix.width,
            "height": pix.height,
        }
        doc.close()
        return result

    except Exception as e:
        return {"success": False, "error": str(e)}


def screenshot_multiple_regions(
    pdf_path: str | Path,
    page_index: int,
    regions: List[Dict[str, Any]],
    output_dir: str | Path,
    file_stem: str,
    zoom: float = 3.0,
) -> List[Dict[str, Any]]:
    """
    批量截取多个区域。

    Args:
        pdf_path: PDF 文件路径
        page_index: 页面索引
        regions: 区域列表，每个包含 "region_name" 和 "bbox_relative"
        output_dir: 输出目录
        file_stem: 文件名前缀
        zoom: 放大倍数

    Returns:
        截图结果列表
    """
    pdf_path = Path(pdf_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    results = []

    try:
        doc = pymupdf.open(str(pdf_path))

        if page_index >= len(doc):
            doc.close()
            return [{"success": False, "error": f"页面索引超出范围"}]

        page = doc[page_index]
        page_rect = page.rect
        mat = pymupdf.Matrix(zoom, zoom)

        for region in regions:
            region_name = region["region_name"]
            x0, y0, x1, y1 = region["bbox_relative"]

            clip_rect = pymupdf.Rect(
                page_rect.x0 + x0 * page_rect.width,
                page_rect.y0 + y0 * page_rect.height,
                page_rect.x0 + x1 * page_rect.width,
                page_rect.y0 + y1 * page_rect.height,
            )

            filename = f"{file_stem}_{region_name}.png"
            output_path = output_dir / filename

            try:
                pix = page.get_pixmap(matrix=mat, clip=clip_rect)
                pix.save(str(output_path))
                results.append({
                    "success": True,
                    "region_name": region_name,
                    "output_path": str(output_path),
                    "filename": filename,
                    "width": pix.width,
                    "height": pix.height,
                    "has_annotations": region.get("has_annotations", False),
                })
            except Exception as e:
                results.append({
                    "success": False,
                    "region_name": region_name,
                    "error": str(e),
                })

        doc.close()

    except Exception as e:
        results.append({"success": False, "error": f"打开 PDF 失败: {e}"})

    return results


# ---------------------------------------------------------------------------
# 超链接提取（从原 hyperlink_extractor.py 整合）
# ---------------------------------------------------------------------------

def extract_hyperlinks(pdf_path: str | Path) -> List[Dict[str, Any]]:
    """
    从 PDF 中提取所有超链接。

    Returns:
        [{"page": int, "text": str, "url": str, "bbox": [x0,y0,x1,y1]}, ...]
    """
    pdf_path = Path(pdf_path)
    links = []

    try:
        doc = pymupdf.open(str(pdf_path))
        for page_idx, page in enumerate(doc):
            for link in page.get_links():
                if link.get("kind") != 2:  # 2 = URI link
                    continue
                uri = link.get("uri", "")
                if not uri:
                    continue

                rect = link.get("from", pymupdf.Rect())
                # 获取锚文本
                text = page.get_text("text", clip=rect).strip()

                links.append({
                    "page": page_idx,
                    "text": text,
                    "url": uri,
                    "bbox": [rect.x0, rect.y0, rect.x1, rect.y1],
                })
        doc.close()
    except Exception as e:
        print(f"提取超链接失败: {e}")

    return links
