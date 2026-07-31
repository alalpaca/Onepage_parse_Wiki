"""
One Page Issue Report 提取器

从固定格式的 PPTX 文件中提取结构化内容，输出 JSON。
基于 python-pptx 直接读取 PPT shape 结构，不依赖 PDF 转换或 MinerU。

使用方式:
    python onepage_extractor.py 02_source_documents/
    python onepage_extractor.py some_file.pptx
    python onepage_extractor.py 02_source_documents/ --output 04_extracted
"""

import io
import json
import re
import sys
from pathlib import Path
from typing import Dict, List, Optional, Any

from pptx import Presentation
from pptx.util import Emu

# 强制 UTF-8 输出
if sys.stdout.encoding != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")


# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

# 主内容页的 layout 名称
MAIN_CONTENT_LAYOUT = "Blue Four Content"

# 5 大块的关键词前缀（用于文本匹配）
# key 必须与 extract_sections() 中 sections 字典的 key 一致
SECTION_PREFIXES = {
    "situation_description": "Situation Description",
    "actions": "Actions",
    "root_cause": "Hypothesis",  # "Hypothesis /Root cause analysis:"
    "follow_up": "Follow up",
}

# Summary Table 的 shape 名称
SUMMARY_TABLE_NAME = "Group 17"

# 状态解析：从 checkbox 文本中提取选中项（■ = checked）
STATUS_PATTERN = re.compile(r"■\s*(.+?)(?:\n|$)")


# ---------------------------------------------------------------------------
# 核心提取逻辑
# ---------------------------------------------------------------------------

def find_main_slide(prs: Presentation):
    """找到主内容页（layout 为 Blue Four Content 的 slide）。"""
    for slide in prs.slides:
        if slide.slide_layout.name == MAIN_CONTENT_LAYOUT:
            return slide
    # Fallback: 如果没有匹配 layout，尝试找包含 summary table 的 slide
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.name == SUMMARY_TABLE_NAME:
                return slide
    return None


def extract_title_info(prs: Presentation) -> Dict[str, str]:
    """从标题页提取报告名称、作者、日期。"""
    info = {"title": "", "author": "", "date": ""}

    # 标题页通常是第一张 slide
    if len(prs.slides) == 0:
        return info

    slide = prs.slides[0]
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text.strip()
        if not text:
            continue

        # 标题通常在名为 "Title *" 的 shape 中
        if "Title" in shape.name or "title" in shape.name:
            # 拆分标题和作者/日期
            lines = [l.strip() for l in text.split("\n") if l.strip()]
            if lines:
                info["title"] = lines[0]
            # 后续行可能包含作者和日期
            for line in lines[1:]:
                # 尝试匹配日期格式
                date_match = re.search(r"(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})", line)
                if date_match:
                    info["date"] = date_match.group(1)
                    # 日期同行的其他文本可能是作者
                    author = line.replace(date_match.group(0), "").strip()
                    if author:
                        info["author"] = author
                elif not info["author"] and line:
                    info["author"] = line

    return info


def extract_summary_table(slide) -> Dict[str, str]:
    """从主内容页提取 Summary Table（2x6 表格）。"""
    result = {
        "line": "",
        "area": "",
        "problem_summary": "",
        "status": "",
        "category": "",
        "direction": "",
    }

    for shape in slide.shapes:
        if not shape.has_table:
            continue

        # 找到 summary table（通常名为 Group 17，或者是 slide 上唯一的 table）
        table = shape.table
        if len(table.rows) < 2 or len(table.columns) < 6:
            continue

        # 第二行是数据行
        data_row = table.rows[1]
        cells = [cell.text.strip() for cell in data_row.cells]

        result["line"] = cells[0] if len(cells) > 0 else ""
        result["area"] = cells[1] if len(cells) > 1 else ""
        result["problem_summary"] = cells[2] if len(cells) > 2 else ""

        # 解析 Status（■ 标记的选项）
        if len(cells) > 3:
            status_matches = STATUS_PATTERN.findall(cells[3])
            result["status"] = status_matches[0].strip() if status_matches else cells[3]

        # 解析 Category
        if len(cells) > 4:
            cat_matches = STATUS_PATTERN.findall(cells[4])
            result["category"] = cat_matches[0].strip() if cat_matches else cells[4]

        # 解析 Direction
        if len(cells) > 5:
            dir_matches = STATUS_PATTERN.findall(cells[5])
            result["direction"] = dir_matches[0].strip() if dir_matches else cells[5]

        break  # 只取第一个匹配的表格

    return result


def get_all_text_shapes(slide) -> List[Dict[str, Any]]:
    """
    获取 slide 上所有含文本的 shape（包括 group 内部的子 shape）。
    返回 [{text, top, left, name}, ...]
    """
    text_shapes = []

    for shape in slide.shapes:
        # 跳过表格
        if shape.has_table:
            continue

        # Group shape: 提取内部子 shape 的文本
        if shape.shape_type == 6:  # GROUP
            try:
                for child in shape.shapes:
                    if child.has_text_frame and child.text_frame.text.strip():
                        text_shapes.append({
                            "text": child.text_frame.text.strip(),
                            "top": shape.top,  # 用 group 的位置
                            "left": shape.left,
                            "name": f"{shape.name}/{child.name}",
                        })
            except Exception:
                pass
        # 普通 text shape
        elif shape.has_text_frame and shape.text_frame.text.strip():
            text_shapes.append({
                "text": shape.text_frame.text.strip(),
                "top": shape.top,
                "left": shape.left,
                "name": shape.name,
            })

    return text_shapes


def extract_sections(slide) -> Dict[str, str]:
    """
    从主内容页提取 4 个文本块的内容。

    策略：
    1. 收集所有文本 shape
    2. 用关键词前缀匹配各 section 的 header
    3. 同一 section 的正文 = header 后面的文本（同区域内的其他 text shape 也归入）
    """
    sections = {
        "situation_description": "",
        "actions": "",
        "root_cause": "",
        "follow_up": "",
    }

    text_shapes = get_all_text_shapes(slide)

    # 对于每个 section，找到包含对应关键词前缀的 text shape
    for section_key, prefix in SECTION_PREFIXES.items():
        matched_texts = []

        for ts in text_shapes:
            if ts["text"].startswith(prefix) or prefix.lower() in ts["text"][:50].lower():
                # 找到了 section header，提取正文（去掉 header 行）
                full_text = ts["text"]
                # 去掉第一行（header 行）
                lines = full_text.split("\n")
                # header 通常是第一行
                body_lines = []
                header_found = False
                for line in lines:
                    if not header_found and (prefix in line or prefix.lower() in line.lower()):
                        header_found = True
                        # header 行可能包含日期/人名等元信息，保留冒号后的部分
                        after_colon = line.split(":", 1)[-1].strip() if ":" in line else ""
                        if after_colon:
                            matched_texts.append(after_colon)
                    else:
                        if line.strip():
                            body_lines.append(line.strip())

                if body_lines:
                    matched_texts.append("\n".join(body_lines))

        # 同一区域可能有多个 text shape 属于同一 section
        # （第二个文件中 Actions 的正文在独立 Rectangle 中）
        if not matched_texts:
            # Fallback: 根据位置匹配（左半/右半 + 上半/下半）
            pass

        sections[section_key] = "\n".join(matched_texts).strip()

    # 特殊处理：第二个文件的 Actions 正文散落在独立 shape 中
    # 如果 actions 为空或很短，尝试找同区域（右上）的其他文本块
    if len(sections["actions"]) < 20:
        # 右上区域的文本 shape（left > 4500000, top < 4400000）
        right_upper_texts = []
        for ts in text_shapes:
            if (ts["left"] > 4000000 and ts["top"] < 4400000
                    and not any(p in ts["text"][:30] for p in SECTION_PREFIXES.values())
                    and ts["text"] not in sections["actions"]):
                right_upper_texts.append(ts["text"])
        if right_upper_texts:
            existing = sections["actions"]
            extra = "\n".join(right_upper_texts)
            sections["actions"] = f"{existing}\n{extra}".strip() if existing else extra

    # 同理处理 situation_description 如果内容很短
    if len(sections["situation_description"]) < 20:
        left_upper_texts = []
        for ts in text_shapes:
            if (ts["left"] < 4500000 and ts["top"] > 1100000 and ts["top"] < 4400000
                    and not any(p in ts["text"][:30] for p in SECTION_PREFIXES.values())
                    and ts["text"] not in sections["situation_description"]):
                left_upper_texts.append(ts["text"])
        if left_upper_texts:
            existing = sections["situation_description"]
            extra = "\n".join(left_upper_texts)
            sections["situation_description"] = f"{existing}\n{extra}".strip() if existing else extra

    # 处理 root_cause 和 follow_up 的独立文本框补充
    if len(sections["root_cause"]) < 10:
        left_lower_texts = []
        for ts in text_shapes:
            if (ts["left"] < 4500000 and ts["top"] > 4400000
                    and not any(p in ts["text"][:30] for p in SECTION_PREFIXES.values())
                    and ts["text"] not in sections["root_cause"]):
                left_lower_texts.append(ts["text"])
        if left_lower_texts:
            existing = sections["root_cause"]
            extra = "\n".join(left_lower_texts)
            sections["root_cause"] = f"{existing}\n{extra}".strip() if existing else extra

    if len(sections["follow_up"]) < 10:
        right_lower_texts = []
        for ts in text_shapes:
            if (ts["left"] > 4000000 and ts["top"] > 4400000
                    and not any(p in ts["text"][:30] for p in SECTION_PREFIXES.values())
                    and ts["text"] not in sections["follow_up"]):
                right_lower_texts.append(ts["text"])
        if right_lower_texts:
            existing = sections["follow_up"]
            extra = "\n".join(right_lower_texts)
            sections["follow_up"] = f"{existing}\n{extra}".strip() if existing else extra

    return sections


def extract_images(slide, pptx_path: Path, output_dir: Path) -> List[Dict[str, str]]:
    """提取主内容页上的图片，保存到 output_dir/images/ 并返回路径列表。"""
    images = []
    img_dir = output_dir / "images"
    img_dir.mkdir(parents=True, exist_ok=True)

    img_idx = 0
    for shape in slide.shapes:
        if shape.shape_type == 13:  # PICTURE
            try:
                image = shape.image
                ext = image.content_type.split("/")[-1]  # jpeg, png
                if ext == "jpeg":
                    ext = "jpg"
                filename = f"{pptx_path.stem}_img_{img_idx:02d}.{ext}"
                img_path = img_dir / filename
                with open(img_path, "wb") as f:
                    f.write(image.blob)
                images.append({
                    "filename": filename,
                    "path": str(img_path.relative_to(output_dir)),
                    "content_type": image.content_type,
                })
                img_idx += 1
            except Exception as e:
                images.append({"filename": f"error_{img_idx}", "error": str(e)})
                img_idx += 1

    return images


def extract_annotated_region(
    pptx_path: Path,
    slide,
    prs,
    output_dir: Path,
    pdf_dir: Path = None,
) -> Optional[Dict[str, str]]:
    """
    从对应的 PDF 中截取 Situation Description 区域的图片部分（含红圈/标注）。

    原理：PPT 中的标注（圆形/箭头等 shape）覆盖在图片上方，python-pptx 提取的是
    无标注的原图。而 PDF 转换时已将所有 shape 渲染为一体，因此从 PDF 截取对应区域
    即可保留所有标注。

    Args:
        pptx_path: PPTX 文件路径（用于定位同名 PDF）
        slide: 主内容 slide 对象
        prs: Presentation 对象（获取 slide 尺寸）
        output_dir: 输出目录
        pdf_dir: PDF 所在目录（默认 03_converted_pdf/）

    Returns:
        截取结果 dict，包含 filename 和 path；如果无法截取返回 None
    """
    try:
        import pymupdf
    except ImportError:
        return None

    # 定位对应的 PDF 文件
    if pdf_dir is None:
        pdf_dir = pptx_path.parent.parent / "03_converted_pdf"

    pdf_path = pdf_dir / f"{pptx_path.stem}.pdf"
    if not pdf_path.exists():
        return None

    # 找到 Situation Description group 中的图片区域
    # 策略：找到所有 PICTURE shape 位于左半页（left < slide_width/2）的区域，
    #       取这些图片的外接矩形作为截取范围
    slide_width = prs.slide_width
    slide_height = prs.slide_height

    pic_shapes = []
    annotation_shapes = []

    for shape in slide.shapes:
        # 图片在左半区域
        if shape.shape_type == 13 and shape.left < slide_width / 2:
            pic_shapes.append(shape)
        # 标注形状（Oval, Arrow 等，位于左半区域的图片附近）
        if (shape.shape_type == 1  # AUTO_SHAPE
                and shape.left < slide_width / 2
                and shape.top > slide_height * 0.3
                and (shape.width < slide_width * 0.15)):  # 标注通常较小
            annotation_shapes.append(shape)

    if not pic_shapes:
        return None

    # 计算所有图片 + 标注的外接矩形（EMU 坐标）
    all_shapes = pic_shapes + annotation_shapes
    left = min(s.left for s in all_shapes)
    top = min(s.top for s in all_shapes)
    right = max(s.left + s.width for s in all_shapes)
    bottom = max(s.top + s.height for s in all_shapes)

    # 稍微扩大一点边距（5% padding）
    pad_x = int((right - left) * 0.03)
    pad_y = int((bottom - top) * 0.03)
    left = max(0, left - pad_x)
    top = max(0, top - pad_y)
    right = min(slide_width, right + pad_x)
    bottom = min(slide_height, bottom + pad_y)

    # 转换为 PDF 页面上的相对坐标 (0-1 范围)
    x0 = left / slide_width
    y0 = top / slide_height
    x1 = right / slide_width
    y1 = bottom / slide_height

    # 从 PDF 中截取
    doc = pymupdf.open(str(pdf_path))

    # 找到主内容页（通常是第 3 页，index=2；3 页版本是 index=1）
    # 用 slide layout 判断：Blue Four Content 页在 PDF 中的位置
    main_page_idx = None
    for slide_idx, s in enumerate(prs.slides):
        if s == slide:
            main_page_idx = slide_idx
            break

    if main_page_idx is None or main_page_idx >= len(doc):
        doc.close()
        return None

    page = doc[main_page_idx]
    page_rect = page.rect  # PDF 页面实际尺寸 (points)

    # 将相对坐标转为 PDF points
    clip_rect = pymupdf.Rect(
        page_rect.x0 + x0 * page_rect.width,
        page_rect.y0 + y0 * page_rect.height,
        page_rect.x0 + x1 * page_rect.width,
        page_rect.y0 + y1 * page_rect.height,
    )

    # 高分辨率截取
    mat = pymupdf.Matrix(3.0, 3.0)  # 3x 缩放 ≈ 216 DPI
    pix = page.get_pixmap(matrix=mat, clip=clip_rect)

    # 保存
    img_dir = output_dir / "images"
    img_dir.mkdir(parents=True, exist_ok=True)
    filename = f"{pptx_path.stem}_annotated.png"
    img_path = img_dir / filename
    pix.save(str(img_path))

    doc.close()

    return {
        "filename": filename,
        "path": str(img_path.relative_to(output_dir)),
        "description": "Situation Description 区域截图（含标注）",
    }


# ---------------------------------------------------------------------------
# 主提取函数
# ---------------------------------------------------------------------------

def extract_one_page(pptx_path: str | Path, output_dir: str | Path = None) -> Dict[str, Any]:
    """
    从一个 One Page PPTX 文件提取所有结构化内容。

    Args:
        pptx_path: PPTX 文件路径
        output_dir: 图片输出目录（默认为 pptx 同级目录下的 extracted/）

    Returns:
        结构化 JSON 字典
    """
    pptx_path = Path(pptx_path)
    if output_dir is None:
        output_dir = pptx_path.parent / "extracted" / pptx_path.stem
    else:
        output_dir = Path(output_dir) / pptx_path.stem
    output_dir.mkdir(parents=True, exist_ok=True)

    prs = Presentation(str(pptx_path))

    # 1. 提取标题页信息
    title_info = extract_title_info(prs)

    # 2. 找到主内容页
    main_slide = find_main_slide(prs)
    if main_slide is None:
        return {
            "error": f"未找到主内容页 (layout={MAIN_CONTENT_LAYOUT})",
            "source_file": pptx_path.name,
            **title_info,
        }

    # 3. 提取 Summary Table
    summary = extract_summary_table(main_slide)

    # 4. 提取 4 个文本块
    sections = extract_sections(main_slide)

    # 5. 提取图片（原图，无标注）
    images = extract_images(main_slide, pptx_path, output_dir)

    # 6. 从 PDF 截取带标注的区域图片
    annotated = extract_annotated_region(pptx_path, main_slide, prs, output_dir)
    if annotated:
        images.append(annotated)

    # 7. 组装输出
    result = {
        "source_file": pptx_path.name,
        "title": title_info["title"],
        "author": title_info["author"],
        "date": title_info["date"],
        "metadata": {
            "line": summary["line"],
            "area": summary["area"],
            "problem_summary": summary["problem_summary"],
            "status": summary["status"],
            "category": summary["category"],
            "direction": summary["direction"],
        },
        "situation_description": sections["situation_description"],
        "actions": sections["actions"],
        "root_cause": sections["root_cause"],
        "follow_up": sections["follow_up"],
        "images": images,
    }

    # 7. 保存 JSON
    json_path = output_dir / f"{pptx_path.stem}.json"
    with json_path.open("w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    return result


# ---------------------------------------------------------------------------
# CLI 入口
# ---------------------------------------------------------------------------

def main():
    import argparse

    parser = argparse.ArgumentParser(description="One Page Issue Report 提取器")
    parser.add_argument("path", help="PPTX 文件或包含 PPTX 的目录")
    parser.add_argument("--output", "-o", default="04_extracted", help="输出目录 (默认: 04_extracted)")
    args = parser.parse_args()

    input_path = Path(args.path)
    output_dir = Path(args.output)

    # 收集 PPTX 文件
    if input_path.is_file():
        files = [input_path]
    elif input_path.is_dir():
        files = sorted(input_path.glob("*.pptx"))
    else:
        print(f"路径不存在: {input_path}")
        sys.exit(1)

    if not files:
        print(f"未找到 PPTX 文件: {input_path}")
        sys.exit(1)

    print(f"找到 {len(files)} 个 PPTX 文件")
    print(f"输出目录: {output_dir}")
    print("-" * 60)

    for i, f in enumerate(files, 1):
        print(f"\n[{i}/{len(files)}] 提取: {f.name}")
        try:
            result = extract_one_page(f, output_dir)
            if "error" in result:
                print(f"  警告: {result['error']}")
            else:
                print(f"  标题: {result['title'][:50]}")
                print(f"  线别: {result['metadata']['line']} | 区域: {result['metadata']['area']}")
                print(f"  状态: {result['metadata']['status']}")
                print(f"  图片: {len(result['images'])} 张")
                print(f"  已保存: {output_dir / f.stem / f'{f.stem}.json'}")
        except Exception as e:
            print(f"  失败: {e}")

    print(f"\n{'='*60}")
    print(f"提取完成 | 共 {len(files)} 个文件")


if __name__ == "__main__":
    main()
