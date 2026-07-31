"""
pptx_extractor.py - 增强版 python-pptx 全量文本提取
=====================================================

相比原始 onepage_extractor.py 的改进:
1. 递归遍历所有 shape（包括多层 group 嵌套），确保不遗漏任何文本
2. 同时记录每个 shape 的精确 EMU 坐标，为后续 PDF 截图提供 bbox
3. 分离"文本提取"和"图片处理"职责，图片由 pdf_screenshot 模块负责
4. 返回 raw shapes 列表，方便融合层做进一步分析
"""

import re
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple

from pptx import Presentation
from pptx.util import Emu


# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

MAIN_CONTENT_LAYOUT = "Blue Four Content"
SUMMARY_TABLE_NAME = "Group 17"

SECTION_PREFIXES = {
    "situation_description": "Situation Description",
    "actions": "Actions",
    "root_cause": "Hypothesis",
    "follow_up": "Follow up",
}

STATUS_PATTERN = re.compile(r"■\s*(.+?)(?:\n|$)")


# ---------------------------------------------------------------------------
# Shape 递归遍历（核心改进：不遗漏任何嵌套层级的文本）
# ---------------------------------------------------------------------------

def _iter_shapes_recursive(shapes, parent_left=0, parent_top=0):
    """
    递归遍历所有 shape，包括 group 内部嵌套。
    返回 (shape, absolute_left, absolute_top) 生成器。
    
    Group shape 的子 shape 坐标是相对于 group 的，需要累加父级偏移。
    """
    for shape in shapes:
        abs_left = parent_left + shape.left
        abs_top = parent_top + shape.top

        if shape.shape_type == 6:  # GROUP
            try:
                # 递归进入 group 内部
                yield from _iter_shapes_recursive(
                    shape.shapes,
                    parent_left=abs_left,
                    parent_top=abs_top
                )
            except Exception:
                pass
        else:
            yield shape, abs_left, abs_top


def get_all_shapes_info(slide) -> Dict[str, List[Dict[str, Any]]]:
    """
    获取 slide 上所有 shape 的完整信息。
    
    Returns:
        {
            "text_shapes": [...],   # 含文本的 shape
            "picture_shapes": [...], # 图片 shape
            "table_shapes": [...],   # 表格 shape
            "other_shapes": [...],   # 其他 shape（标注等）
        }
    """
    result = {
        "text_shapes": [],
        "picture_shapes": [],
        "table_shapes": [],
        "other_shapes": [],
    }

    for shape, abs_left, abs_top in _iter_shapes_recursive(slide.shapes):
        shape_info = {
            "name": shape.name,
            "shape_type": shape.shape_type,
            "left": abs_left,
            "top": abs_top,
            "width": shape.width,
            "height": shape.height,
        }

        if shape.has_table:
            shape_info["table"] = shape.table
            result["table_shapes"].append(shape_info)
        elif shape.shape_type == 13:  # PICTURE
            shape_info["image"] = shape.image
            result["picture_shapes"].append(shape_info)
        elif shape.has_text_frame and shape.text_frame.text.strip():
            shape_info["text"] = shape.text_frame.text.strip()
            shape_info["paragraphs"] = [
                p.text for p in shape.text_frame.paragraphs
            ]
            result["text_shapes"].append(shape_info)
        else:
            # 标注形状（圆形、箭头等）
            result["other_shapes"].append(shape_info)

    return result


# ---------------------------------------------------------------------------
# 结构化提取
# ---------------------------------------------------------------------------

def find_main_slide(prs: Presentation):
    """找到主内容页。"""
    for slide in prs.slides:
        if slide.slide_layout.name == MAIN_CONTENT_LAYOUT:
            return slide
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.name == SUMMARY_TABLE_NAME:
                return slide
    return None


def get_main_slide_index(prs: Presentation) -> Optional[int]:
    """返回主内容页在 slides 中的 index。"""
    for idx, slide in enumerate(prs.slides):
        if slide.slide_layout.name == MAIN_CONTENT_LAYOUT:
            return idx
    for idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if shape.name == SUMMARY_TABLE_NAME:
                return idx
    return None


def extract_title_info(prs: Presentation) -> Dict[str, str]:
    """从标题页提取报告名称、作者、日期。"""
    info = {"title": "", "author": "", "date": ""}
    if len(prs.slides) == 0:
        return info

    slide = prs.slides[0]
    for shape, abs_left, abs_top in _iter_shapes_recursive(slide.shapes):
        if not hasattr(shape, 'has_text_frame') or not shape.has_text_frame:
            continue
        text = shape.text_frame.text.strip()
        if not text:
            continue
        if "Title" in shape.name or "title" in shape.name:
            lines = [l.strip() for l in text.split("\n") if l.strip()]
            if lines:
                info["title"] = lines[0]
            for line in lines[1:]:
                date_match = re.search(r"(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})", line)
                if date_match:
                    info["date"] = date_match.group(1)
                    author = line.replace(date_match.group(0), "").strip()
                    if author:
                        info["author"] = author
                elif not info["author"] and line:
                    info["author"] = line
    return info


def extract_summary_table(shapes_info: Dict) -> Dict[str, str]:
    """从 table_shapes 中提取 Summary Table。"""
    result = {
        "line": "", "area": "", "problem_summary": "",
        "status": "", "category": "", "direction": "",
    }

    for ts in shapes_info["table_shapes"]:
        table = ts["table"]
        if len(table.rows) < 2 or len(table.columns) < 6:
            continue

        data_row = table.rows[1]
        cells = [cell.text.strip() for cell in data_row.cells]

        result["line"] = cells[0] if len(cells) > 0 else ""
        result["area"] = cells[1] if len(cells) > 1 else ""
        result["problem_summary"] = cells[2] if len(cells) > 2 else ""

        if len(cells) > 3:
            matches = STATUS_PATTERN.findall(cells[3])
            result["status"] = matches[0].strip() if matches else None
        if len(cells) > 4:
            matches = STATUS_PATTERN.findall(cells[4])
            result["category"] = matches[0].strip() if matches else None
        if len(cells) > 5:
            matches = STATUS_PATTERN.findall(cells[5])
            result["direction"] = matches[0].strip() if matches else None
        break

    return result


def extract_sections(shapes_info: Dict, slide=None) -> Dict[str, str]:
    """
    从 text_shapes 提取 4 个 section 内容。
    
    策略（优先级从高到低）：
    1. 用蓝色边框 bbox 精确定位：文本框落在哪个 section 边框内就归入哪个 section
    2. fallback: 关键词前缀匹配 + 空间四象限
    
    对于标题文本框（包含 section 关键词的），去掉标题行只保留正文。
    对于内容文本框（不含关键词的），整个文本直接归入对应 section。
    """
    sections = {
        "situation_description": "",
        "actions": "",
        "root_cause": "",
        "follow_up": "",
    }

    text_shapes = shapes_info["text_shapes"]

    # 尝试获取蓝色边框的精确 bbox
    section_bboxes = {}
    if slide is not None:
        section_bboxes = _find_section_bboxes(slide)

    if section_bboxes:
        # --- 方法 1: 用 section 边框 bbox 精确匹配 ---
        return _extract_sections_by_bbox(text_shapes, section_bboxes)
    else:
        # --- 方法 2 (fallback): 关键词 + 四象限 ---
        return _extract_sections_by_keyword_and_position(text_shapes)


def _extract_sections_by_bbox(text_shapes: List, section_bboxes: Dict[str, tuple]) -> Dict[str, str]:
    """
    用 section 蓝色边框的精确 bbox 判断每个文本框属于哪个 section。
    
    逻辑：
    1. 遍历所有 text_shape
    2. 对每个 text_shape，看它的中心点（或面积主体）落在哪个 section bbox 内
    3. 如果文本包含 section 标题关键词，去掉标题行只保留正文
    4. 否则整段文本归入对应 section
    """
    SECTION_KEYWORDS = {
        "situation_description": "Situation Description",
        "actions": "Actions",
        "root_cause": "Hypothesis",
        "follow_up": "Follow up",
    }

    # bbox key -> sections key 的映射
    bbox_to_section = {
        "situation_description": "situation_description",
        "actions": "actions",
        "root_cause": "root_cause",
        "follow_up": "follow_up",
    }

    sections = {
        "situation_description": [],
        "actions": [],
        "root_cause": [],
        "follow_up": [],
    }

    for ts in text_shapes:
        ts_left = ts["left"]
        ts_top = ts["top"]
        ts_right = ts_left + ts["width"]
        ts_bottom = ts_top + ts["height"]
        ts_cx = ts_left + ts["width"] / 2
        ts_cy = ts_top + ts["height"] / 2

        # 判断这个文本框属于哪个 section
        target_section = None
        best_overlap = 0

        for bbox_key, (sx0, sy0, sx1, sy1) in section_bboxes.items():
            # 计算重叠区域
            ox0 = max(ts_left, sx0)
            oy0 = max(ts_top, sy0)
            ox1 = min(ts_right, sx1)
            oy1 = min(ts_bottom, sy1)

            if ox1 > ox0 and oy1 > oy0:
                overlap = (ox1 - ox0) * (oy1 - oy0)
                if overlap > best_overlap:
                    best_overlap = overlap
                    target_section = bbox_to_section[bbox_key]

        # 中心点 fallback：如果重叠计算没结果，用中心点判断
        if target_section is None:
            for bbox_key, (sx0, sy0, sx1, sy1) in section_bboxes.items():
                if sx0 <= ts_cx <= sx1 and sy0 <= ts_cy <= sy1:
                    target_section = bbox_to_section[bbox_key]
                    break

        if target_section is None:
            continue  # 文本框不在任何 section 内（可能是 summary 区域等）

        # 提取文本内容
        text = ts["text"]

        # 检查是否是标题文本框（包含 section 关键词）
        keyword = SECTION_KEYWORDS.get(target_section, "")
        if keyword and (text.startswith(keyword) or keyword.lower() in text[:50].lower()):
            # 去掉标题行，只保留正文
            lines = text.split("\n")
            body_lines = []
            header_found = False
            for line in lines:
                if not header_found and (keyword in line or keyword.lower() in line.lower()):
                    header_found = True
                    # 保留冒号后面的内容（如日期、人名等）
                    after_colon = line.split(":", 1)[-1].strip() if ":" in line else ""
                    if after_colon:
                        body_lines.append(after_colon)
                else:
                    if line.strip():
                        body_lines.append(line.strip())
            if body_lines:
                sections[target_section].append("\n".join(body_lines))
        else:
            # 非标题文本框，整段归入
            if text.strip():
                sections[target_section].append(text.strip())

    # 合并各 section 的文本片段
    result = {}
    for key, texts in sections.items():
        result[key] = "\n".join(texts).strip()

    return result


def _extract_sections_by_keyword_and_position(text_shapes: List) -> Dict[str, str]:
    """
    Fallback 方法：关键词前缀匹配 + 空间四象限。
    当无法找到蓝色边框 shape 时使用。
    """
    sections = {
        "situation_description": "",
        "actions": "",
        "root_cause": "",
        "follow_up": "",
    }

    assigned_shapes = set()

    # --- Pass 1: 关键词前缀匹配 ---
    for section_key, prefix in SECTION_PREFIXES.items():
        matched_texts = []
        for i, ts in enumerate(text_shapes):
            text = ts["text"]
            if text.startswith(prefix) or prefix.lower() in text[:50].lower():
                assigned_shapes.add(i)
                lines = text.split("\n")
                body_lines = []
                header_found = False
                for line in lines:
                    if not header_found and (prefix in line or prefix.lower() in line.lower()):
                        header_found = True
                        after_colon = line.split(":", 1)[-1].strip() if ":" in line else ""
                        if after_colon:
                            matched_texts.append(after_colon)
                    else:
                        if line.strip():
                            body_lines.append(line.strip())
                if body_lines:
                    matched_texts.append("\n".join(body_lines))

        sections[section_key] = "\n".join(matched_texts).strip()

    # --- Pass 2: 空间位置 fallback ---
    section_header_positions = {}
    for i, ts in enumerate(text_shapes):
        for section_key, prefix in SECTION_PREFIXES.items():
            if ts["text"].startswith(prefix) or prefix.lower() in ts["text"][:50].lower():
                section_header_positions[section_key] = ts

    if len(section_header_positions) >= 2:
        all_lefts = [h["left"] for h in section_header_positions.values()]
        x_mid = (min(all_lefts) + max(all_lefts)) / 2 if len(set(all_lefts)) > 1 else 4500000

        y_mid = 4400000
        if "root_cause" in section_header_positions:
            y_mid = section_header_positions["root_cause"]["top"]
        elif "follow_up" in section_header_positions:
            y_mid = section_header_positions["follow_up"]["top"]

        summary_bottom = 1100000
        if section_header_positions:
            summary_bottom = min(h["top"] for h in section_header_positions.values())

        for i, ts in enumerate(text_shapes):
            if i in assigned_shapes:
                continue
            if ts["top"] < summary_bottom:
                continue

            left = ts["left"]
            top = ts["top"]

            if left < x_mid and top < y_mid:
                target = "situation_description"
            elif left >= x_mid and top < y_mid:
                target = "actions"
            elif left < x_mid and top >= y_mid:
                target = "root_cause"
            else:
                target = "follow_up"

            existing = sections[target]
            new_text = ts["text"]
            if new_text not in existing:
                sections[target] = f"{existing}\n{new_text}".strip() if existing else new_text
                assigned_shapes.add(i)

    return sections


def _find_section_bboxes(slide) -> Dict[str, tuple]:
    """
    找到 4 个 section 的蓝色边框 shape，返回它们的绝对 bbox。
    
    模板结构：每个 section 由一个矩形边框（或包含矩形的 Group）组成，
    矩形内的文本以 section 标题开头（"Situation Description"、"Actions"等）。
    
    Returns:
        {"situation_description": (left, top, right, bottom), ...}
        坐标为 EMU 绝对值。找不到的 section 不在字典中。
    """
    SECTION_KEYWORDS = {
        "situation_description": "Situation Description",
        "actions": "Actions",
        "root_cause": "Hypothesis",
        "follow_up": "Follow up",
    }

    bboxes = {}

    for shape in slide.shapes:
        # Case 1: 顶层 AUTO_SHAPE 矩形，直接包含 section 标题
        if shape.shape_type == 1 and hasattr(shape, 'has_text_frame') and shape.has_text_frame:
            text = shape.text_frame.text.strip()
            for key, keyword in SECTION_KEYWORDS.items():
                if key not in bboxes and (text.startswith(keyword) or keyword.lower() in text[:50].lower()):
                    bboxes[key] = (shape.left, shape.top, shape.left + shape.width, shape.top + shape.height)
                    break

        # Case 2: Group 包含矩形边框
        if shape.shape_type == 6:  # GROUP
            group_left = shape.left
            group_top = shape.top
            try:
                for child in shape.shapes:
                    if child.shape_type == 1 and hasattr(child, 'has_text_frame') and child.has_text_frame:
                        text = child.text_frame.text.strip()
                        for key, keyword in SECTION_KEYWORDS.items():
                            if key not in bboxes and (text.startswith(keyword) or keyword.lower() in text[:50].lower()):
                                # Group 的 bbox 作为整个 section 的边界
                                bboxes[key] = (
                                    group_left,
                                    group_top,
                                    group_left + shape.width,
                                    group_top + shape.height,
                                )
                                break
            except Exception:
                pass

    return bboxes


def _classify_image_by_bbox(ps: Dict[str, Any], section_bboxes: Dict[str, tuple]) -> Optional[str]:
    """
    根据图片与各 section bbox 的重叠面积比例，判断图片属于哪个 section。
    
    只有图片面积的 >30% 落在某个 section 内才计入。
    最终归入重叠面积最大的那个 section。
    
    Returns:
        "situation_images" / "actions_images" / ... 或 None（不属于任何 section）
    """
    img_left = ps["left"]
    img_top = ps["top"]
    img_right = img_left + ps["width"]
    img_bottom = img_top + ps["height"]
    img_area = ps["width"] * ps["height"]

    if img_area == 0:
        return None

    section_to_region = {
        "situation_description": "situation_images",
        "actions": "actions_images",
        "root_cause": "hypothesis_images",
        "follow_up": "followup_images",
    }

    overlaps = {}
    for section_key, (sx0, sy0, sx1, sy1) in section_bboxes.items():
        # 计算图片与 section bbox 的交叉区域
        ox0 = max(img_left, sx0)
        oy0 = max(img_top, sy0)
        ox1 = min(img_right, sx1)
        oy1 = min(img_bottom, sy1)

        if ox1 > ox0 and oy1 > oy0:
            overlap_area = (ox1 - ox0) * (oy1 - oy0)
            overlap_ratio = overlap_area / img_area
            if overlap_ratio > 0.3:  # 至少 30% 面积在这个 section 内
                overlaps[section_key] = overlap_area

    if not overlaps:
        return None

    # 归入重叠面积最大的 section
    best_section = max(overlaps, key=lambda k: overlaps[k])
    return section_to_region[best_section]


def _classify_image_by_area(ps: Dict[str, Any], x_mid: float, y_mid: float) -> str:
    """
    根据图片面积占比判断它属于哪个象限。
    
    如果图片跨越分界线，计算它在各象限的面积比例，
    只有主体（>60%）在某个象限才归入该象限。
    这样避免图片稍微越界就被错误分配。
    """
    left = ps["left"]
    top = ps["top"]
    right = left + ps["width"]
    bottom = top + ps["height"]
    
    total_area = ps["width"] * ps["height"]
    if total_area == 0:
        # fallback: 用中心点判断
        cx = left + ps["width"] / 2
        cy = top + ps["height"] / 2
        if cx < x_mid and cy < y_mid:
            return "situation_images"
        elif cx >= x_mid and cy < y_mid:
            return "actions_images"
        elif cx < x_mid:
            return "hypothesis_images"
        else:
            return "followup_images"

    # 计算图片在各象限的面积
    def _overlap_area(x0, y0, x1, y1):
        """计算图片与某个矩形区域的交叉面积。"""
        ox0 = max(left, x0)
        oy0 = max(top, y0)
        ox1 = min(right, x1)
        oy1 = min(bottom, y1)
        if ox1 > ox0 and oy1 > oy0:
            return (ox1 - ox0) * (oy1 - oy0)
        return 0

    # 四个象限的面积占比
    area_situation = _overlap_area(0, 0, x_mid, y_mid)           # 左上
    area_actions = _overlap_area(x_mid, 0, x_mid * 2, y_mid)    # 右上
    area_hypothesis = _overlap_area(0, y_mid, x_mid, y_mid * 2) # 左下
    area_followup = _overlap_area(x_mid, y_mid, x_mid * 2, y_mid * 2)  # 右下

    # 找面积最大的象限
    areas = {
        "situation_images": area_situation,
        "actions_images": area_actions,
        "hypothesis_images": area_hypothesis,
        "followup_images": area_followup,
    }
    
    return max(areas, key=lambda k: areas[k])


def get_image_regions(shapes_info: Dict, slide_width: int, slide_height: int, slide=None) -> List[Dict[str, Any]]:
    """
    获取所有图片区域的 bbox 信息（EMU 坐标），用于后续 PDF 截图。
    同时识别附近的标注 shape，扩大 bbox 范围。
    
    优先使用 section 蓝色边框 shape 的精确 bbox 来判断图片归属；
    如果找不到边框信息则 fallback 到面积占比四象限法。
    
    Returns:
        [{
            "region_name": "situation_images" / "hypothesis_images" / ...,
            "bbox_emu": (left, top, right, bottom),
            "bbox_relative": (x0, y0, x1, y1),  # 0~1 相对坐标
            "has_annotations": bool,
            "image_count": int,
        }, ...]
    """
    pic_shapes = shapes_info["picture_shapes"]
    annotation_shapes = [
        s for s in shapes_info["other_shapes"]
        if s["width"] < slide_width * 0.2  # 标注通常较小
    ]

    if not pic_shapes:
        return []

    # 尝试用蓝色边框 bbox 精确定位
    section_bboxes = {}
    if slide is not None:
        section_bboxes = _find_section_bboxes(slide)

    regions = {}

    if section_bboxes:
        # --- 方法 1: 用 section 边框的精确 bbox 判断 ---
        for ps in pic_shapes:
            region = _classify_image_by_bbox(ps, section_bboxes)
            if region is None:
                # 图片不在任何 section 边框内，用 fallback
                x_mid = slide_width / 2
                y_mid = slide_height * 0.6
                region = _classify_image_by_area(ps, x_mid, y_mid)

            if region not in regions:
                regions[region] = {"pics": [], "annotations": []}
            regions[region]["pics"].append(ps)
    else:
        # --- 方法 2 (fallback): 面积占比四象限法 ---
        x_mid = slide_width / 2
        y_mid = slide_height * 0.6

        for ps in pic_shapes:
            region = _classify_image_by_area(ps, x_mid, y_mid)

            if region not in regions:
                regions[region] = {"pics": [], "annotations": []}
            regions[region]["pics"].append(ps)

    # 将附近的标注 shape 归入对应区域
    for ann in annotation_shapes:
        ann_cx = ann["left"] + ann["width"] / 2
        ann_cy = ann["top"] + ann["height"] / 2
        for region_name, region_data in regions.items():
            for pic in region_data["pics"]:
                # 标注在图片范围附近
                if (abs(ann_cx - (pic["left"] + pic["width"] / 2)) < pic["width"] * 0.8
                        and abs(ann_cy - (pic["top"] + pic["height"] / 2)) < pic["height"] * 0.8):
                    region_data["annotations"].append(ann)
                    break

    # 计算每个区域的 bbox
    result = []
    for region_name, region_data in regions.items():
        all_shapes_in_region = region_data["pics"] + region_data["annotations"]
        
        left = min(s["left"] for s in all_shapes_in_region)
        top = min(s["top"] for s in all_shapes_in_region)
        right = max(s["left"] + s["width"] for s in all_shapes_in_region)
        bottom = max(s["top"] + s["height"] for s in all_shapes_in_region)

        # 加 3% padding
        pad_x = int((right - left) * 0.03)
        pad_y = int((bottom - top) * 0.03)
        left = max(0, left - pad_x)
        top = max(0, top - pad_y)
        right = min(slide_width, right + pad_x)
        bottom = min(slide_height, bottom + pad_y)

        result.append({
            "region_name": region_name,
            "bbox_emu": (left, top, right, bottom),
            "bbox_relative": (
                left / slide_width,
                top / slide_height,
                right / slide_width,
                bottom / slide_height,
            ),
            "has_annotations": len(region_data["annotations"]) > 0,
            "image_count": len(region_data["pics"]),
        })

    return result


# ---------------------------------------------------------------------------
# 主提取函数
# ---------------------------------------------------------------------------

def extract_pptx(pptx_path: str | Path) -> Dict[str, Any]:
    """
    从 PPTX 文件提取全量结构化信息。
    
    Returns:
        {
            "source_file": str,
            "title": str, "author": str, "date": str,
            "metadata": {...},
            "sections": {
                "situation_description": str,
                "actions": str,
                "root_cause": str,
                "follow_up": str,
            },
            "image_regions": [...],   # 图片区域 bbox 信息
            "slide_dimensions": {"width": int, "height": int},
            "main_slide_index": int,
            "raw_text_shapes": [...], # 完整 shape 信息（供 VLM 验证参考）
        }
    """
    pptx_path = Path(pptx_path)
    prs = Presentation(str(pptx_path))

    # 标题信息
    title_info = extract_title_info(prs)

    # 主内容页
    main_slide = find_main_slide(prs)
    main_slide_idx = get_main_slide_index(prs)

    if main_slide is None:
        return {
            "source_file": pptx_path.name,
            "error": f"未找到主内容页 (layout={MAIN_CONTENT_LAYOUT})",
            **title_info,
        }

    # 获取所有 shape 信息
    shapes_info = get_all_shapes_info(main_slide)

    # 提取各部分
    summary = extract_summary_table(shapes_info)
    sections = extract_sections(shapes_info, slide=main_slide)

    # 获取图片区域 bbox
    slide_width = prs.slide_width
    slide_height = prs.slide_height
    image_regions = get_image_regions(shapes_info, slide_width, slide_height, slide=main_slide)

    return {
        "source_file": pptx_path.name,
        "title": title_info["title"],
        "author": title_info["author"],
        "date": title_info["date"],
        "metadata": summary,
        "sections": sections,
        "image_regions": image_regions,
        "slide_dimensions": {"width": slide_width, "height": slide_height},
        "main_slide_index": main_slide_idx,
        "raw_text_shapes": shapes_info["text_shapes"],
    }
