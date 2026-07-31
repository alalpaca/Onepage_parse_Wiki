"""
merger.py - 多源结果融合模块
==============================

将 python-pptx 提取结果、PDF 截图结果、VLM 校验结果融合为最终输出。

融合策略:
- 文本: 以 python-pptx 为基准，VLM 补漏
- 图片: PDF 区域截图 + 原图保存
- 元数据: python-pptx 为准，VLM 纠错
- 超链接: 从 PDF 提取注入
"""

import json
from pathlib import Path
from typing import Dict, List, Any, Optional


def merge_results(
    pptx_result: Dict[str, Any],
    screenshot_results: List[Dict[str, Any]],
    vlm_result: Optional[Dict[str, Any]] = None,
    hyperlinks: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """
    融合多源提取结果。

    Args:
        pptx_result: python-pptx 提取的结构化数据
        screenshot_results: PDF 区域截图结果列表
        vlm_result: VLM 校验结果（可选）
        hyperlinks: PDF 超链接列表（可选）

    Returns:
        最终融合的结构化 JSON
    """
    # --- 基础结构（来自 python-pptx）---
    final = {
        "source_file": pptx_result.get("source_file", ""),
        "title": pptx_result.get("title", ""),
        "author": pptx_result.get("author", ""),
        "date": pptx_result.get("date", ""),
        "metadata": pptx_result.get("metadata", {}),
        "sections": {
            "situation_description": pptx_result.get("sections", {}).get("situation_description", ""),
            "actions": pptx_result.get("sections", {}).get("actions", ""),
            "root_cause": pptx_result.get("sections", {}).get("root_cause", ""),
            "follow_up": pptx_result.get("sections", {}).get("follow_up", ""),
        },
        "images": [],
        "hyperlinks": [],
        "vlm_verification": None,
    }

    # --- 图片（来自 PDF 截图）---
    for sr in screenshot_results:
        if sr.get("success"):
            final["images"].append({
                "region_name": sr.get("region_name", "unknown"),
                "filename": sr.get("filename", ""),
                "path": sr.get("output_path", ""),
                "has_annotations": sr.get("has_annotations", False),
                "width": sr.get("width", 0),
                "height": sr.get("height", 0),
            })

    # --- 超链接（来自 PDF）---
    if hyperlinks:
        final["hyperlinks"] = hyperlinks

    # --- VLM 校验结果融合 ---
    if vlm_result and vlm_result.get("verification_status") != "parse_error":
        final["vlm_verification"] = {
            "status": vlm_result.get("verification_status", "unknown"),
            "confidence": vlm_result.get("confidence", 0.0),
            "image_descriptions": vlm_result.get("image_descriptions", []),
            "errors_found": vlm_result.get("errors_found", []),
        }

        # 如果 VLM 发现了遗漏，补充到对应 section
        missing = vlm_result.get("missing_content", {})
        if missing:
            _apply_vlm_supplements(final["sections"], missing)

        # 如果 VLM 发现了 metadata 错误，标记但不自动覆盖
        meta_corrections = missing.get("metadata_corrections", {})
        if meta_corrections:
            final["vlm_verification"]["metadata_corrections"] = meta_corrections

        # 图片描述单独存放（不追加到截图 images 里）
        img_descs = vlm_result.get("image_descriptions", [])
        if img_descs:
            final["vlm_verification"]["image_descriptions"] = img_descs

    return final


def _apply_vlm_supplements(sections: Dict[str, str], missing: Dict[str, Any]) -> None:
    """
    将 VLM 发现的遗漏内容追加到对应 section。
    
    策略: 只追加，不覆盖。用 "[VLM补充]" 标记来源。
    """
    section_keys = ["situation_description", "actions", "root_cause", "follow_up"]

    for key in section_keys:
        supplement = missing.get(key)
        if supplement and supplement != "null" and supplement.strip():
            existing = sections[key]
            if supplement.strip() not in existing:
                # 追加补充内容
                marker = "\n\n[VLM补充]"
                sections[key] = f"{existing}{marker} {supplement.strip()}" if existing else supplement.strip()


def save_final_result(
    result: Dict[str, Any],
    output_dir: str | Path,
    file_stem: str,
) -> Path:
    """
    保存最终融合结果为 JSON。

    Args:
        result: 融合后的结构化数据
        output_dir: 输出目录
        file_stem: 文件名（不含扩展名）

    Returns:
        输出文件路径
    """
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    output_path = output_dir / f"{file_stem}_hybrid.json"

    with output_path.open("w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    return output_path


def render_markdown(result: Dict[str, Any]) -> str:
    """将融合结果渲染为 Markdown 格式。"""
    lines = []

    lines.append(f"# {result.get('title', 'One Page Report')}")
    lines.append("")
    lines.append(f"- **Author**: {result.get('author', 'N/A')}")
    lines.append(f"- **Date**: {result.get('date', 'N/A')}")
    lines.append(f"- **Source**: {result.get('source_file', 'N/A')}")
    lines.append("")

    # Metadata
    meta = result.get("metadata", {})
    if meta:
        lines.append("## Summary")
        lines.append("")
        lines.append(f"| Field | Value |")
        lines.append(f"|-------|-------|")
        for key, value in meta.items():
            # None 显示为 null，换行替换为空格（避免破坏表格格式）
            if value is None:
                display_value = "null"
            else:
                display_value = str(value).replace("\n", " ").replace("\r", "")
            lines.append(f"| {key} | {display_value} |")
        lines.append("")

    # Sections
    section_titles = {
        "situation_description": "Situation Description",
        "actions": "Actions",
        "root_cause": "Hypothesis / Root Cause",
        "follow_up": "Follow Up",
    }

    sections = result.get("sections", {})
    for key, title in section_titles.items():
        content = sections.get(key, "")
        lines.append(f"## {title}")
        lines.append("")
        if content:
            lines.append(_format_section_content(content))
        else:
            lines.append("*No content*")
        lines.append("")

    # Images
    images = result.get("images", [])
    vlm = result.get("vlm_verification")
    vlm_img_descs = vlm.get("image_descriptions", []) if vlm else []

    if images or vlm_img_descs:
        lines.append("## Images")
        lines.append("")

        # 先展示截图（用相对路径 images/xxx.png）
        for img in images:
            path = img.get("path", img.get("filename", ""))
            region_name = img.get("region_name", "")
            if path:
                from pathlib import Path as _Path
                # 用 images/<filename> 相对路径（md 和 images/ 在同一目录下）
                img_filename = _Path(path).name
                rel_path = f"images/{img_filename}"

                if " " in rel_path:
                    lines.append(f"![{region_name}](<{rel_path}>)")
                else:
                    lines.append(f"![{region_name}]({rel_path})")
                lines.append("")

        # 再列出 VLM 图片描述
        if vlm_img_descs:
            lines.append("**图片内容描述 (VLM):**")
            lines.append("")
            for i, desc in enumerate(vlm_img_descs, 1):
                lines.append(f"{i}. {desc}")
            lines.append("")

    # Hyperlinks
    hyperlinks = result.get("hyperlinks", [])
    if hyperlinks:
        lines.append("## Hyperlinks")
        lines.append("")
        for link in hyperlinks:
            lines.append(f"- [{link.get('text', link.get('url', ''))}]({link.get('url', '')})")
        lines.append("")

    # VLM verification summary
    vlm = result.get("vlm_verification")
    if vlm:
        lines.append("---")
        lines.append(f"*VLM Verification: {vlm.get('status', 'N/A')} "
                     f"(confidence: {vlm.get('confidence', 0):.0%})*")
        errors = vlm.get("errors_found", [])
        if errors:
            lines.append("")
            lines.append("**Issues found:**")
            for err in errors:
                lines.append(f"- {err}")

    return "\n".join(lines)


def _format_section_content(content: str) -> str:
    """
    格式化 section 内容，确保 Markdown 正确渲染。
    
    处理：
    1. 有序列表：将 "1.xxx" 修正为 "1. xxx"（数字+点后必须有空格）
    2. 保留段落间的换行
    """
    import re

    output_lines = []
    for line in content.split("\n"):
        # 修正有序列表格式：数字+点后面没有空格的情况
        # 如 "1.检查..." → "1. 检查..."、"4.重新..." → "4. 重新..."
        fixed_line = re.sub(r'^(\d+)\.(\S)', r'\1. \2', line)
        output_lines.append(fixed_line)

    return "\n".join(output_lines)
