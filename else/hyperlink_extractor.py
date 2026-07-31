"""
PDF 超链接提取与注入模块

功能：用 PyMuPDF 从原始 PDF 中提取隐式超链接（Link Annotation），
然后将链接以 Markdown 格式注入到 MinerU 生成的 content_list 中。

注意：仅在内存中修改 content_list，不回写磁盘上的 json 文件。
"""

import re
from pathlib import Path
from typing import Dict, List
from collections import defaultdict

try:
    import pymupdf
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False


def extract_pdf_links(pdf_path: str | Path) -> List[Dict]:
    """
    从 PDF 中提取所有隐式超链接（带 URI 的 Link Annotation）。

    Args:
        pdf_path: PDF 文件路径

    Returns:
        [{page_idx, anchor_text, url, bbox}, ...]
    """
    if not HAS_PYMUPDF:
        return []

    pdf_path = Path(pdf_path).resolve()

    # Windows 长路径支持：resolve 后绝对路径可能超过 260 字符
    path_str = str(pdf_path)
    if len(path_str) > 240 and not path_str.startswith("\\\\?\\"):
        path_str = f"\\\\?\\{path_str}"

    doc = pymupdf.open(path_str)
    results = []

    for page_num in range(len(doc)):
        page = doc[page_num]
        for link in page.get_links():
            if not link.get("uri"):
                continue

            rect = pymupdf.Rect(link["from"])
            anchor_text = page.get_text("text", clip=rect).strip()
            anchor_text = re.sub(r'\s+', ' ', anchor_text).strip()

            # 过滤纯符号锚文本（如 bullet "•"、空文本）
            if len(anchor_text) <= 2:
                continue

            results.append({
                "page_idx": page_num,
                "anchor_text": anchor_text,
                "url": link["uri"],
            })

    doc.close()
    return results


def inject_hyperlinks(
    content_list: List[Dict], pdf_path: str | Path
) -> List[Dict]:
    """
    将 PDF 超链接以 Markdown 格式注入到 content_list 的文本中。

    在内存中直接修改 content_list 中的 item，不回写磁盘。
    处理三种 content 类型：text、list、table。

    Args:
        content_list: MinerU 解析生成的 content_list
        pdf_path: 原始 PDF 文件路径

    Returns:
        修改后的 content_list（同一引用，原地修改）
    """
    links = extract_pdf_links(pdf_path)
    if not links:
        return content_list

    # 按 page_idx 分组
    page_links: Dict[int, List[Dict]] = defaultdict(list)
    for link in links:
        page_links[link["page_idx"]].append(link)

    injected_count = 0

    for item in content_list:
        page_idx = item.get("page_idx", -1)
        if page_idx not in page_links:
            continue

        for link in page_links[page_idx]:
            anchor = link["anchor_text"]
            url = link["url"]
            md_link = f"[{anchor}]({url})"

            # text 类型：直接替换
            if item.get("type") == "text" and anchor in item.get("text", ""):
                item["text"] = item["text"].replace(anchor, md_link, 1)
                injected_count += 1

            # list 类型：逐个 list_item 检查
            elif item.get("type") == "list" and item.get("list_items"):
                for i, li in enumerate(item["list_items"]):
                    if anchor in li:
                        item["list_items"][i] = li.replace(anchor, md_link, 1)
                        injected_count += 1

            # table 类型：在 table_body HTML 中替换
            elif item.get("type") == "table" and anchor in item.get("table_body", ""):
                item["table_body"] = item["table_body"].replace(anchor, md_link, 1)
                injected_count += 1

    if injected_count > 0:
        print(f"  [超链接] 注入 {injected_count} 个链接（来自 {len(links)} 个提取结果）")

    return content_list
