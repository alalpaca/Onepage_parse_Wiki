#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
mineru_section_splitter.py
==========================
把 MinerU 输出的 *_content_list.json 按"板块"重新组织。

适用版式（典型的 Corning 5R 报告 / 类似五宫格 PPT 单页）：
    +----------------------------------------------------+
    |                  Summary 表格 (横跨)                |
    +----------------------------+-----------------------+
    |  Situation Description     |   Actions             |
    |                            |                       |
    +----------------------------+-----------------------+
    |  Hypothesis / Root cause   |   Follow up           |
    +----------------------------+-----------------------+

核心思路：
  1) 用关键字正则找 4 个 section 标题的 text item -> 拿到它们的 bbox 作为"锚点"
  2) 由锚点推断 x_split / y_split，把页面切成 4 个矩形 + 顶部 summary 区
  3) 其它每个 item 看 bbox 中心点落在哪个区，分配到对应 section
  4) 每个 section 内再按 (y, x) 排序，得到自然阅读顺序
  5) footer / page_number 等单独放到 page_meta，避免污染正文

还可顺手把 structured JSON 渲染成 Markdown 报告。
"""

from __future__ import annotations
import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

# ---------------------------------------------------------------------------
# 1. 可配置：板块标题的识别模式（顺序 = 在最终 JSON 里 sections 的展示顺序）
#    如果以后有别的版式，只需扩展 / 修改这个列表
# ---------------------------------------------------------------------------
SECTION_PATTERNS: list[tuple[str, re.Pattern]] = [
    ("situation",  re.compile(r"^\s*Situation\s*Description", re.I)),
    ("actions",    re.compile(r"^\s*Actions\s*[:：]",          re.I)),
    ("hypothesis", re.compile(r"^\s*Hypothesis",                re.I)),
    ("followup",   re.compile(r"^\s*Follow\s*up",               re.I)),
]

# 这些 type 不参与正文分块，单独放到 page_meta
IGNORE_TYPES = {"footer", "page_number", "header"}


# ---------------------------------------------------------------------------
# 2. 工具函数
# ---------------------------------------------------------------------------
def _center(bbox: list[float]) -> tuple[float, float]:
    x0, y0, x1, y1 = bbox
    return ((x0 + x1) / 2.0, (y0 + y1) / 2.0)


def _find_anchors(items: list[dict]) -> dict[str, dict]:
    """在一页 items 里找到 4 个 section 标题的 text item。"""
    anchors: dict[str, dict] = {}
    for it in items:
        if it.get("type") != "text":
            continue
        txt = it.get("text", "")
        for name, pat in SECTION_PATTERNS:
            if name not in anchors and pat.search(txt):
                anchors[name] = it
                break
    return anchors


def _split_lines(anchors: dict[str, dict]) -> tuple[float, float, float]:
    """根据 4 个锚点 bbox 推断 x_split / y_split / summary_y_max。"""
    sit, act = anchors["situation"], anchors["actions"]
    hyp, fup = anchors["hypothesis"], anchors["followup"]

    # 列分界：上一行两个标题之间
    x_split = (sit["bbox"][2] + act["bbox"][0]) / 2.0
    # 行分界：下方两个标题的"顶边"，更靠上的那条；这样正中间的图片会被划到上半
    y_split = min(hyp["bbox"][1], fup["bbox"][1])
    # summary 区域的下边界 = 最上面那个标题的 y_top
    summary_y_max = min(a["bbox"][1] for a in anchors.values())
    return x_split, y_split, summary_y_max


def _classify(item: dict, x_split: float, y_split: float) -> str:
    cx, cy = _center(item["bbox"])
    if cy < y_split:
        return "situation" if cx < x_split else "actions"
    return "hypothesis" if cx < x_split else "followup"


def _payload(it: dict) -> dict:
    """把 MinerU 原始 item 简化成可读 payload。"""
    t = it.get("type")
    if t == "text":
        return {"type": "text", "text": it.get("text", ""), "bbox": it["bbox"]}
    if t == "list":
        return {"type": "list",
                "sub_type": it.get("sub_type", "text"),
                "items": it.get("list_items", []),
                "bbox": it["bbox"]}
    if t == "image":
        return {"type": "image",
                "img_path": it.get("img_path", ""),
                "caption": it.get("image_caption", []),
                "footnote": it.get("image_footnote", []),
                "bbox": it["bbox"]}
    if t == "table":
        return {"type": "table",
                "html": it.get("table_body", ""),
                "img_path": it.get("img_path", ""),
                "caption": it.get("table_caption", []),
                "footnote": it.get("table_footnote", []),
                "bbox": it["bbox"]}
    return {"type": t, "raw": it}


# ---------------------------------------------------------------------------
# 3. 单页 -> structured dict
# ---------------------------------------------------------------------------
def build_page_blocks(items: list[dict], page_idx: int) -> dict[str, Any]:
    page_items = [it for it in items if it.get("page_idx") == page_idx]
    if not page_items:
        raise RuntimeError(f"page_idx={page_idx} 没有任何 item")

    anchors = _find_anchors(page_items)
    missing = [n for n, _ in SECTION_PATTERNS if n not in anchors]
    if missing:
        raise RuntimeError(
            f"page_idx={page_idx} 缺少这些板块标题: {missing}；"
            f"如果该页本来就没有它们，请用 --pages 跳过此页或自行扩展 SECTION_PATTERNS"
        )

    x_split, y_split, summary_y_max = _split_lines(anchors)
    anchor_ids = {id(a) for a in anchors.values()}

    out: dict[str, Any] = {
        "page_idx": page_idx,
        "layout": {
            "x_split": x_split,
            "y_split": y_split,
            "summary_y_max": summary_y_max,
        },
        "sections": {
            "summary":    {"header": "Summary",                       "content": []},
            "situation":  {"header": anchors["situation"]["text"],    "content": []},
            "actions":    {"header": anchors["actions"]["text"],      "content": []},
            "hypothesis": {"header": anchors["hypothesis"]["text"],   "content": []},
            "followup":   {"header": anchors["followup"]["text"],     "content": []},
        },
        "page_meta": [],
    }

    for it in page_items:
        if it.get("type") in IGNORE_TYPES:
            out["page_meta"].append(_payload(it))
            continue
        if id(it) in anchor_ids:
            continue   # 标题文本本身已作为 header

        cy = _center(it["bbox"])[1]
        # table 或位于顶部的 item -> summary
        if it.get("type") == "table" or cy < summary_y_max:
            out["sections"]["summary"]["content"].append(_payload(it))
            continue

        sec = _classify(it, x_split, y_split)
        out["sections"][sec]["content"].append(_payload(it))

    # 块内按阅读顺序排序
    for sec in out["sections"].values():
        sec["content"].sort(key=lambda x: (x["bbox"][1], x["bbox"][0]))
    return out


# ---------------------------------------------------------------------------
# 4. 多页 + Markdown 渲染
# ---------------------------------------------------------------------------
def build_document(items: list[dict], pages: list[int] | None = None) -> dict[str, Any]:
    """对一份文档里指定的若干页做分块；pages=None 时尝试所有页面。"""
    if pages is None:
        pages = sorted({it["page_idx"] for it in items})

    doc = {"pages": []}
    for p in pages:
        try:
            doc["pages"].append(build_page_blocks(items, p))
        except RuntimeError as e:
            doc["pages"].append({"page_idx": p, "error": str(e)})
    return doc


def _render_block_md(c: dict, img_base: str = "") -> str:
    t = c["type"]
    if t == "text":
        return c["text"]
    if t == "list":
        return "\n".join(f"- {li}" for li in c["items"])
    if t == "image":
        path = f"{img_base}{c['img_path']}" if img_base else c["img_path"]
        cap = " ".join(c.get("caption", []) or [])
        return f"![{cap}]({path})"
    if t == "table":
        return c.get("html", "")
    return ""


def to_markdown(doc: dict, img_base: str = "") -> str:
    lines: list[str] = []
    for page in doc["pages"]:
        lines.append(f"# Page {page['page_idx'] + 1}")
        if "error" in page:
            lines.append(f"> ⚠️ {page['error']}\n")
            continue
        for key in ["summary", "situation", "actions", "hypothesis", "followup"]:
            sec = page["sections"][key]
            lines.append(f"## {sec['header']}")
            for c in sec["content"]:
                lines.append(_render_block_md(c, img_base))
                lines.append("")
        lines.append("\n---\n")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# 5. CLI
# ---------------------------------------------------------------------------
def _process_one(src: Path, out_dir: Path, pages: list[int] | None,
                 emit_md: bool, img_base: str) -> None:
    items = json.loads(src.read_text(encoding="utf-8"))
    doc = build_document(items, pages=pages)

    out_json = out_dir / f"{src.stem}.structured.json"
    out_json.write_text(json.dumps(doc, ensure_ascii=False, indent=2),
                        encoding="utf-8")
    print(f"[OK] {src.name}  ->  {out_json.name}")

    if emit_md:
        out_md = out_dir / f"{src.stem}.structured.md"
        out_md.write_text(to_markdown(doc, img_base=img_base), encoding="utf-8")
        print(f"     +md  ->  {out_md.name}")


def main() -> int:
    ap = argparse.ArgumentParser(
        description="按板块重组 MinerU 输出 (*_content_list.json)"
    )
    ap.add_argument("inputs", nargs="+",
                    help="一个或多个 *_content_list.json 文件，或者一个目录")
    ap.add_argument("-o", "--out-dir", default=".",
                    help="输出目录，默认为当前目录")
    ap.add_argument("--pages", default="2",
                    help='要处理的 page_idx，逗号分隔；写 "all" 处理所有页。'
                         '默认 "2" 即第 3 页')
    ap.add_argument("--md", action="store_true",
                    help="同时输出 Markdown 报告")
    ap.add_argument("--img-base", default="",
                    help="Markdown 中图片路径前缀（比如 './assets/'）")
    args = ap.parse_args()

    if args.pages.strip().lower() == "all":
        pages = None
    else:
        pages = [int(x) for x in args.pages.split(",") if x.strip()]

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    # 收集输入文件
    files: list[Path] = []
    for p in args.inputs:
        path = Path(p)
        if path.is_dir():
            files.extend(sorted(path.glob("*_content_list.json")))
        elif path.is_file():
            files.append(path)
        else:
            print(f"[WARN] 跳过不存在的路径: {p}", file=sys.stderr)

    if not files:
        print("[ERR] 没找到任何输入文件", file=sys.stderr)
        return 1

    for f in files:
        try:
            _process_one(f, out_dir, pages, args.md, args.img_base)
        except Exception as e:
            print(f"[ERR] {f.name}: {e}", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
