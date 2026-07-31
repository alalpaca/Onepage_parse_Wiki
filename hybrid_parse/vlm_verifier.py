"""
vlm_verifier.py - VLM 校验与补漏模块
======================================

使用 Azure GPT-4o Vision API 对 python-pptx 的提取结果进行校验。
不是从零提取，而是"验证 + 补全"：
1. 将已提取的结构化文本 + PPT 页面截图一起发送给 VLM
2. VLM 检查是否有遗漏/错误，返回修正建议
3. 融合层根据建议决定是否采纳

这样 token 消耗更少，输出也更稳定。
"""

import os
import sys
import io
import json
import base64
import asyncio
from pathlib import Path
from typing import Dict, Any, Optional

try:
    import httpx
    from openai import AsyncAzureOpenAI
    from dotenv import load_dotenv
    HAS_VLM_DEPS = True
except ImportError:
    HAS_VLM_DEPS = False


# ---------------------------------------------------------------------------
# 初始化
# ---------------------------------------------------------------------------

def _init_vlm():
    """初始化 VLM 环境（加载 .env，patch SSL）。"""
    if not HAS_VLM_DEPS:
        raise RuntimeError(
            "VLM 依赖未安装。请运行: pip install openai httpx python-dotenv"
        )

    load_dotenv()

    # 禁用 SSL 验证（公司网络代理）
    _original_async_init = httpx.AsyncClient.__init__

    def _patched_async_init(self, *args, **kwargs):
        kwargs.setdefault("verify", False)
        _original_async_init(self, *args, **kwargs)

    httpx.AsyncClient.__init__ = _patched_async_init


# ---------------------------------------------------------------------------
# VLM 校验 Prompt
# ---------------------------------------------------------------------------

VERIFY_PROMPT_TEMPLATE = """你是一个专业的制造业设备故障报告校验助手。

我已经用程序从这页 PPT (One Page Issue Report) 中提取了以下结构化内容。
请你仔细观察图片，检查提取结果是否完整和准确。

## 已提取的内容:

```json
{extracted_json}
```

## 请你完成以下任务:

1. **检查遗漏**: 对照图片，看看有没有文字内容被遗漏（特别是小字、脚注、图片旁的标注文字）
2. **检查错误**: 看看提取的文字是否有明显错误（乱码、截断、字段分配错误）
3. **图片描述**: 描述页面中所有可见的设备照片内容（照片中能看到什么设备部件/故障现象）
4. **补充信息**: 如果有任何被遗漏的信息，请完整补充

请按以下 JSON 格式返回你的校验结果:

```json
{{
    "verification_status": "complete" | "has_issues",
    "missing_content": {{
        "situation_description": "遗漏的内容（没有则填 null）",
        "actions": "遗漏的内容（没有则填 null）",
        "root_cause": "遗漏的内容（没有则填 null）",
        "follow_up": "遗漏的内容（没有则填 null）",
        "metadata_corrections": {{}} 
    }},
    "image_descriptions": ["图片1描述", "图片2描述"],
    "errors_found": ["错误1描述", "错误2描述"],
    "confidence": 0.0-1.0
}}
```

重要规则:
- 只报告确实存在的问题，不要臆造内容
- Status/分类/改善方向字段：■（实心方框）表示选中，□（空心方框）表示未选中
- 保持原文，不做翻译或缩写
- confidence: 你对这份提取结果准确性的整体评分（1.0 = 完全准确）
- 如果没有任何问题，verification_status 填 "complete"，missing_content 所有字段填 null
"""


# ---------------------------------------------------------------------------
# 核心验证函数
# ---------------------------------------------------------------------------

async def _call_vlm(image_path: str, prompt: str) -> str:
    """调用 Azure GPT-4o Vision API。"""
    with open(image_path, "rb") as f:
        image_base64 = base64.b64encode(f.read()).decode("utf-8")

    # 根据文件扩展名确定 MIME type
    ext = Path(image_path).suffix.lower()
    mime_map = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg"}
    mime_type = mime_map.get(ext, "image/png")

    client = AsyncAzureOpenAI(
        api_key=os.getenv("LLM_BINDING_API_KEY", ""),
        azure_endpoint=os.getenv("LLM_BINDING_HOST", ""),
        api_version="2024-08-01-preview",
    )

    response = await client.chat.completions.create(
        model=os.getenv("AZURE_OPENAI_DEPLOYMENT", "gpt-4o"),
        messages=[
            {
                "role": "system",
                "content": "你是一个专业的制造业设备故障报告校验助手。请严格按照用户要求的 JSON 格式输出。"
            },
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:{mime_type};base64,{image_base64}"
                        }
                    }
                ]
            }
        ],
        temperature=0,
    )

    return response.choices[0].message.content or ""


def _parse_vlm_response(response_text: str) -> Dict[str, Any]:
    """解析 VLM 返回的 JSON（处理 markdown 代码块包裹）。"""
    text = response_text.strip()

    # 去掉 ```json ... ``` 包裹
    if text.startswith("```"):
        lines = text.split("\n")
        text = "\n".join(lines[1:])
        if text.endswith("```"):
            text = text[:-3].strip()

    try:
        return json.loads(text)
    except json.JSONDecodeError:
        # 尝试提取 JSON 部分
        import re
        json_match = re.search(r'\{.*\}', text, re.DOTALL)
        if json_match:
            try:
                return json.loads(json_match.group())
            except json.JSONDecodeError:
                pass
        return {
            "verification_status": "parse_error",
            "raw_response": response_text,
            "confidence": 0.0,
        }


async def verify_extraction(
    extracted_data: Dict[str, Any],
    page_screenshot_path: str | Path,
) -> Dict[str, Any]:
    """
    用 VLM 校验 python-pptx 的提取结果。

    Args:
        extracted_data: python-pptx 提取的结构化数据
        page_screenshot_path: PPT 页面截图路径（用于 VLM 视觉输入）

    Returns:
        VLM 校验结果 dict
    """
    _init_vlm()

    # 构造要发送给 VLM 的精简版提取结果
    data_for_vlm = {
        "metadata": extracted_data.get("metadata", {}),
        "situation_description": extracted_data.get("sections", {}).get("situation_description", ""),
        "actions": extracted_data.get("sections", {}).get("actions", ""),
        "root_cause": extracted_data.get("sections", {}).get("root_cause", ""),
        "follow_up": extracted_data.get("sections", {}).get("follow_up", ""),
        "title": extracted_data.get("title", ""),
        "author": extracted_data.get("author", ""),
        "date": extracted_data.get("date", ""),
    }

    prompt = VERIFY_PROMPT_TEMPLATE.format(
        extracted_json=json.dumps(data_for_vlm, ensure_ascii=False, indent=2)
    )

    response_text = await _call_vlm(str(page_screenshot_path), prompt)
    result = _parse_vlm_response(response_text)

    return result


def verify_extraction_sync(
    extracted_data: Dict[str, Any],
    page_screenshot_path: str | Path,
) -> Dict[str, Any]:
    """同步版本的 VLM 校验（方便在非异步上下文中调用）。"""
    return asyncio.run(verify_extraction(extracted_data, page_screenshot_path))
