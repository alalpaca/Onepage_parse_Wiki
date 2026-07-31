"""
VLM 测试：用 Azure GPT-4o Vision 从 PPT 截图中提取结构化内容
"""
import io
import sys
import os
import base64
import asyncio
import httpx
from dotenv import load_dotenv
from openai import AsyncAzureOpenAI

# UTF-8 输出
if sys.stdout.encoding != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

# 加载 .env
load_dotenv()

# 禁用 SSL 验证（公司网络代理问题）
_original_async_init = httpx.AsyncClient.__init__

def _patched_async_init(self, *args, **kwargs):
    kwargs.setdefault("verify", False)
    _original_async_init(self, *args, **kwargs)

httpx.AsyncClient.__init__ = _patched_async_init


async def extract_ppt_content(image_path: str, prompt: str) -> str:
    """
    用 VLM 从 PPT 截图中提取内容

    参数:
        image_path: PPT 截图的文件路径
        prompt: 告诉模型你要提取什么
    """
    # 1. 读取图片，转成 base64
    with open(image_path, "rb") as f:
        image_base64 = base64.b64encode(f.read()).decode("utf-8")

    # 2. 创建 Azure OpenAI 客户端
    client = AsyncAzureOpenAI(
        api_key=os.getenv("LLM_BINDING_API_KEY"),
        azure_endpoint=os.getenv("LLM_BINDING_HOST"),
        api_version="2024-08-01-preview",
    )

    # 3. 发送请求：文字 + 图片
    response = await client.chat.completions.create(
        model=os.getenv("AZURE_OPENAI_DEPLOYMENT", "gpt-4o"),
        messages=[
            {
                "role": "system",
                "content": "你是一个专业的制造业设备故障报告提取助手。请严格按照用户要求的格式输出。"
            },
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/png;base64,{image_base64}"
                        }
                    }
                ]
            }
        ],
        temperature=0,
    )

    # 4. 返回模型的回答
    return response.choices[0].message.content


async def main():
    image_path = "test_img.png"

    if not os.path.exists(image_path):
        print(f"图片不存在: {image_path}")
        return

    print(f"图片: {image_path}")
    print(f"Deployment: {os.getenv('AZURE_OPENAI_DEPLOYMENT')}")
    print("正在调用 Azure OpenAI Vision API...")
    print("-" * 60)

    prompt = """请提取这页PPT（One Page Issue Report）中的所有内容，按以下JSON格式返回：
{
    "line": "线别",
    "area": "区域",
    "problem_summary": "问题简述",
    "status": "Open/Close/Monitor",
    "category": "分类",
    "direction": "改善方向",
    "situation_description": "问题描述（完整内容）",
    "actions": "处理步骤（完整内容）",
    "root_cause": "根因分析",
    "follow_up": "后续跟进",
    "date": "日期",
    "author": "作者/处理人",
    "image_descriptions": ["图片1描述", "图片2描述"]
}

重要规则：
1. Status/分类/改善方向字段：■（实心方框）表示选中，□（空心方框）表示未选中。只填写■后面的选项文字。
2. 请提取所有可见文字内容，保持原文不做翻译或缩写。
3. image_descriptions：请描述页面中每张设备照片的内容（照片通常位于左下区域），说明照片中能看到什么设备部件/故障现象。
4. 如果某个字段没有内容，填 null。"""

    try:
        result = await extract_ppt_content(image_path, prompt)
        print(result)

        # 保存结果到 07_vlm_extracted/
        import json
        from pathlib import Path

        output_dir = Path("07_vlm_extracted")
        output_dir.mkdir(parents=True, exist_ok=True)

        # 文件名基于图片名
        img_stem = Path(image_path).stem
        output_path = output_dir / f"{img_stem}.json"

        # 尝试解析为 JSON 保存（去掉 markdown 代码块标记）
        json_text = result.strip()
        if json_text.startswith("```"):
            # 去掉 ```json 和 ``` 包裹
            json_text = "\n".join(json_text.split("\n")[1:])
            if json_text.endswith("```"):
                json_text = json_text[:-3].strip()

        try:
            parsed = json.loads(json_text)
            with output_path.open("w", encoding="utf-8") as f:
                json.dump(parsed, f, ensure_ascii=False, indent=2)
        except json.JSONDecodeError:
            # 如果无法解析为 JSON，保存原始文本
            output_path = output_dir / f"{img_stem}.txt"
            with output_path.open("w", encoding="utf-8") as f:
                f.write(result)

        print(f"\n结果已保存: {output_path}")

    except Exception as e:
        print(f"调用失败: {type(e).__name__}: {e}")


if __name__ == "__main__":
    asyncio.run(main())
