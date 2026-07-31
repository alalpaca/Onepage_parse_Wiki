# One Page Parse

将 Corning DSCM 部门的固定格式 PPT（One Page Issue Report）解析为结构化 JSON 数据。

## Quick Start

```bash
# 1. 安装依赖
pip install -r requirements.txt

# 2. 将 PPT 文件放入 02_source_documents/

# 3. 运行解析管线
python run_pipeline.py all
```

输出在 `00_dscm_knowledge/` 中，每篇文档生成 `*_content_list.json` + 提取的图片。

## Prerequisites

- Python 3.10+
- Microsoft Office（用于 PPT→PDF 转换，Windows only）
- MinerU 预训练模型（详见 `DocParser/Parser_readme.md`）

## Pipeline

```
02_source_documents/  →  03_converted_pdf/  →  00_dscm_knowledge/
     (PPT)                    (PDF)              (JSON + images)
```

| 步骤 | 命令 | 说明 |
|------|------|------|
| 全流程 | `python run_pipeline.py all` | 转换 + 解析 |
| 仅转换 | `python run_pipeline.py convert` | PPT → PDF |
| 仅解析 | `python run_pipeline.py parse` | PDF → JSON |
| 跳过转换 | `python run_pipeline.py all --skip-convert` | PDF 已就绪时 |

## MinerU Model Setup

首次运行 parse 前需下载模型：

```bash
pip install modelscope
modelscope download --model OpenDataLab/PDF-Extract-Kit-1.0
```

若网络不通，可用 Git 克隆：

```bash
git clone https://www.modelscope.cn/OpenDataLab/PDF-Extract-Kit-1.0.git "C:\Users\<用户名>\.cache\modelscope\hub\models\OpenDataLab\PDF-Extract-Kit-1___0"
```

下载后创建 `C:\Users\<用户名>\mineru.json`：

```json
{
    "models-dir": {
        "pipeline": "C:/Users/<用户名>/.cache/modelscope/hub/models/OpenDataLab/PDF-Extract-Kit-1___0"
    }
}
```

详细安装指南见 `DocParser/Parser_readme.md`。

## Output Format

解析输出为 `content_list.json`，结构为内容块数组：

```json
[
    {"type": "text", "text": "...", "page_idx": 0, "bbox": [x1,y1,x2,y2]},
    {"type": "image", "img_path": "images/xxx.jpg", "page_idx": 0},
    {"type": "table", "table_body": "<table>...</table>", "page_idx": 0}
]
```

## Documentation

- `explanation_file/PIPELINE.md` — 完整管线文档
- `explanation_file/FILE_CONVERSION.md` — 文件转换策略
- `explanation_file/MinerU_Parse_Explanation.md` — 解析器输出说明
- `DocParser/Parser_readme.md` — MinerU 安装指南
