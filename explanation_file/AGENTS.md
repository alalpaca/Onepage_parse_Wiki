# AGENTS.md

## Project Overview

本项目用于解析 Corning DSCM（Display Supply Chain Management）部门的固定格式 PPT 文件
（称为 "One Page" 或 "Issue Report"）。这些 PPT 是设备故障报告的标准化模板，
每份报告通常为单页或少数几页，记录制造产线上的设备问题（如报警、部件损坏等）。

项目的核心功能是将这些 One Page PPT 进行结构化内容提取和解析，输出结构化 JSON 数据，
后续将用于构建 Wiki 知识库。

**技术栈**: Python 3.10+ / MinerU (文档解析) / COM 自动化 (PPT→PDF 转换)

## Source Documents (One Page 格式)

源文件存放在 `02_source_documents/`，均为 `.pptx` 格式的设备故障报告：

| 文件名 | 内容描述 |
|--------|---------|
| `CG Stage2 EP24 Wheel Over Current Alarm Issue Report.pptx` | CG 工站 EP24 砂轮过电流报警 |
| `CG ULDCV电机传动皮带断裂issue report.pptx` | CG ULDCV 电机皮带断裂 |
| `CUT2 Y4 probe sensor 报警.pptx` | CUT2 Y4 探针传感器报警 |
| `L203 CG STA#2 R24沟槽冷却水水管接头脱落 Issue Report.pptx` | L203 CG 冷却水管接头脱落 |
| `One Page _WH201 CG _0001 STA 2 报警 T23 T24Error Detect issue report.pptx` | WH201 CG 报警 |

**One Page 共同特征**:
- 固定格式模板，通常 1-2 页
- 包含：标题、设备/产线信息、故障描述、根因分析、对策措施、时间线等
- 中英文混合内容
- 可能包含设备照片、流程图、表格

## Build & Run Commands

### Installation
```bash
pip install -r requirements.txt
```

### 数据处理流程

```bash
# 全流程: PPT→PDF→结构化解析
python run_pipeline.py all

# 单独运行某一步
python run_pipeline.py convert      # PPT → PDF
python run_pipeline.py parse        # PDF → content_list.json

# 指定解析器
python run_pipeline.py all --parser mineru

# 跳过转换（PDF已就绪时）
python run_pipeline.py all --skip-convert
```

### 分步手动运行
```bash
# Step 1: PPT → PDF（通过 COM 调用本机 Office）
python convert_to_pdf.py

# Step 2: PDF → 结构化 JSON（MinerU 解析）
python DocParser/BatchDocParser.py 03_converted_pdf --output 00_dscm_knowledge --parser mineru --source local
```

### Testing
无正式测试框架。测试通过手动脚本和输出文件验证。

### Linting / Formatting
未配置 linter 或 formatter。修改代码时请遵循下方的代码风格指南。

## Data Pipeline

```
02_source_documents/        → 03_converted_pdf/       → 00_dscm_knowledge/
(One Page PPT 原始文件)       (PDF，格式完整保留)        (content_list.json + 图片)
        │                           │                           │
        │  convert_to_pdf.py        │  BatchDocParser.py        │
        │  (COM 调用 Office)         │  (MinerU 解析)            │
        ▼                           ▼                           ▼
  .pptx/.docx               .pdf                    JSON 结构化数据 → Wiki
```

### 解析输出格式 (content_list.json)

每个 PPT 解析后生成一个 JSON 数组，元素为内容块：

```json
[
    {
        "type": "text",
        "text": "Issue Report - CG Stage2 EP24",
        "text_level": 1,
        "bbox": [x1, y1, x2, y2],
        "page_idx": 0
    },
    {
        "type": "image",
        "img_path": "images/equipment_photo.jpg",
        "bbox": [x1, y1, x2, y2],
        "page_idx": 0
    },
    {
        "type": "table",
        "img_path": "images/table.jpg",
        "table_body": "<table>...</table>",
        "bbox": [x1, y1, x2, y2],
        "page_idx": 0
    }
]
```

字段说明:
- `type`: 内容类型 (`text` / `image` / `table` / `equation` / `title` / `footer` / `page_number`)
- `page_idx`: 0-based 页码索引
- `bbox`: 定位框坐标 `[x1, y1, x2, y2]`
- `text`: 文本内容（text 类型）
- `img_path`: 图片相对路径（image/table 类型）

## Code Style Guidelines

### Language & Comments
- Python 3.10+ (使用 `str | Path` 联合类型语法)
- 注释和文档字符串主要使用**中文**（简体）
- 函数/类/变量名使用英文

### Naming Conventions
- **函数/方法:** `snake_case` (如 `group_text_by_page`, `extract_pdf_links`)
- **类:** `PascalCase` (如 `BatchParser`, `TimingLogger`)
- **常量:** `UPPER_SNAKE_CASE` (如 `OFFICE_EXTENSIONS`, `MAX_RETRIES`)
- **私有方法:** `_leading_underscore`
- **新文件命名:** 使用 `snake_case`（已有文件保持现状）

### Import Style
```python
# 1. 标准库
import os
import json
from pathlib import Path
from typing import Optional, Dict, List, Any, Tuple

# 2. 第三方库
from tqdm import tqdm
from raganything.parser import MineruParser

# 3. 项目内部
from hyperlink_extractor import inject_hyperlinks
```

### Type Hints
- 函数签名（参数和返回值）必须标注类型
- 复杂类型使用 `typing` 模块: `Dict`, `List`, `Optional`, `Tuple`, `Any`
- 函数体内部非必须

### Error Handling
```python
# 标准模式: try/except + 日志
try:
    result = some_operation()
except Exception as e:
    logger.error(f"Operation failed: {str(e)}")

# 可选依赖的优雅降级
try:
    import pymupdf
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False
```

## Project Structure

```
/                               # 项目根目录
├── 02_source_documents/        # One Page PPT 原始文件（输入）
├── 03_converted_pdf/           # PDF 转换结果
├── 00_dscm_knowledge/          # 解析输出 (content_list.json + images)
│
├── run_pipeline.py             # Pipeline 入口（convert + parse）
├── convert_to_pdf.py           # PPT/Word → PDF（COM 自动化）
├── hyperlink_extractor.py      # PDF 超链接提取与注入
│
├── DocParser/                  # 文档解析模块
│   ├── BatchDocParser.py       # 批量解析（MinerU/Docling，多线程）
│   └── Parser_readme.md        # 解析器安装指南
│
├── explanation_file/           # 项目文档
│   ├── AGENTS.md               # 本文件
│   ├── PIPELINE.md             # Pipeline 详细文档
│   ├── FILE_CONVERSION.md      # 文件转换策略文档
│   ├── MinerU_Parse_Explanation.md  # 解析器输出格式说明
│   └── readme.md               # 安装与使用 README
│
├── .env                        # 环境变量（gitignored）
├── requirements.txt            # Python 依赖
├── logs/                       # 运行日志（pipeline_timing.log）
└── .gitignore
```

## Key Dependencies

| Package | Purpose |
|---------|---------|
| `raganything` | 提供 MinerU 解析器接口 |
| `pymupdf` | PDF 超链接提取 |
| `comtypes` | COM 自动化，调用 Office 转 PDF（Windows only） |
| `tqdm` | 进度条 |
| `python-dotenv` | 环境变量加载 |

## Key Design Decisions

1. **PPT→PDF→JSON 三段式**: PPT 不直接解析，先通过 Office COM 转 PDF（保留格式/超链接），
   再用 MinerU 做结构化解析。这保证了解析质量最高。

2. **超链接保留**: MinerU 不解析 PDF 注解层，因此补充 PyMuPDF 后处理步骤提取超链接
   并以 Markdown 格式注入到 content_list 中。

3. **Windows 依赖**: 文件转换步骤依赖 Windows + Microsoft Office（COM 自动化），
   在 Linux/macOS 上需跳过转换步骤或使用已转换的 PDF。

4. **MinerU 模型**: `pipeline` 后端需要 `PDF-Extract-Kit-1.0` 模型（可 CPU 运行）；
   `vlm-*` 后端需要 `MinerU2.5-2509-1.2B` 模型（需 GPU ≥8GB）。
   模型通过 ModelScope 下载，详见 `DocParser/Parser_readme.md`。
