# One Page 解析 Pipeline

本文档描述从原始 PPT 文档到结构化 JSON 的完整解析流程。

---

## 流程概览

```
原始文档 (PPT/Word) → PDF 转换 → 结构化解析 → content_list.json → Wiki
```

---

## 目录结构

```
项目根目录/
├── 02_source_documents/     ← 放入原始 Word/PPT 文件
├── 03_converted_pdf/        ← 转换后的 PDF
├── 00_dscm_knowledge/       ← 解析输出 (content_list.json + images)
├── run_pipeline.py          ← 集成运行脚本
├── convert_to_pdf.py        ← 文件转换脚本
├── DocParser/               ← 文档解析
├── hyperlink_extractor.py   ← 超链接提取与注入
└── .env                     ← 环境配置（可选）
```

数据流向：

```
02_source_documents/ → 03_converted_pdf/ → 00_dscm_knowledge/
    (PPT/Word)              (PDF)            (content_list.json + images)
```

---

## 快速开始

### 全流程运行

```bash
# 将 PPT 文件放入 02_source_documents/，然后：
python run_pipeline.py all
```

### 单独运行某一步

```bash
python run_pipeline.py convert      # 仅 PPT/Word → PDF
python run_pipeline.py parse        # 仅 PDF → content_list.json
```

### 可选参数

```bash
--parser mineru|docling    # 指定解析器，默认 mineru
--skip-convert             # 跳过转换步骤（PDF已在 03_converted_pdf/ 中时）
```

---

## 分步手动运行

```bash
# Step 1: PPT/Word → PDF
python convert_to_pdf.py

# Step 2: PDF → 结构化解析
python DocParser/BatchDocParser.py 03_converted_pdf --output 00_dscm_knowledge --parser mineru --source local
```

---

## 各阶段详解

### Stage 1: 文件转换 (PPT/Word → PDF)

**入口**: `convert_to_pdf.py`

**作用**: 通过 COM 自动化调用本机 Office，将 PPT/Word 转为 PDF，保留格式和超链接。

| 项目 | 说明 |
|------|------|
| 输入 | `02_source_documents/` 中的 `.pptx`, `.ppt`, `.docx`, `.doc`, `.rtf`, `.odt` |
| 输出 | `03_converted_pdf/` |
| 依赖 | `pip install comtypes`，需安装 Microsoft Office |

详见 [FILE_CONVERSION.md](FILE_CONVERSION.md)。

---

### Stage 2: 文档解析 (PDF → JSON)

**入口**: `DocParser/BatchDocParser.py`

**作用**: 将 PDF 转换为结构化 JSON。

| 项目 | 说明 |
|------|------|
| 输入 | `03_converted_pdf/` 中的 PDF 文件 |
| 解析器 | MinerU (`MineruParser`) 或 Docling (`DoclingParser`) |
| 并行处理 | `ThreadPoolExecutor` 多线程并行 |
| 输出 | `00_dscm_knowledge/<doc_name>/<doc_name>/vlm/<doc_name>_content_list.json` |

### CLI 参数

```bash
python DocParser/BatchDocParser.py <paths...> --output <output_dir> [options]
```

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `paths` (位置参数) | 必填 | 文件路径或目录（支持多个） |
| `--output` / `-o` | 必填 | 输出目录 |
| `--parser` | `mineru` | 解析器：`mineru` 或 `docling` |
| `--method` | `auto` | 解析方式：`auto` / `txt` / `ocr` |
| `--backend` / `-b` | `pipeline` | 后端：`pipeline`(CPU) / `vlm-auto-engine`(GPU) 等 |
| `--source` | `huggingface` | 模型来源：`huggingface` / `modelscope` / `local` |
| `--workers` | `1` | 并行线程数 |
| `--lang` / `-l` | `None` | 文档语言（`ch` / `en` / `ja`） |
| `--timeout` | `300` | 单文件超时（秒） |
| `--no-formula` | - | 禁用公式解析 |
| `--no-table` | - | 禁用表格解析 |

### 输出目录结构

```
00_dscm_knowledge/
├── <DocName>/
│   └── <DocName>/
│       └── vlm/
│           ├── <DocName>_content_list.json   ← 核心输出
│           ├── <DocName>_origin.pdf          ← 原始文档副本
│           ├── <DocName>_layout.pdf          ← 版面分析可视化
│           ├── <DocName>_middle.json         ← 中间解析结果
│           ├── <DocName>.md                  ← Markdown 导出
│           └── images/                       ← 提取的图片
│               └── *.jpg
└── batch_result.json                         ← 批处理汇总
```

### `content_list.json` 数据结构

每个元素是一个内容块：

```json
{
    "type": "text",        // text / image / table / equation / title / footer / page_number
    "text": "内容文本",
    "page_idx": 0,         // 0-based 页码索引
    "bbox": [x1, y1, x2, y2]  // 定位框
}
```

---

## 流程图

```
┌──────────────────────┐
│  02_source_documents/ │
│  (PPT/Word 原始文件)  │
└──────────┬───────────┘
           │  python run_pipeline.py convert
           ▼
┌──────────────────────┐
│  03_converted_pdf/    │
│  (PDF 文件)           │
└──────────┬───────────┘
           │  python run_pipeline.py parse
           ▼
┌──────────────────────────────┐
│  00_dscm_knowledge/          │
│  (content_list.json + images) │
│                              │
│  结构化内容：                 │
│  • 文本块（标题/正文/列表）  │
│  • 图片（设备照片/流程图）   │
│  • 表格（HTML 格式）         │
│  • 超链接（Markdown 注入）   │
└──────────────────────────────┘
           │
           ▼
      后续: Wiki 构建
```

---

## 计时日志

每次运行 `run_pipeline.py` 会自动记录每个文件的转换/解析耗时，保存到：

```
logs/pipeline_timing.log
```

---

## 注意事项

1. **转换依赖 Office**: `convert_to_pdf.py` 通过 COM 自动化调用 Microsoft Office，
   需要 Windows + Office 环境。无 Office 时可手动导出 PDF 放入 `03_converted_pdf/`。
2. **MinerU 模型**: 首次运行 parse 前需下载预训练模型，详见 `DocParser/Parser_readme.md`。
   推荐使用 `--source local` 避免每次运行时联网检查。
3. **解析器后端**: `pipeline` 后端可 CPU 运行；`vlm-*` 后端需要 GPU (≥8GB)。
