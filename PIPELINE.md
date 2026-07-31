# One Page Parse — Pipeline 交接文档

> 本文档描述**当前正在使用的解析 pipeline**（Hybrid 融合方案）及其完整执行步骤，用于同事交接。
> 项目其余目录中还保留着历史上探索过的其他解析方案（MinerU / python-pptx / VLM 单独方案），仅作对比参考，**不属于当前主流程**，详见文末「历史遗留说明」。

---

## 1. 项目目标

将 Corning DSCM 部门固定模板的 **One Page Issue Report**（设备故障报告 PPT）解析为结构化 JSON，
供后续构建 Wiki 知识库使用。

每份报告为固定模板（版式名 `Blue Four Content`），主内容页分为 4 个板块：

- **situation_description**（故障描述）
- **actions**（对策措施）
- **root_cause**（根因分析）
- **follow_up**（后续跟进）

外加标题、作者、日期、产线/设备等元数据，可能包含设备照片、流程图、表格、超链接。

---

## 2. 当前 Pipeline —— Hybrid 融合方案

**入口脚本**：`hybrid_parse/run_hybrid.py`

核心思路：以 **python-pptx 精确提取** 为基准，用 **PDF 区域截图** 保留图片标注，
再用 **VLM（GPT-4o Vision）交叉校验** 补漏，最后融合成一份结构化 JSON。

```
┌──────────────────────────────────────────────────────────────┐
│  输入: PPTX (One Page Issue Report)                            │
│                                                                │
│  Step 1  PDF 转换      PPTX → PDF   (COM 调 Office，PDF存在则跳过) │
│  Step 2  文本提取      python-pptx 全量提取 → 4 板块 + 元数据      │
│                        + 返回图片区域 bbox                       │
│  Step 3  区域截图      对图片区域 bbox 在 PDF 上高清截图（保留标注） │
│  Step 3.5 超链接提取   PyMuPDF 从 PDF 注解层提取超链接            │
│  Step 4  VLM 校验      GPT-4o Vision 以 pptx 结果为基准查漏补缺    │
│  Step 5  融合输出      合并四方结果 → <名字>_hybrid.json (+.md)    │
│                                                                │
│  输出: 08_hybrid_output/<文件名>/<文件名>_hybrid.json + images/  │
└──────────────────────────────────────────────────────────────┘
```

### 各步骤实现文件

| 步骤 | 代码位置 | 说明 |
|------|----------|------|
| Step 1 PDF 转换 | `FIle_transfer/convert_to_pdf.py`（被 subprocess 调用） | COM 自动化调 Microsoft Office 转 PDF，失败回退 LibreOffice |
| Step 2 文本提取 | `hybrid_parse/pptx_extractor.py` → `extract_pptx()` | 递归遍历所有 shape，按模板蓝框 bbox 把文本/图片归类到 4 板块 |
| Step 3 区域截图 | `hybrid_parse/pdf_screenshot.py` → `screenshot_multiple_regions()` | 用 PyMuPDF 对图片区域截高清图，保留原图标注 |
| Step 3.5 超链接 | `hybrid_parse/pdf_screenshot.py` → `extract_hyperlinks()` | 提取 PDF 注解层 URI |
| Step 4 VLM 校验 | `hybrid_parse/vlm_verifier.py` → `verify_extraction_sync()` | Azure GPT-4o Vision，验证+补全，返回 confidence |
| Step 5 融合输出 | `hybrid_parse/merger.py` → `merge_results()` / `save_final_result()` / `render_markdown()` | 合并四方结果，输出 JSON / Markdown |
| 流程编排 | `hybrid_parse/run_hybrid.py` → `process_single_file()` | 串联 Step 1–5，逐文件计时打印 |

---

## 3. 目录结构

```
one_page_parse/
├── PIPELINE.md                  ← 本文档
├── requirements.txt             ← Python 依赖
├── .env                         ← VLM 密钥配置（不提交，见第 5 节）
│
├── hybrid_parse/                ← 【当前主流程】Hybrid 融合方案
│   ├── run_hybrid.py            ← 入口脚本
│   ├── pptx_extractor.py        ← Step 2 python-pptx 提取
│   ├── pdf_screenshot.py        ← Step 3 / 3.5 区域截图 + 超链接
│   ├── vlm_verifier.py          ← Step 4 VLM 校验
│   ├── merger.py                ← Step 5 融合输出
│   └── __init__.py
│
├── FIle_transfer/
│   └── convert_to_pdf.py        ← Step 1 PPT/Word → PDF（COM 自动化）
│
├── 02_source_documents/         ← 【输入】放入待解析的 PPTX（默认输入目录）
├── 03_converted_pdf/            ← PDF 转换中间产物
├── 08_hybrid_output/            ← 【输出】Hybrid 结果 (JSON + images/)
│
├── 09_temporary/                ← 原始素材暂存
│   ├── WH_ppt/                  ← 6 份原始 PPTX
│   └── WH_pdf/                  ← 6 份对应 PDF
│
└── explanation_file/            ← 方案设计文档（历史+说明）
    ├── ParsingMethods.md        ← 四种解析方法对比
    ├── 方案总结_One_Page解析.md
    └── ...
```

> **注意**：`02_source_documents/` 和 `03_converted_pdf/` 目前是空的，
> 实际素材（6 份 PPT/PDF）都在 `09_temporary/WH_ppt` 和 `09_temporary/WH_pdf`。
> 运行前需把 PPTX 放入 `02_source_documents/`，或直接把目录传给脚本（见第 4 节）。

---

## 4. 运行方式

### 4.1 安装依赖

```bash
pip install -r requirements.txt
```

依赖说明：

| 包 | 用途 |
|----|------|
| `python-pptx` | Step 2 读取 PPT 结构 |
| `pymupdf` | Step 3/3.5 PDF 截图与超链接提取 |
| `comtypes` | Step 1 COM 调 Office 转 PDF（Windows only） |
| `openai` / `httpx` / `python-dotenv` | Step 4 调用 Azure GPT-4o Vision |
| `tqdm` | 进度条 |

> Step 1 依赖 **Windows + Microsoft Office**（COM 自动化）；无 Office 时会自动回退 LibreOffice。

### 4.2 运行主流程

```bash
# 处理默认目录 02_source_documents/（输出到 08_hybrid_output/）
python hybrid_parse/run_hybrid.py

# 直接处理现有素材目录
python hybrid_parse/run_hybrid.py 09_temporary/WH_ppt

# 处理单个文件
python hybrid_parse/run_hybrid.py "path/to/report.pptx"

# 同时输出 Markdown
python hybrid_parse/run_hybrid.py 09_temporary/WH_ppt --md

# 跳过 VLM 校验（节省 API 费用 / 无密钥时）
python hybrid_parse/run_hybrid.py 09_temporary/WH_ppt --no-vlm

# PDF 已存在，跳过转换步骤
python hybrid_parse/run_hybrid.py report.pptx --skip-convert
```

> ⚠️ 因为使用了 `hybrid_parse.*` 绝对导入，**请在项目根目录运行**上述命令。

### 4.3 常用参数

| 参数 | 默认 | 说明 |
|------|------|------|
| `path` | `02_source_documents/` | PPTX 文件或目录 |
| `-o` / `--output` | `08_hybrid_output/` | 输出目录 |
| `--pdf-dir` | `03_converted_pdf/` | PDF 中间目录 |
| `--no-vlm` | 否 | 跳过 VLM 校验步骤 |
| `--skip-convert` | 否 | 跳过 PDF 转换（假设 PDF 已存在） |
| `--md` | 否 | 额外输出 Markdown |
| `-r` / `--recursive` | 否 | 递归搜索子目录 |

---

## 5. VLM 配置（Step 4）

VLM 校验通过 Azure OpenAI GPT-4o Vision 实现，需在项目根目录 `.env` 中配置：

```ini
LLM_BINDING_API_KEY=<你的 Azure OpenAI API Key>
LLM_BINDING_HOST=<你的 Azure OpenAI Endpoint, 如 https://xxx.openai.azure.com>
AZURE_OPENAI_DEPLOYMENT=gpt-4o
```

> - `.env` 含密钥，**不要提交到版本库**。
> - 公司网络代理下 `vlm_verifier.py` 已禁用 SSL 验证（`verify=False`）。
> - 无密钥或不想调用 API 时，加 `--no-vlm` 跳过 Step 4，其余步骤照常运行。

---

## 6. 输出格式

每份 PPT 输出目录：`08_hybrid_output/<文件名>/`

```
<文件名>/
├── <文件名>_hybrid.json      ← 核心结构化结果
├── <文件名>_hybrid.md        ← 可选 Markdown（加 --md 时）
└── images/
    ├── <文件名>_full_page.png        ← VLM 用的整页截图
    └── <文件名>_situation_images.png ← 图片区域截图
```

`<文件名>_hybrid.json` 关键字段：

```jsonc
{
  "title": "...",
  "author": "...",
  "date": "...",
  "metadata": { "line": "...", "area": "...", "problem_summary": "...",
                "status": "...", "category": "...", "direction": "..." },
  "situation_description": "...",   // 故障描述
  "actions": "...",                 // 对策
  "root_cause": "...",              // 根因
  "follow_up": "...",               // 跟进
  "images": [ ... ],                // 区域截图路径
  "hyperlinks": [ ... ],            // PDF 超链接
  "vlm_verification": {             // VLM 校验结果
    "verification_status": "...",
    "confidence": 0.72,
    "errors_found": [ ... ],
    "metadata_corrections": { ... }
  }
}
```

---

## 7. 历史遗留说明（非当前流程，仅作对比保留）

项目在演进过程中尝试过多套方案，代码与历史输出仍保留在仓库中，**不属于当前 Hybrid 主流程**：

| 目录 | 方案 | 状态 |
|------|------|------|
| `python-pptx_parse/onepage_extractor.py` | 纯 python-pptx（Hybrid Step 2 的前身） | 历史，输出在 `04_extracted/`（6 份） |
| `MinerU_parse/` | MinerU 解析（需服务器本地模型） | 历史，输出在 `05_MinerU_parsed/`、`06_MinerU_section_parsed/`（各 1 份样例）；脚本内路径硬编码到 `D:\FelixWang_work\...` |
| `VLM_parse/vlm_test.py` | 纯 VLM 提取试验 | 历史，输出在 `07_vlm_extracted/`（1 份样例） |
| `else/run_pipeline.py` + `else/DocParser/` | 旧版 RAGAnything/MinerU pipeline | 已被 Hybrid 取代；`00_dscm_knowledge/` 是其失败运行的残留（联网下载模型报错）；`else/hyperlink_extractor.py` 功能已并入 `pdf_screenshot.py` |
| `00_dscm_knowledge/` `01_dscm_rag_storage/` | RAGAnything 输出 / RAG 存储位 | 前者为失败残留，后者为空 |
| `shape_test.py`（根目录） | 一次性调试脚本 | 历史 |

> 四种方案的详细对比见 `explanation_file/ParsingMethods.md`。
> 各方案优缺点结论：python-pptx 提取最准但难保存图片标注；MinerU 效果好但为黑盒；
> VLM 文本好但无法保存图片；**Hybrid 融合三者，是当前采用的方案**。
