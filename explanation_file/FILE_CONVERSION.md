# 文件格式预处理：Word/PPT → PDF 转换方案

本文档记录将 Word (.docx) 和 PowerPoint (.pptx) 转换为 PDF 的可行方案。

核心需求：**保留原始结构、格式和超链接**，不能转成图片拼接的 PDF。

---

## 方案对比

| 方案 | 格式保真 | 超链接保留 | 跨平台 | 需要Office | 备注 |
|------|---------|-----------|--------|-----------|------|
| COM 自动化 (comtypes/pywin32) | 完美 | 是 | 仅Windows | 是 | 推荐，等同手动另存为 |
| LibreOffice 命令行 | 高 | 是 | 跨平台 | 否 | 复杂排版偶有偏差 |
| Pandoc | 中等 | 是 | 跨平台 | 否 | PPT 支持有限 |

---

## 方案 1: COM 自动化（推荐）

通过 Python 调用本机 Office 执行"另存为 PDF"，转换效果与手动操作完全一致。

**安装**:

```bash
pip install comtypes
```

**Word → PDF**:

```python
import comtypes.client

def word_to_pdf(input_path: str, output_path: str):
    word = comtypes.client.CreateObject('Word.Application')
    word.Visible = False
    doc = word.Documents.Open(input_path)
    doc.SaveAs(output_path, FileFormat=17)  # 17 = wdFormatPDF
    doc.Close()
    word.Quit()
```

**PPT → PDF**:

```python
import comtypes.client

def ppt_to_pdf(input_path: str, output_path: str):
    ppt = comtypes.client.CreateObject('PowerPoint.Application')
    presentation = ppt.Presentations.Open(input_path, WithWindow=False)
    presentation.SaveAs(output_path, FileFormat=32)  # 32 = ppSaveAsPDF
    presentation.Close()
    ppt.Quit()
```

**优点**: 零损失，超链接/字体/图表/SmartArt 全部保留

**限制**: 仅 Windows，需安装 Microsoft Office

---

## 方案 2: LibreOffice 命令行

无需 Office，使用 LibreOffice 的 headless 模式转换。

**命令行**:

```bash
soffice --headless --convert-to pdf --outdir ./output "MyDoc.docx"
soffice --headless --convert-to pdf --outdir ./output "MySlides.pptx"
```

**Python 调用**:

```python
import subprocess

def convert_to_pdf(input_path: str, output_dir: str):
    subprocess.run([
        'soffice', '--headless', '--convert-to', 'pdf',
        '--outdir', output_dir, input_path
    ], check=True)
```

**优点**: 免费、跨平台、支持批量、超链接保留

**限制**: 需安装 LibreOffice (~500MB)，部分复杂 PPT 排版可能有偏差

---

## 方案 3: Pandoc

通用文档转换器，走中间表示（AST）进行格式转换。

```bash
pandoc input.docx -o output.pdf
```

**优点**: 跨平台、纯命令行、超链接保留

**限制**: PPT 读取能力有限、复杂排版会丢失、需额外安装 LaTeX 引擎（如 TeX Live）

---

## 当前选择

采用 **方案 1 (COM 自动化)**，已实现为 `convert_to_pdf.py` 脚本。

---

## 目录结构

```
项目根目录/
├── 02_source_documents/     ← 放入待转换的 Word/PPT 原始文件
├── 03_converted_pdf/        ← 转换后的 PDF 输出到这里
├── 00_dscm_knowledge/       ← BatchDocParser 解析输出
├── convert_to_pdf.py        ← 转换脚本
└── ...
```

---

## 使用方式

### 安装依赖

```bash
pip install comtypes
```

### 默认模式（推荐）

```bash
# 1. 将 Word/PPT 文件放入 02_source_documents/

# 2. 运行转换（无需任何参数）
python convert_to_pdf.py

# PDF 自动输出到 03_converted_pdf/
```

### 手动指定路径

```bash
# 转换单个文件
python convert_to_pdf.py "C:\path\to\file.docx"

# 指定输出目录
python convert_to_pdf.py input.pptx --output ./custom_output

# 转换某个目录（递归搜索子目录）
python convert_to_pdf.py ./some_folder --recursive
```

### 支持的格式

- Word: `.docx`, `.doc`, `.rtf`, `.odt`
- PPT: `.pptx`, `.ppt`

---

## 完整 Pipeline（从原始文件到 RAG）

```bash
# Step 1: Word/PPT → PDF
python convert_to_pdf.py

# Step 2: PDF → 结构化解析
python DocParser/BatchDocParser.py 03_converted_pdf --output 00_dscm_knowledge --parser mineru

# Step 3: 解析结果 → RAG 入库
python InsertFile2RAG.py
```

---

## 备选方案

后续如需部署到 Linux/无 Office 环境，可切换为 **方案 2 (LibreOffice)**。
