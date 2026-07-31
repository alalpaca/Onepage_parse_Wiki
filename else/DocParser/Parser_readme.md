# Document Parser Installation of RAGAnything

This project contains complete progress of parsing document with GPU for raganything.

## Prerequisites

* python：3.10-3.13
* torch：cuda version
* GPU: NVIDIA(memory>=8GB)

## Installation

### 1. RAGAnything

```bash
pip install raganything
```
2026.3.18: 1.2.9

### 2. MinerU GPU version

```bash
pip install -U "mineru[all]" -i https://mirrors.aliyun.com/pypi/simple 
```
2026.3.18：2.7.6

### 3. CUDA torch

To use mineru parser with vlm-* backend, you need to update torch (which have been installed automatically by raganything) to GPU version.

```bash
pip uninstall torch torchaudio torchvision
python -m pip install --index-url https://download.pytorch.org/whl/cu121 "torch==2.5.1+cu121" "torchvision==0.20.1+cu121" "torchaudio==2.5.1+cu121"
```

Tips: There's no specific requirement with torch version of official mineru, only if it could match with vllm. Any question, please read [vllm](https://docs.vllm.ai/en/latest/getting_started/quickstart.html )

### 4. pretrained-model setting
#### verification
1. Make sure you could open official website of [modelscope](www.modelscope.cn)
2. Enable windows Certificate store (requires Git to be installed)
```bash
python -m pip install -U pip setuptools wheel
python -m pip install -U python-certifi-win32
 
git config --global http.sslbackend schannel
git lfs install --system
```
If it was enabled previously, you need to reset it. Reset command:
```bash
pip config unset global.trusted-host
```
3. test
Expect response: 200

```bash
pip install requests
python -c "import requests; print(requests.get('https://pypi.org').status_code)"
```

#### download
* pipeline backend(CPU): PDF-Extract-Kit-1.0
* vlm-* backend(GPU): MinerU2.5-2509-1.2B

There are 3 ways to download: bash, python sdk and git

* bash：
```bash
pip install modelscope
modelscope download --model opendatalab/MinerU2.5-2509-1.2B
modelscope download --model OpenDataLab/PDF-Extract-Kit-1.0
```
* python sdk：
```bash
from modelscope import snapshot_download
model_dir = snapshot_download('opendatalab/MinerU2.5-2509-1.2B')
model_dir = snapshot_download('OpenDataLab/PDF-Extract-Kit-1.0')
```

If the above methods fail, you can also download via Git (requires Git to be installed):
```bash
git clone https://www.modelscope.cn/opendatalab/MinerU2.5-2509-1.2B.git
git clone https://www.modelscope.cn/OpenDataLab/PDF-Extract-Kit-1.0.git
```
#### file path
The model’s default download location is `C:\Users\<UserName>\.cache\modelscope\hub\models\OpenDataLab`，and a`mineru.json`configuration file will be generated in the`C:\Users\<UserName>`folder.

If it is not generated automatically, or if you want to change the model path, you can create/edit `mineru.json` in the`C:\Users\Your user name` folder.

The file path can be modified; both relative and absolute paths are supported. Example:
```json
    {
        "models-dir": {
            "pipeline": ".cache/modelscope/hub/models/OpenDataLab/PDF-Extract-Kit-1___0",
            "vlm": ".../.../MinerU2.5-2509-1.2B"
        }
    }
```

### 5. Parse Document
MinerU (RAGAnything version) support PDFs, Office documents (DOC/DOCX/PPT/PPTX/XLS/XLSX), and text files (TXT/MD).

* Office documents require LibreOffice installation, which is forbidden in Corning. So just convert them by Microsoft Office manually, lol.

**Usage example**:
```bash
python BatchDocParser.py path <Your Documents Path> -o <Your Output Path> -l ch -b vlm-auto-engine -d cuda --source local
```

#### Details
| Usage: mineru [OPTIONS] |                                                                                                                                                                                                                                                                                                                                                            |
|-------------------------|------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| Options:                |                                                                                                                                                                                                                                                                                                                                                            |
| --path PATH             | local filepath or directory. support pdf, png, jpg, jpeg files **[required]**                                                                                                                                                                                                                                                                              |
| --parser                | `[minueru\|docling]` the parser should be used                                                                                                                                                                                                                                                                                                             |
| -o, --output PATH       | output local directory **[required]**                                                                                                                                                                                                                                                                                                                      |
| -m, --method            | `[auto\|txt\|ocr]`the method for parsing pdf:<br> &emsp;  auto: Automatically determine the method based on the file type.<br>&emsp; txt: Use text extraction method.<br>&emsp; ocr: Use OCR method for image-based PDFs.<br>Without method specified, 'auto' will be used by default. <br>Adapted only for the case where the backend is set to 'pipeline'. |
| -b,  --backend          | `[pipeline\|vlm-http-client \|hybrid-http-client \|vlm-auto-engine \|hybrid-auto-engine]` the backend for parsing pdf. Without method specified, pipeline will be used by default.                                                                                                                                                                         |
| -l, --lang              | `[ch\|ch_server\|ch_lite\|en\|korean\|japan\|chinese_cht\|ta\|te\|ka\|th\|el\|latin\|arabic\|east_slavic\|cyrillic\|devanagari]`<br>Input the languages in the pdf (if known) to improve OCR accuracy.<br> Without languages specified, 'ch' will be used by default.<br>Adapted only for the case where the backend is set to "pipeline".                 |
| -u, --url TEXT          | When the backend is `vlm-http-client`, you need to specify the server_url, for example:`http://127.0.0.1:30000`                                                                                                                                                                                                                                            |
| -s, --start INTEGER     | The starting page for PDF parsing, beginning from 0.                                                                                                                                                                                                                                                                                                       |
| -e, --end INTEGER       | The ending page for PDF parsing, beginning from 0.                                                                                                                                                                                                                                                                                                         |
| -f, --formula BOOLEAN   | Enable formula parsing. Default is True.<br>Adapted only for the case where the backend is set to "pipeline".                                                                                                                                                                                                                                              |
| -t, --table BOOLEAN     | Enable table parsing. Default is True.<br>Adapted only for the case where the backend is set to "pipeline".                                                                                                                                                                                                                                                |
| -d, --device TEXT       | Device mode for model inference, e.g., "cpu", "cuda", "cuda:0", "npu", "npu:0","mps".<br> Adapted only for the case where the backend is set to "pipeline" and "vlm-transformers".                                                                                                                                                                         |
| --vram INTEGER          | Upper limit of GPU memory occupied by a single process.<br>Adapted only for the case where the backend is set to "pipeline".                                                                                                                                                                                                                               |
| --source                | `[huggingface\| modelscope\|local]` The source of the model repository. Default is 'huggingface'.                                                                                                                                                                                                                                                          | |

