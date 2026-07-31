# One Page 解析方案总结

## 项目目标

将 DSCM 部门固定格式的 One Page Issue Report (PPT) 自动解析为结构化数据，后续用于构建 Wiki 知识库。

---

## 方案选择

经过评估，采用 **python-pptx 直接解析方案**：

| 维度 | 说明 |
|------|------|
| 方法 | 直接读取 PPT 文件的 XML 结构，利用模板固定的 shape 布局提取内容 |
| 优点 | 不依赖 GPU/模型/网络/Office，速度极快（秒级），跨平台 |
| 局限 | 依赖模板格式固定；模板改版时需调整提取规则 |

### 为什么不用 MinerU/OCR 方案？
- MinerU 需要下载预训练模型（2-3GB），且有 GPU/网络依赖
- One Page 模板格式高度固定，规则提取已足够精确
- python-pptx 方案运行 5 个文件仅需 < 1 秒

---

## One Page 模板结构

每份 PPT 固定 4 页（少数为 3 页精简版）：

| 页码 | 内容 | 提取价值 |
|------|------|---------|
| Page 1 | 标题页（报告名称、作者、日期） | 提取标题/作者/日期 |
| Page 2 | Information Security 声明 | 跳过 |
| **Page 3** | **核心内容页** | **主要提取对象** |
| Page 4 | 结束页（空白） | 跳过 |

### 核心内容页（Page 3）包含 5 大块：

```
┌──────────────────────────────────────────────────────────────────┐
│  Summary Table (2x6)                                             │
│  线别 | 区域 | 问题简述 | Status | 分类 | 改善方向               │
├────────────────────────────┬─────────────────────────────────────┤
│  Situation Description     │  Actions                            │
│  问题描述                   │  处理步骤                           │
│  （时间/现象/初始症状）      │  （逐步排查和维修过程）             │
│                            │                                     │
│  [设备照片 1] [设备照片 2]  │                                     │
├────────────────────────────┼─────────────────────────────────────┤
│  Hypothesis/               │  Follow up                          │
│  Root Cause Analysis       │  后续跟进                           │
│  根因分析                   │  （永久对策/责任人/截止日期）       │
└────────────────────────────┴─────────────────────────────────────┘
```

---

## 提取流程

```
One Page PPT
    │
    ├─ 1. 读取标题页 → 标题、作者、日期
    │
    ├─ 2. 定位主内容页（layout = "Blue Four Content"）
    │
    ├─ 3. 提取 Summary Table → 线别、区域、问题简述、状态、分类
    │
    ├─ 4. 按关键词前缀提取 4 个文本块：
    │      • "Situation Description:" → 问题描述
    │      • "Actions:"              → 处理步骤
    │      • "Hypothesis /Root cause analysis:" → 根因
    │      • "Follow up:"            → 后续跟进
    │
    └─ 5. 导出图片 → images/ 目录
```

---

## 输出格式

每个 PPT 输出一个 JSON 文件 + 图片目录：

```
04_extracted/
└── <文件名>/
    ├── <文件名>.json      ← 结构化数据
    └── images/
        ├── xxx_img_00.png  ← 设备照片
        └── xxx_img_01.png
```

### JSON 结构：

```json
{
    "source_file": "CG Stage2 EP24 Wheel Over Current Alarm Issue Report.pptx",
    "title": "One Page_WH203_CG Stage2 EP24 Wheel Over Current Alarm Issue Report",
    "author": "叶改",
    "date": "2021/7/10",
    "metadata": {
        "line": "WH203",
        "area": "CBW",
        "problem_summary": "WH203 CG Stage2 EP24 Wheel Over Current Alarm...",
        "status": "Close",
        "category": "DT / Loss",
        "direction": "Permanent"
    },
    "situation_description": "正常跑线时CG站HMI报警EP24 Wheel Over Current...",
    "actions": "1. 检查CUT站切割尺寸无异常... 2. LTT后进入设备...",
    "root_cause": "怀疑EP24电机异常",
    "follow_up": "利用OPM时间更换电机——谢欣欣",
    "images": [
        {"filename": "xxx_img_00.png", "path": "images/xxx_img_00.png"}
    ]
}
```

---

## 使用方式

```bash
# 解析整个目录
python onepage_extractor.py 02_source_documents/

# 解析单个文件
python onepage_extractor.py "某个文件.pptx"

# 指定输出目录
python onepage_extractor.py 02_source_documents/ --output 04_extracted
```

---

## 验证结果

已在 5 个样例文件上验证通过：

| 文件 | 线别 | 区域 | 状态 | 图片 |
|------|------|------|------|------|
| CG Stage2 EP24 Wheel Over Current Alarm | WH203 | CBW | Close | 2 张 |
| CG ULDCV电机传动皮带断裂 | WH202 | CG STA#1 ULD_CV | Close | 3 张 |
| CUT2 Y4 probe sensor 报警 | WH202 | CUT | Close | 2 张 |
| L203 CG STA#2 R24沟槽冷却水水管接头脱落 | L203 | CG | Close | 4 张 |
| WH201 CG STA 2 报警 T23 T24Error Detect | WH201 | CG | Open | 3 张 |

---

## 后续计划

1. **JSON → Wiki 页面渲染**：将结构化 JSON 转为 Markdown/HTML Wiki 格式
2. **作者/日期提取优化**：部分文件的作者名解析有偏差，需调整正则逻辑
3. **批量处理集成**：接入现有 `run_pipeline.py` 管线
4. **模板兼容性**：收集更多样例验证，确认是否有其他模板变体需要适配

---

## 依赖

仅需一个第三方包：

```
python-pptx
```

无 GPU、无模型下载、无网络、无 Office 安装依赖。
