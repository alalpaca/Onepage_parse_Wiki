# One Page 知识库管理系统 — 设计方案

> 文档创建日期：2026-06-25  
> 用途：组内讨论参考，确定后续知识库建设方向  
> 前置条件：hybrid pipeline 已能将 One Page PPT 解析为结构化 JSON + Markdown

---

## 一、背景与目标

### 现状

- hybrid pipeline 已能将 One Page PPT 可靠解析为：
  - **结构化 JSON**：含 title、author、date、metadata（line/area/status/category）、四个核心 section（situation_description、actions、root_cause、follow_up）、images、hyperlinks、VLM 验证结果
  - **Markdown 文件**：可读性好，适合 Wiki 页面展示
- 目前积累约 **几百份** One Page 文件，后续持续增长
- 另有一套独立的 **RAG 方案**在并行推进

### 目标

1. 将所有 One Page 解析结果统一管理，构建可查询的**设备故障知识库**
2. 支持**跨部门**用户通过自然语言查询故障历史、处理经验
3. 设计为**可被上层 Agent 系统调用的子模块**（Tool 接口），未来集成到更大的智能系统中
4. 不依赖 RAG（向量检索），采用结构化存储 + 全文搜索 + LLM 意图解析的方案

---

## 二、方案概述

提出两个递进式方案，方案 3 以方案 2 为基础：

| 方案 | 定位 | 核心能力 |
|------|------|---------|
| **方案 2：结构化知识库 + 多维检索** | 底层存储与查询引擎 | 结构化存储、多维筛选、全文搜索、LLM 意图解析 |
| **方案 3：Agent 工作流** | 上层智能管理 | 自动入库、智能检索、分析洞察、标准 Tool 接口 |

关系：
```
方案 3 (Agent 工作流)
  └── 调用 方案 2 (结构化知识库) 作为底层存储和查询引擎
```

---

## 三、方案 2：结构化知识库 + 多维检索

### 3.1 核心思想

不依赖向量相似度（RAG），而是把已有的**结构化 JSON 字段**当作数据库来管理，用 LLM 做**查询意图解析**和**答案生成**。

### 3.2 数据模型设计

```
┌─────────────────────────────────────────────────────────────────┐
│                     知识库记录 (每份 One Page = 一条)              │
├─────────────────────────────────────────────────────────────────┤
│ id           │ 唯一标识 (文件名 hash)                            │
│ source_file  │ 原始 PPT 文件名                                   │
│ title        │ 标题                                              │
│ author       │ 作者                                              │
│ date         │ 日期 (索引字段)                                   │
│ line         │ 产线 WH202/L202/... (索引字段)                    │
│ area         │ 区域 CUT/CG/... (索引字段)                        │
│ status       │ Close/Open (索引字段)                             │
│ category     │ DT/Loss/... (索引字段)                            │
│ direction    │ 方向                                              │
│ ─────────────┼───────────────────────────────────────────────── │
│ situation    │ 问题描述 (全文，用于全文搜索)                       │
│ actions      │ 处理措施 (全文)                                    │
│ root_cause   │ 根因分析 (全文)                                    │
│ follow_up    │ 后续跟进 (全文)                                    │
│ ─────────────┼───────────────────────────────────────────────── │
│ images       │ 图片路径列表                                       │
│ image_desc   │ VLM 图片描述 (可搜索)                              │
│ md_path      │ 对应 Markdown 文件路径                             │
│ tags         │ LLM 自动打标 (关键词/设备名/故障类型)               │
└─────────────────────────────────────────────────────────────────┘
```

### 3.3 多维检索机制

```
用户查询 → LLM 意图解析 → 生成结构化查询 → 数据库执行 → LLM 汇总答案
```

**检索维度**：
```
├── 按产线 (line: WH202, L202, ...)
├── 按区域 (area: CUT, CG, ...)
├── 按故障类别 (category: DT/Loss, ...)
├── 按状态 (status: Close/Open)
├── 按时间 (date)
├── 按设备/部件标签 (tags)
└── 按关键词 (全文搜索 situation/actions/root_cause/follow_up)
```

**具体流程示例**：

```python
# 1. 用户输入自然语言
query = "WH202产线去年真空相关的故障都有哪些？最后都解决了吗？"

# 2. LLM 解析为结构化查询条件 (Function Calling / Tool Use)
parsed = {
    "filters": {
        "line": "WH202",
        "date_range": ["2025-01-01", "2025-12-31"],
    },
    "keyword_search": "真空",
    "search_fields": ["situation", "actions", "root_cause", "follow_up"],
    "need_status_summary": True
}

# 3. 数据库查询 (SQL / 结构化过滤)
results = db.query(
    WHERE line='WH202' 
    AND date BETWEEN '2025-01-01' AND '2025-12-31'
    AND (situation LIKE '%真空%' OR root_cause LIKE '%真空%' OR actions LIKE '%真空%')
)

# 4. LLM 基于检索结果生成答案
answer = llm.generate(
    context=results,
    instruction="根据以下故障记录，回答用户问题，列出所有相关故障并说明是否已关闭"
)
```

### 3.4 查询意图分类

| 意图类型 | 用户查询示例 | 处理策略 |
|---------|-------------|---------|
| 精确查找 | "L202 5月18号的那个真空报警" | 结构化过滤，精确匹配 |
| 范围筛选 | "WH202今年所有未关闭的问题" | 结构化过滤 + 列表返回 |
| 语义搜索 | "有没有类似皮带老化断裂的案例" | 关键词全文搜索 + 标签匹配 |
| 统计分析 | "哪条产线故障最多" | 聚合查询 (GROUP BY + COUNT) |
| 经验求助 | "真空漏气一般怎么处理" | 搜索相关 actions 字段，LLM 汇总处理方案 |

### 3.5 LLM 自动打标（入库增强）

入库时让 LLM 额外提取标签，增强后续检索能力：

```python
# 入库时自动调用 LLM 打标
tags = llm.extract_tags(document)
# 输出示例：
{
    "equipment": ["OUT Table", "真空主气管", "弯头"],
    "fault_type": ["漏气", "部件老化", "疲劳断裂"],
    "repair_method": ["更换金属弯头"],
    "keywords": ["真空报警", "塑料弯头", "气管脱落"]
}
```

这些标签存入数据库后，支持更精细的过滤和聚合统计。

### 3.6 存储方案选择

| 方案 | 适用场景 | 优势 | 劣势 |
|------|---------|------|------|
| **SQLite + FTS5** | 几百到几千条，单机部署 | 零依赖、全文搜索内置、Python 内置支持 | 不支持并发写入 |
| **PostgreSQL** | 需要多人并发访问 | 成熟、FTS 强、JSON 字段支持好 | 需要部署数据库服务 |
| **MongoDB** | JSON 文档天然适配 | Schema 灵活，后续字段变更方便 | 全文搜索不如 PG |

**建议**：起步用 **SQLite + FTS5**（零部署成本），确认部署环境后可迁移到 PostgreSQL。

### 3.7 全文搜索的关键技巧

1. **中文分词**：使用 `jieba` 分词后存入 FTS 表，支持中文全文搜索
2. **多字段加权**：root_cause 和 situation 权重高于 follow_up
3. **标签匹配**：LLM 打的标签相当于"人工索引"，精确度远高于向量相似度
4. **组合查询**：结构化筛选缩小范围 + 全文搜索精确命中

---

## 四、方案 3：Agent 工作流（自动化管理）

### 4.1 核心思想

不只是"被动查询"，而是让 LLM Agent **主动管理**整个知识库的生命周期，并且设计为可被上层 Agent 调用的**子系统**。

### 4.2 整体架构

```
┌────────────────────────────────────────────────────────────────────┐
│                    上层 Agent 系统 (未来)                            │
│              通过 Tool/Function Call 调用下方子系统                   │
└────────────────────────┬───────────────────────────────────────────┘
                         │ 标准化 Tool 接口
                         ▼
┌────────────────────────────────────────────────────────────────────┐
│              One Page 知识管理 Agent 子系统                          │
├────────────────────────────────────────────────────────────────────┤
│                                                                    │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────────────┐     │
│  │ Ingestion    │  │ Retrieval    │  │ Analysis             │     │
│  │ (入库模块)    │  │ (检索模块)    │  │ (分析模块)            │     │
│  ├──────────────┤  ├──────────────┤  ├──────────────────────┤     │
│  │• 文件监控     │  │• 意图解析     │  │• 故障趋势统计         │     │
│  │• Pipeline调用 │  │• 结构化查询   │  │• 相似问题聚类         │     │
│  │• 自动分类打标 │  │• 全文搜索     │  │• 关联分析             │     │
│  │• 去重/关联检测│  │• 结果排序     │  │• 知识图谱(可选)       │     │
│  │• 质量校验     │  │• 答案生成     │  │• 报告生成             │     │
│  └──────────────┘  └──────────────┘  └──────────────────────┘     │
│                                                                    │
│  ┌────────────────────────────────────────────────────────────┐    │
│  │                 结构化知识库 (方案2)                          │    │
│  │          SQLite/PostgreSQL + 文件系统 (MD+图片)              │    │
│  └────────────────────────────────────────────────────────────┘    │
└────────────────────────────────────────────────────────────────────┘
```

### 4.3 Tool 接口定义（关键设计）

既然最终要接入更大的 Agent 系统，最重要的设计决策是把知识库操作定义为**标准化的 Tool**：

```python
tools = [
    {
        "name": "onepage_search",
        "description": "在设备故障知识库中搜索相关记录。支持按产线、区域、时间、状态筛选，也支持关键词搜索。",
        "parameters": {
            "query": "自然语言查询描述",
            "filters": {
                "line": "产线编号 (可选)",
                "area": "区域 (可选)",
                "status": "Open/Close (可选)",
                "date_from": "起始日期 (可选)",
                "date_to": "截止日期 (可选)",
                "category": "故障类别 (可选)"
            },
            "keywords": "关键词列表 (可选)",
            "limit": "返回数量上限"
        }
    },
    {
        "name": "onepage_ingest",
        "description": "将新的 One Page PPT 文件解析并存入知识库",
        "parameters": {
            "file_path": "PPT 文件路径",
            "auto_tag": "是否自动打标签 (默认 True)"
        }
    },
    {
        "name": "onepage_stats",
        "description": "统计分析知识库中的故障数据",
        "parameters": {
            "dimension": "统计维度: line/area/category/time",
            "date_range": "时间范围 (可选)",
            "group_by": "分组字段"
        }
    },
    {
        "name": "onepage_get_detail",
        "description": "获取某条故障记录的完整详情（含图片描述、处理措施等）",
        "parameters": {
            "record_id": "记录ID"
        }
    },
    {
        "name": "onepage_find_similar",
        "description": "查找与给定故障描述相似的历史案例",
        "parameters": {
            "description": "故障现象描述",
            "top_k": "返回数量"
        }
    }
]
```

这样上层 Agent 无需了解知识库内部实现，直接通过标准 Tool 接口调用即可。

### 4.4 模块 1：Ingestion（入库）

**流程**：
```
新PPT文件 → 检测 → Pipeline解析 → 质量校验 → 自动打标 → 去重检查 → 入库
                                       ↓
                                  发现问题则标记待人工审核
```

**核心代码设计**：

```python
class IngestionAgent:
    def ingest(self, pptx_path: str) -> IngestResult:
        # 1. 调用 hybrid pipeline 解析
        parsed = hybrid_pipeline.run(pptx_path)
        
        # 2. LLM 自动打标
        tags = self.llm_tagger.extract(parsed)
        
        # 3. 去重检查
        duplicates = self.db.find_similar(
            title=parsed["title"],
            line=parsed["metadata"]["line"],
            date=parsed["date"]
        )
        if duplicates:
            return IngestResult(status="duplicate_detected", similar=duplicates)
        
        # 4. 入库
        record_id = self.db.insert(parsed, tags)
        
        # 5. 关联历史记录
        related = self.find_related_issues(parsed)
        if related:
            self.db.add_relations(record_id, related)
        
        return IngestResult(status="success", id=record_id, related=related)
```

**关键能力**：
- **文件监控**：Watchdog 监控指定目录，新文件自动触发
- **去重检测**：基于 title + date + line 判断是否已存在（同一事件多版本时保留最新）
- **关联检测**：入库时 LLM 判断是否与已有记录描述相同/相似的设备问题，自动建立关联
- **质量校验**：检查必填字段是否完整，VLM confidence 过低时标记待审核

### 4.5 模块 2：Retrieval（检索）

**流程**：
```
用户查询 → 意图分类 → 路由到不同查询策略 → 执行 → 排序 → LLM 生成答案
```

**核心代码设计**：

```python
class RetrievalAgent:
    def search(self, user_query: str, filters: dict = None) -> SearchResult:
        # 1. LLM 解析查询意图
        intent = self.llm.parse_intent(user_query)
        # intent = {"type": "range_filter", "structured": {...}, "keywords": [...]}
        
        # 2. 根据意图执行查询
        if intent.type == "exact_match":
            results = self.db.exact_query(intent.structured)
        elif intent.type == "range_filter":
            results = self.db.filter_query(intent.structured)
        elif intent.type == "semantic_search":
            results = self.db.fulltext_search(
                keywords=intent.keywords,
                fields=intent.search_fields
            )
        elif intent.type == "statistics":
            results = self.db.aggregate(intent.dimension, intent.group_by)
        
        # 3. LLM 生成答案
        answer = self.llm.generate_answer(
            query=user_query,
            context=results,
            format="structured"  # 返回结构化答案，方便上层Agent处理
        )
        
        return SearchResult(answer=answer, sources=results, intent=intent)
```

### 4.6 模块 3：Analysis（分析，进阶）

```python
class AnalysisAgent:
    def trend_report(self, line: str, period: str) -> Report:
        """某产线的故障趋势分析"""
        records = self.db.query(line=line, date_range=period)
        # LLM 分析趋势：故障频率变化、高频区域、重复问题
        return self.llm.analyze_trends(records)
    
    def find_recurring_issues(self, threshold: int = 3) -> list:
        """发现反复出现的同类问题（同设备/同故障模式）"""
        all_records = self.db.query_all()
        # LLM 基于 tags + root_cause 聚类
        clusters = self.llm.cluster_issues(all_records)
        return [c for c in clusters if c.count >= threshold]
    
    def suggest_preventive_actions(self, new_record: dict) -> list:
        """新问题入库时，基于历史经验建议预防措施"""
        similar = self.db.find_by_tags(new_record["tags"])
        return self.llm.suggest_actions(new_record, similar)
```

**分析能力举例**：
- **故障趋势**：某产线近半年故障频率是否上升？高频区域是哪里？
- **重复问题发现**：同一设备/同一故障模式反复出现 ≥ 3 次，自动提醒
- **预防建议**：新入库问题与历史相似案例匹配，建议参考哪些处理经验

---

## 五、实施路径（分阶段）

```
Phase 1: 方案2 核心 (预计 1-2 周)
├── 设计数据库 Schema（SQLite + FTS5）
├── 批量导入脚本（将现有几百份 JSON 导入数据库）
├── 实现基本查询接口（结构化筛选 + 全文搜索）
├── 中文分词处理（jieba）
└── 验证查询效果

Phase 2: 方案3 - 检索 Agent (预计 1-2 周)
├── LLM 意图解析（将自然语言转为查询条件）
├── 答案生成（基于查询结果生成结构化回答）
├── 定义 Tool 接口规范（为上层 Agent 对接做准备）
└── 简单 CLI / Streamlit 界面验证

Phase 3: 方案3 - 入库 Agent (预计 1 周)
├── 自动入库 pipeline（文件监控 + 解析 + 打标 + 入库）
├── 去重和关联检测
└── 质量校验流程

Phase 4: 方案3 - 分析 Agent + 上层对接 (预计 2 周)
├── 统计分析功能
├── 相似问题聚类
├── 与上层 Agent 系统集成（标准 Tool 接口）
└── (可选) Confluence / 企业 Wiki 自动发布
```

---

## 六、技术栈总结

| 组件 | 选型 | 说明 |
|------|------|------|
| 主语言 | Python 3.10+ | 与现有 pipeline 一致 |
| 结构化存储 | SQLite → PostgreSQL | 起步零依赖，后续可迁移 |
| 全文搜索 | SQLite FTS5 + jieba | 中文分词支持 |
| LLM | Azure GPT-4o | 已有资源，用于意图解析/打标/答案生成 |
| 文件监控 | Watchdog | 自动检测新 PPT 文件 |
| 前端 (PoC) | Streamlit / Gradio | 快速验证用，非生产 |
| 接口规范 | OpenAI Tool/Function Calling 格式 | 标准化，便于上层 Agent 调用 |

---

## 七、与 RAG 方案的对比分析

### 7.1 为什么本项目不适合 RAG

| 维度 | RAG（向量检索） | 本方案（结构化 + 全文搜索） |
|------|----------------|---------------------------|
| **数据特点** | 适合非结构化长文档（论文、手册） | 我们的数据**高度结构化**，字段明确、模板固定 |
| **查询精确性** | embedding 相似度 ≠ 正确答案，容易返回"看起来像但无关"的结果 | 结构化筛选精确命中，line=WH202 就是 WH202 |
| **可解释性** | 不清楚为何返回某段文本 | 查询条件完全透明，可追溯 |
| **结构化查询** | 不擅长"WH202 + 今年 + 未关闭"这类多条件组合 | SQL WHERE 条件天然支持任意组合 |
| **统计分析** | 无法做 COUNT/GROUP BY 等聚合操作 | 数据库原生支持 |
| **维护成本** | 需要维护向量数据库、定期重建索引、处理 embedding 漂移 | SQLite 几乎零维护 |

### 7.2 RAG 的问题在本场景中的具体表现

**问题 1：语义歧义导致错误召回**
```
用户问："WH202 的真空报警"
RAG 可能返回：WH203 的一个提到"真空"的无关文档（因为 embedding 相似）
本方案：WHERE line='WH202' AND situation LIKE '%真空报警%'  → 精确命中
```

**问题 2：无法处理精确筛选**
```
用户问："所有未关闭的问题"
RAG：无法理解 status='Open' 这个结构化条件，只能模糊匹配
本方案：WHERE status='Open'  → 精确返回
```

**问题 3：无法做统计分析**
```
用户问："CG区域今年故障数量比去年多了多少？"
RAG：完全无法回答这类聚合问题
本方案：SELECT COUNT(*) ... GROUP BY year WHERE area='CG'  → 直接计算
```

**问题 4：Chunk 切分破坏文档完整性**
```
RAG 需要将文档切片(chunk)后存储，而一份 One Page 的四个 section 有内在逻辑关系：
- situation 描述问题
- actions 是针对 situation 的措施
- root_cause 解释 situation 的原因
- follow_up 是后续跟进

切片后这些关联关系丢失，返回的 chunk 可能只有 actions 没有 situation，答案不完整。
本方案保留完整记录，查询时一次返回一条完整的故障报告。
```

### 7.3 本方案相较 RAG 的核心优势

| 优势 | 说明 |
|------|------|
| **精确性** | 结构化字段精确匹配，不会出现"语义相似但实际无关"的噪声结果 |
| **完整性** | 返回完整记录（situation + actions + root_cause + follow_up），不会因 chunk 切分丢失上下文 |
| **可组合** | 支持任意条件组合：产线 + 时间 + 区域 + 状态 + 关键词 |
| **可统计** | 原生支持聚合分析（趋势、频率、分布等），RAG 完全做不到 |
| **可解释** | 每次查询的筛选条件、命中原因完全透明，可审计 |
| **低成本** | 无需 embedding 计算、无需向量数据库、无需 GPU 推理 |
| **低延迟** | SQL 查询毫秒级返回，RAG 需要 embedding + 向量搜索 + rerank |
| **易维护** | SQLite 单文件数据库，备份/迁移简单；无需处理 embedding 模型升级后的重建 |
| **确定性** | 同样的查询条件永远返回相同结果，不受 embedding 模型版本影响 |

### 7.4 什么时候仍可能需要语义搜索

| 场景 | 说明 | 应对方式 |
|------|------|---------|
| 用户用不同说法描述同一故障 | "管子断了" vs "气管脱落" | LLM 打标时统一术语；意图解析时 LLM 扩展同义词 |
| 模糊联想查询 | "跟那个什么弯头有关的问题" | LLM 意图解析 + 标签模糊匹配 |
| 跨文档关联 | "和去年那个类似的问题" | Analysis Agent 的相似问题聚类功能 |

对这些场景，我们通过 **LLM 意图解析**（理解用户模糊表达）+ **标签系统**（统一术语索引）来解决，而非引入向量检索。LLM 本身的语言理解能力可以弥补全文搜索在"同义词/模糊表达"方面的不足。

### 7.5 总结对比表

```
                    RAG 方案                    本方案
                    ────────                    ──────
精确筛选能力         ✗ 弱                       ✓ 强 (SQL)
统计分析能力         ✗ 无                       ✓ 强 (聚合查询)
结果可解释性         ✗ 黑盒                     ✓ 透明
文档完整性           ✗ chunk切分丢失上下文       ✓ 完整记录返回
模糊语义理解         ✓ 强 (embedding)           ○ 中 (LLM意图解析+标签)
部署复杂度           ✗ 向量库+embedding服务      ✓ SQLite 零依赖
维护成本             ✗ 模型升级需重建索引        ✓ 几乎零维护
查询延迟             ○ 中 (embedding+搜索)      ✓ 低 (SQL毫秒级)
与Agent集成          ○ 需要封装                 ✓ 原生Tool接口设计
适合数据类型         非结构化长文档              结构化模板文档 ← 我们的场景
```

---

## 八、开放问题（待讨论）

1. **部署环境**：本地 PC / 内网服务器 / 云服务？影响数据库选型和并发能力
2. **Confluence 集成**：如果公司有 Confluence，是否优先对接其 API 自动发布 Wiki 页面？
3. **权限管理**：不同产线/部门的数据是否需要隔离？
4. **上层 Agent 接口规范**：大 Agent 系统采用什么框架（LangChain / AutoGen / 自研）？影响 Tool 定义格式
5. **数据增量策略**：新 PPT 是定期批量导入还是实时监控触发？
6. **图片管理**：图片文件存本地文件系统还是对象存储？是否需要图片内容检索？

---

## 九、附录：示例查询场景

| 用户输入 | 系统处理 | 返回内容 |
|---------|---------|---------|
| "WH202最近半年的真空相关故障" | 结构化筛选(line+date) + 全文搜索("真空") | 故障列表 + 状态汇总 |
| "皮带断裂的根因通常是什么" | 全文搜索 root_cause 字段 + 标签(fault_type=断裂) | 历史根因汇总分析 |
| "CG区域还有哪些未关闭的问题" | WHERE area='CG' AND status='Open' | 未关闭问题列表 |
| "上个月哪条线故障最多" | 聚合查询 GROUP BY line, 上月时间范围 | 排名 + 数量 |
| "这个新报警之前有没有类似的" | LLM 提取关键词 + 标签匹配 + 全文搜索 | 相似历史案例 |
| "L202 OUT Table 弯头问题的详细处理过程" | 精确匹配(line + 关键词) | 完整记录详情 |
