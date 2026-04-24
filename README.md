# 财务模型知识图谱系统

Financial Knowledge Graph System for Excel-based Financial Models

## 架构概述

```
┌─────────────────────────────────────────────────────────────┐
│  双层节点模型                                                │
│  ┌─────────────────┐         ┌─────────────────┐           │
│  │  业务概念层      │◄────────►│   Cell节点层     │           │
│  │  (Concept)      │ SEMANTIC │    (Cell)       │           │
│  │  - 动态总投资    │─────────►│  - 精确位置/值   │           │
│  │  - 建设期利息    │  _PART   │  - 原始公式      │           │
│  │  - 净利润       │          │  - 时间序列值    │           │
│  └─────────────────┘          └─────────────────┘           │
│           │                            │                    │
│           └──────────┬─────────────────┘                    │
│                      │                                       │
│         ┌────────────┴────────────┐                        │
│         ▼                         ▼                        │
│    ┌─────────┐               ┌─────────┐                   │
│    │  Neo4j  │◄─────────────►│  Excel  │                   │
│    │  图数据库 │  DEPENDS_ON   │  计算引擎│                   │
│    └─────────┘               └─────────┘                   │
└─────────────────────────────────────────────────────────────┘
```

## 项目结构

```
financial_kg_system/
├── api/                         # FastAPI 接口层
│   ├── routes/
│   │   ├── upload.py
│   │   ├── graph.py
│   │   ├── calculation.py
│   │   └── chat.py
│   ├── main.py                  # FastAPI 入口
│   └── dependencies.py
├── core/                        # 核心业务逻辑
│   ├── excel_parser.py          # Excel解析 + Cell提取
│   ├── formula_parser.py        # 公式解析（全引用类型）
│   ├── concept_aggregator.py    # 启发式业务概念聚合 ✓
│   ├── excel_engine.py          # xlwings计算引擎 ✓
│   ├── change_propagation.py    # 变更传播分析 ✓
│   └── consistency_checker.py   # Excel↔图谱校验 ✓
├── models/                      # Pydantic数据模型
│   └── __init__.py              # Cell/Concept/Formula/FinancialModel
├── services/                    # 服务层
│   ├── neo4j_service.py         # Neo4j数据库操作
│   ├── llm_service.py           # Claude API服务 ✓
│   └── rag_service.py           # RAG问答服务 ✓
├── db/
│   └── neo4j_schema.cypher      # 图数据库Schema
├── frontend/                    # Streamlit前端
│   ├── app.py                   # 主应用界面 ✓
│   └── components/
│       └── d3_graph.html          # D3可视化组件 ✓
├── tests/
│   └── test_formula_parser.py   # 测试套件 ✓
├── config.py                    # 配置管理
├── main.py                      # 主集成模块 ✓
├── requirements.txt             # 依赖清单
└── README.md                    # 本文档
```

## 核心特性

### 1. 公式解析 - 支持所有Excel引用类型

| 引用类型 | 示例 | 支持状态 |
|:---|:---|:---:|
| 完全绝对引用 | `$I$250` | ✓ |
| 绝对列相对行 | `$I250` | ✓ |
| 相对列绝对行 | `I$250` | ✓ |
| 完全相对引用 | `I250` | ✓ |
| 跨sheet引用 | `参数输入表!$I$250` | ✓ |
| 跨sheet范围 | `参数输入表!$I$250:$I$260` | ✓ |
| 带空格的sheet名 | `'Sheet Name'!A1` | ✓ |

### 2. 双层聚合 - 保持业务语义

```python
# Row 7 in "表1-资金筹措及还本付息表":
# B7="动态总投资(自主)", C7=973381.77, D7="万元", E7:BE7=时间序列

# 启发式规则自动聚合成:
Concept {
  name: "动态总投资（自主投资）",
  category: "资金筹措",
  unit: "万元",
  total_value: 973381.77,
  time_series: True
}
```

### 3. 重算机制 - Excel引擎嵌入

```python
# 修改参数触发重算
with xlwings.Book("模型.xlsx") as wb:
    wb.sheets[sheet].range(address).value = new_value
    wb.calculate()  # Excel自动重算所有依赖
    affected = detect_changed_values(wb)
```

## 快速开始

### 1. 安装依赖

```bash
cd financial_kg_system
pip install -r requirements.txt
```

### 2. 启动Neo4j

```bash
# Docker方式
docker run -d \
  --name neo4j-financial \
  -p 7474:7474 -p 7687:7687 \
  -e NEO4J_AUTH=neo4j/password \
  neo4j:5-community
```

### 3. 测试公式解析器

```bash
python demo_formula_parser.py
```

### 4. 初始化数据库Schema

```python
from services.neo4j_service import Neo4jService

neo4j = Neo4jService().connect()
neo4j.init_schema()
```

### 5. 使用主集成模块

```python
from main import FinancialKGSystem

# 完整工作流
with FinancialKGSystem() as system:
    # 1. 处理Excel
    model = system.process_excel(
        "模型.xlsx",
        model_name="抽水蓄能v15",
        extract_concepts=True,
        use_llm=True
    )
    print(f"Model ID: {model.id}")

    # 2. 修改参数并分析影响
    result = system.modify_parameter(
        file_path="模型.xlsx",
        model_id=model.id,
        cell_id="参数输入表_4_D",
        new_value=6  # 建设期改为6年
    )
    print(f"Affected cells: {result['changed_cells']}")

    # 3. 检查一致性
    report = system.check_consistency("模型.xlsx", model.id)
    print(f"Consistency: {report.consistency_percentage:.1f}%")

    # 4. 问答
    answer = system.answer_question(
        "2030年动态总投资是多少？",
        model_id=model.id
    )
    print(answer)
```

### 6. CLI命令行

```bash
# 解析Excel文件
python main.py parse --file 模型.xlsx

# 列出所有模型
python main.py list

# 删除模型
python main.py delete --model-id abc123

# 运行测试
python tests/test_formula_parser.py
```

## 数据模型

### Cell节点属性

```cypher
(:Cell {
  id: "参数输入表_4_D",           // sheet_row_col
  sheet: "参数输入表",
  row: 4,
  col: "D",
  value: "建设期",
  formula_raw: null,              // 原始公式
  type: "value",                  // label/value/unit/time_value
  row_category: "工程计划",
  time_period: null,              // 2023/2024/...
  confidence: 1.0                 // 识别置信度
})
```

### Concept节点属性

```cypher
(:Concept {
  id: "concept_动态总投资",
  name: "动态总投资（自主投资）",
  category: "资金筹措",
  unit: "万元",
  total_value: 973381.77,
  time_series: true
})
```

### 关系类型

```cypher
// Cell间依赖（公式引用）
(c:Cell)-[:DEPENDS_ON {formula: "D8+D9+D35"}]->(d:Cell)

// Cell组成Concept
(c:Cell)-[:SEMANTIC_PART {role: "value"}]->(concept:Concept)

// Concept间计算关系
(a:Concept)-[:CALCULATES]->(b:Concept)
```

## 查询示例

### 查询影响范围

```cypher
// 建设期参数变化影响哪些指标？
MATCH path = (start:Cell {id: "参数输入表_4_D"})-[:DEPENDS_ON*1..10]->(affected:Cell)
RETURN affected.id, length(path) as distance
ORDER BY distance
```

### 查询概念时间序列

```cypher
// 获取动态总投资各年数值
MATCH (c:Concept {name: "动态总投资"})-[:SEMANTIC_PART {role: "time_value"}]->(cell:Cell)
RETURN cell.time_period as year, cell.value as value
ORDER BY year
```

### 查询计算路径

```cypher
// 建设期如何影响净利润？
MATCH path = (a:Concept {name: "建设期"})-[*1..5]-(b:Concept {name: "净利润"})
RETURN [n in nodes(path) | n.name] as calculation_path
```

## 实施阶段

### Phase 1: 核心基础设施 ✓
- [x] Neo4j Schema设计
- [x] Excel解析器（Cell提取）
- [x] 公式解析器（全引用类型）
- [x] 数据模型定义
- [x] Neo4j服务封装

### Phase 2: 双层模型 ✓
- [x] 启发式聚合规则
- [x] Concept节点生成
- [x] LLM验证集成
- [x] Streamlit前端
- [x] D3.js可视化
- [x] RAG问答基础

### Phase 3: 重算与校验 ✓
- [x] xlwings计算引擎
- [x] 变更传播分析
- [x] Excel↔图谱一致性校验
- [x] 主集成模块
- [x] 测试套件

### Phase 4: 部署优化
- [ ] Docker容器化
- [ ] 性能优化（批量导入）
- [ ] 通用模板配置
- [ ] API文档完善

## 技术栈

| 组件 | 选型 |
|:---|:---|
| 后端 | FastAPI |
| 图数据库 | Neo4j 5.x |
| Excel引擎 | openpyxl + xlwings |
| LLM | Claude API |
| 前端 | Streamlit |
| 可视化 | D3.js |

## 许可证

MIT
