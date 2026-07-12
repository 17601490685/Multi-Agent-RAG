# Multi-Agent RAG SQL MVP

这是一个最小可运行的 Multi-Agent RAG Text-to-SQL 原型，包含：

- 自然语言生成 SQL
- Schema 读取与展示
- Agent 执行步骤展示
- SQL 安全校验
- 查询结果表格
- DDL/DML 操作预览与受控执行
- 内置 SQLite 示例数据库
- 本地向量库检索增强：字段说明、指标口径、历史 SQL
- 离线 Oracle Schema 导入：支持 Excel 或手动粘贴，最小格式为表名、表注释、字段名、字段注释

当前版本已接入智谱大模型生成 SQL，并保留规则版 SQL Agent 作为兜底。系统会先从本地向量库召回字段说明、指标口径和历史 SQL，再把召回上下文注入大模型 Prompt。当导入离线 Oracle Schema 后，系统会优先基于 Oracle 表结构生成 SQL，但不会尝试连接或执行内网数据库。

## 启动方式

安装依赖：

```bash
pip install -r requirements.txt
```

配置智谱 API Key：

```bash
copy .env.example .env
```

然后编辑 `.env`：

```text
ZHIPUAI_API_KEY=你的智谱APIKey
ZHIPUAI_MODEL=glm-4-flash
```

启动服务：

```bash
uvicorn backend.app.main:app --reload --host 127.0.0.1 --port 8000
```

打开浏览器：

```text
http://127.0.0.1:8000
```

## 可测试问题

```text
查询今年所有已完成项目，按部门分组，并计算每个部门的平均预算
```

```text
统计近30天各部门销售额、订单数和客单价
```

```text
列出客户、部门、城市、订单数和累计金额
```

## 导入 Oracle 表结构

适用于公司 Oracle 数据库在内网、无法在线连接的场景。可以先在内网导出表结构 Excel，再在页面左侧上传。

推荐 Excel 或粘贴文本包含这些列：

```text
表名、表注释、字段名、字段注释
```

如果你已经有更完整的元数据，也可以额外提供这些列：

```text
类型、长度、主键
```

系统也兼容部分英文表头：

```text
table_name、table_comment、column_name、column_comment、data_type、data_length、primary_key
```

导入后系统会：

- 写入本地元数据表 `oracle_schema_columns`
- 用导入的 Oracle 表结构替换默认演示 Schema
- 自动生成字段说明类 RAG 知识
- 自动生成表结构类 RAG 知识和 DDL 预览
- 如果缺少类型、长度、主键，系统会基于字段名和字段注释自动推断
- DDL 预览会生成 `COMMENT ON TABLE` 和 `COMMENT ON COLUMN`
- DDL 会自动填入操作面板，你可以继续手动修改
- 基于 Oracle 方言生成 SQL
- 因为没有内网连接，查询只生成 SQL，不实际执行

导入接口：

```text
POST /api/import-schema
```

手动粘贴导入接口：

```text
POST /api/import-schema-text
```

主键和类型推断是为了快速起步，不会保证 100% 符合公司库规范。建议导入后检查 DDL 预览，确认字段类型、长度、主键后再用于建表。

## 当前 Agent 链路

```text
Supervisor
  -> Schema Agent
  -> RAG Retriever（字段说明 / 指标口径 / 历史 SQL）
  -> SQL Generator（智谱大模型优先，规则生成器兜底）
  -> Validator
  -> Executor
```

## 本地向量库

当前 MVP 使用 SQLite 表 `rag_knowledge` 保存知识条目和轻量哈希向量，不额外依赖外部服务。启动时会自动初始化这些知识类型：

- `field`：字段说明，例如 `orders.amount`、`orders.status`、`projects.budget`
- `metric`：指标口径，例如 GMV、客单价、部门项目平均预算
- `sql`：历史 SQL 示例，例如近30天部门销售额、已完成项目平均预算、客户累计金额
- `schema`：从 Oracle Excel 导入后自动生成的表结构说明和 DDL

检索接口：

```text
GET /api/knowledge?q=统计近30天各部门销售额&top_k=5
```

如果后续要换成专业向量库，可以替换 `backend/app/main.py` 中的 `embed_text()`、`init_vector_store()` 和 `retrieve_knowledge()`，保留上层 Agent 链路不变。

DDL/DML 请求会被 Supervisor 路由到单独的操作链路：

```text
Supervisor
  -> DDL/DML Operator
  -> Safety Guard
  -> Executor
```

高风险操作在 MVP 中默认只允许预览，不直接执行。

## 后续扩展建议

1. 增加 Oracle Excel 导入模板下载。
2. 将本地轻量向量库替换为 Chroma、Qdrant 或 pgvector。
3. 增加知识库管理界面，支持在线维护字段说明、指标口径和 SQL 示例。
4. 用 LangGraph 实现真正的多 Agent 状态机。
5. 增加 SQL 生成后的二次模型校验和自动修复。
6. 增加用户角色、审批流、审计日志和 SQL 回滚方案。
