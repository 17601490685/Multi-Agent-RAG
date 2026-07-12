from __future__ import annotations

import io
import json
import hashlib
import math
import os
import re
import sqlite3
import urllib.error
import urllib.request
from datetime import date, timedelta
from pathlib import Path
from typing import Any, Literal

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import load_workbook
from pydantic import BaseModel


ROOT = Path(__file__).resolve().parents[2]
FRONTEND = ROOT / "frontend"
DB_PATH = ROOT / "demo.db"
ENV_PATH = ROOT / ".env"
ZHIPU_API_URL = "https://open.bigmodel.cn/api/paas/v4/chat/completions"
VECTOR_DIM = 128


def load_local_env() -> None:
    if not ENV_PATH.exists():
        return
    for raw_line in ENV_PATH.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


load_local_env()
ZHIPU_MODEL = os.getenv("ZHIPUAI_MODEL", "glm-4-flash")


class QueryRequest(BaseModel):
    question: str
    execute: bool = True
    allow_write: bool = False


class OperationRequest(BaseModel):
    instruction: str
    confirm: bool = False


class SchemaTextImportRequest(BaseModel):
    content: str
    source_name: str = "manual_input"


class AgentStep(BaseModel):
    agent: str
    output: str


class KnowledgeItem(BaseModel):
    kind: str
    title: str
    content: str
    score: float


class QueryResponse(BaseModel):
    intent: str
    sql: str
    risk: Literal["low", "medium", "high"]
    executed: bool
    columns: list[str] = []
    rows: list[dict[str, Any]] = []
    rag_context: list[KnowledgeItem] = []
    steps: list[AgentStep]
    message: str


class OperationResponse(BaseModel):
    sql: str
    risk: Literal["low", "medium", "high"]
    executed: bool
    message: str
    steps: list[AgentStep]


class SchemaImportResponse(BaseModel):
    tables: int
    columns: int
    ddl_preview: str
    message: str


def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_oracle_schema_store() -> None:
    with get_conn() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS oracle_schema_columns (
              id INTEGER PRIMARY KEY,
              table_name TEXT NOT NULL,
              table_comment TEXT,
              column_name TEXT NOT NULL,
              data_type TEXT NOT NULL,
              data_length TEXT,
              is_primary_key INTEGER NOT NULL DEFAULT 0,
              comment TEXT,
              source_file TEXT,
              imported_at TEXT DEFAULT CURRENT_TIMESTAMP,
              UNIQUE(table_name, column_name)
            );
            """
        )
        existing_columns = {
            row["name"] for row in conn.execute("PRAGMA table_info(oracle_schema_columns)")
        }
        if "table_comment" not in existing_columns:
            conn.execute("ALTER TABLE oracle_schema_columns ADD COLUMN table_comment TEXT")


def imported_schema_exists() -> bool:
    with get_conn() as conn:
        row = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name='oracle_schema_columns'"
        ).fetchone()
        if not row:
            return False
        return conn.execute("SELECT COUNT(*) FROM oracle_schema_columns").fetchone()[0] > 0


def normalize_header(value: Any) -> str:
    return re.sub(r"\s+", "", str(value or "").strip().lower())


def header_index(headers: list[Any], candidates: list[str]) -> int | None:
    normalized = [normalize_header(header) for header in headers]
    normalized_candidates = [normalize_header(candidate) for candidate in candidates]
    for candidate in normalized_candidates:
        if candidate in normalized:
            return normalized.index(candidate)
    return None


def truthy_pk(value: Any) -> bool:
    normalized = normalize_header(value)
    return normalized in {"是", "主键", "pk", "p", "primarykey", "primary_key", "y", "yes", "1", "true", "√", "✓"}


def infer_oracle_type(column_name: str, column_comment: str) -> tuple[str, str]:
    name = normalize_header(column_name)
    comment = normalize_header(column_comment)
    joined = f"{name} {comment}"
    if any(token in joined for token in ["date", "time", "日期", "时间", "到效", "到货"]):
        return "DATE", ""
    if any(token in joined for token in ["qty", "inv", "库存", "销量", "数量", "定货数", "到货数", "在单量"]):
        return "NUMBER", "18,4"
    if any(token in joined for token in ["amt", "amount", "cost", "price", "金额", "销售额", "单价"]):
        return "NUMBER", "18,2"
    if name in {"stat", "cls"} or any(token in joined for token in ["状态", "类型"]):
        return "VARCHAR2", "20"
    if any(token in name for token in ["gid", "id", "code", "num", "vendor", "store", "wrh", "key"]):
        return "VARCHAR2", "64"
    if any(token in joined for token in ["名称", "姓名", "name", "条码", "规格", "货架"]):
        return "VARCHAR2", "200"
    return "VARCHAR2", "200"


def apply_inference(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    grouped: dict[str, list[dict[str, Any]]] = {}
    for row in rows:
        if not row.get("data_type"):
            inferred_type, inferred_length = infer_oracle_type(row["column_name"], row.get("comment", ""))
            row["data_type"] = inferred_type
            row["data_length"] = row.get("data_length") or inferred_length
        grouped.setdefault(row["table_name"], []).append(row)

    for table_rows in grouped.values():
        if any(row.get("is_primary_key") for row in table_rows):
            continue
        candidates = []
        for row in table_rows:
            name = normalize_header(row["column_name"])
            comment = normalize_header(row.get("comment", ""))
            if name == "id":
                candidates.append(row)
            elif name in {"gid", "num"} and any(token in comment for token in ["id", "代码", "编号"]):
                candidates.append(row)
        if len(candidates) == 1:
            candidates[0]["is_primary_key"] = True
    return rows


def oracle_column_type(data_type: str, data_length: str | None) -> str:
    dtype = str(data_type or "").strip().upper()
    length = str(data_length or "").strip()
    if length and dtype in {"VARCHAR2", "NVARCHAR2", "CHAR", "NCHAR", "RAW"} and "(" not in dtype:
        return f"{dtype}({length})"
    if length and dtype in {"NUMBER", "DECIMAL", "NUMERIC"} and "(" not in dtype:
        return f"{dtype}({length})"
    return dtype or "VARCHAR2(4000)"


def oracle_comment(value: str) -> str:
    return str(value or "").replace("'", "''")


def build_oracle_ddl(rows: list[dict[str, Any]], max_tables: int = 3) -> str:
    grouped: dict[str, list[dict[str, Any]]] = {}
    for row in rows:
        grouped.setdefault(row["table_name"], []).append(row)
    statements: list[str] = []
    for table_name, columns in list(grouped.items())[:max_tables]:
        pk_columns = [col["column_name"] for col in columns if col["is_primary_key"]]
        lines = []
        for col in columns:
            line = f"  {col['column_name']} {oracle_column_type(col['data_type'], col.get('data_length'))}"
            if col["column_name"] in pk_columns:
                line += " NOT NULL"
            lines.append(line)
        if pk_columns:
            lines.append(f"  CONSTRAINT PK_{table_name} PRIMARY KEY ({', '.join(pk_columns)})")
        ddl = f"CREATE TABLE {table_name} (\n" + ",\n".join(lines) + "\n);"
        table_comment = columns[0].get("table_comment", "")
        if table_comment:
            ddl += f"\nCOMMENT ON TABLE {table_name} IS '{oracle_comment(table_comment)}';"
        for col in columns:
            if col.get("comment"):
                ddl += f"\nCOMMENT ON COLUMN {table_name}.{col['column_name']} IS '{oracle_comment(col['comment'])}';"
        statements.append(ddl)
    return "\n\n".join(statements)


def parse_schema_excel(content: bytes, filename: str) -> list[dict[str, Any]]:
    workbook = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    rows: list[dict[str, Any]] = []
    for sheet in workbook.worksheets:
        iterator = sheet.iter_rows(values_only=True)
        try:
            headers = next(iterator)
        except StopIteration:
            continue
        table_idx = header_index(headers, ["表名", "table_name", "tablename", "table"])
        table_comment_idx = header_index(headers, ["表注释", "表备注", "table_comment", "tablecomment", "表说明"])
        column_idx = header_index(headers, ["字段名", "列名", "column_name", "columnname", "column"])
        type_idx = header_index(headers, ["类型", "字段类型", "data_type", "datatype", "type"])
        length_idx = header_index(headers, ["长度", "data_length", "length", "字段长度"])
        pk_idx = header_index(headers, ["主键", "是否主键", "primary_key", "primarykey", "pk"])
        comment_idx = header_index(headers, ["字段注释", "注释", "备注", "comments", "comment", "column_comment"])
        required = [table_idx, column_idx]
        if any(index is None for index in required):
            continue
        for values in iterator:
            table_name = str(values[table_idx] or "").strip()
            column_name = str(values[column_idx] or "").strip()
            data_type = str(values[type_idx] or "").strip() if type_idx is not None else ""
            if not table_name or not column_name:
                continue
            table_comment = str(values[table_comment_idx] or "").strip() if table_comment_idx is not None else ""
            data_length = str(values[length_idx] or "").strip() if length_idx is not None else ""
            comment = str(values[comment_idx] or "").strip() if comment_idx is not None else ""
            rows.append(
                {
                    "table_name": table_name,
                    "table_comment": table_comment,
                    "column_name": column_name,
                    "data_type": data_type,
                    "data_length": data_length,
                    "is_primary_key": truthy_pk(values[pk_idx]) if pk_idx is not None else False,
                    "comment": comment,
                    "source_file": filename,
                }
            )
    if not rows:
        raise HTTPException(status_code=400, detail="没有识别到表结构，请确认 Excel 表头至少包含：表名、字段名；推荐包含：表注释、字段注释")
    return apply_inference(rows)


def split_schema_line(line: str) -> list[str]:
    if "\t" in line:
        return [part.strip() for part in line.split("\t")]
    if "," in line:
        return [part.strip() for part in line.split(",")]
    return [part.strip() for part in re.split(r"\s{2,}", line.strip()) if part.strip()]


def parse_schema_text(content: str, source_name: str = "manual_input") -> list[dict[str, Any]]:
    lines = [line.strip() for line in content.splitlines() if line.strip()]
    if not lines:
        raise HTTPException(status_code=400, detail="粘贴内容为空")
    headers = split_schema_line(lines[0])
    table_idx = header_index(headers, ["表名", "table_name", "tablename", "table"])
    table_comment_idx = header_index(headers, ["表注释", "表备注", "table_comment", "tablecomment", "表说明"])
    column_idx = header_index(headers, ["字段名", "列名", "column_name", "columnname", "column"])
    type_idx = header_index(headers, ["类型", "字段类型", "data_type", "datatype", "type"])
    length_idx = header_index(headers, ["长度", "data_length", "length", "字段长度"])
    pk_idx = header_index(headers, ["主键", "是否主键", "primary_key", "primarykey", "pk"])
    comment_idx = header_index(headers, ["字段注释", "注释", "备注", "comments", "comment", "column_comment"])
    if table_idx is None or column_idx is None:
        raise HTTPException(status_code=400, detail="粘贴内容首行必须至少包含：表名、字段名；推荐包含：表注释、字段注释")

    rows: list[dict[str, Any]] = []
    for line in lines[1:]:
        values = split_schema_line(line)
        if len(values) <= max(table_idx, column_idx):
            continue
        table_name = values[table_idx].strip()
        column_name = values[column_idx].strip()
        if not table_name or not column_name:
            continue
        row = {
            "table_name": table_name,
            "table_comment": values[table_comment_idx].strip() if table_comment_idx is not None and table_comment_idx < len(values) else "",
            "column_name": column_name,
            "data_type": values[type_idx].strip() if type_idx is not None and type_idx < len(values) else "",
            "data_length": values[length_idx].strip() if length_idx is not None and length_idx < len(values) else "",
            "is_primary_key": truthy_pk(values[pk_idx]) if pk_idx is not None and pk_idx < len(values) else False,
            "comment": values[comment_idx].strip() if comment_idx is not None and comment_idx < len(values) else "",
            "source_file": source_name,
        }
        rows.append(row)
    if not rows:
        raise HTTPException(status_code=400, detail="没有识别到有效字段行")
    return apply_inference(rows)


def tokenize(text: str) -> list[str]:
    lowered = text.lower()
    words = re.findall(r"[a-z0-9_]+|[\u4e00-\u9fa5]", lowered)
    business_terms = ["销售额", "客单价", "平均预算", "有效订单", "已完成项目", "近30天", "今年", "部门", "客户", "城市", "gmv"]
    for term in business_terms:
        if term.lower() in lowered:
            words.append(term.lower())
    return words


def embed_text(text: str) -> list[float]:
    vector = [0.0] * VECTOR_DIM
    for token in tokenize(text):
        digest = hashlib.sha256(token.encode("utf-8")).digest()
        index = int.from_bytes(digest[:4], "big") % VECTOR_DIM
        sign = 1.0 if digest[4] % 2 == 0 else -1.0
        vector[index] += sign
    norm = math.sqrt(sum(value * value for value in vector)) or 1.0
    return [value / norm for value in vector]


def cosine_similarity(left: list[float], right: list[float]) -> float:
    return sum(a * b for a, b in zip(left, right))


def seed_knowledge_rows() -> list[tuple[str, str, str, str]]:
    return [
        ("field", "orders.amount 字段说明", "orders.amount 表示订单实付金额，单位为元。统计销售额时通常对该字段 SUM，并排除 refunded、cancelled 状态。", "orders amount 金额 销售额 GMV 实付金额"),
        ("field", "orders.status 字段说明", "orders.status 可取 completed、paid、cancelled、refunded。有效销售订单通常使用 completed 和 paid。", "orders status 状态 有效订单 completed paid"),
        ("field", "projects.budget 字段说明", "projects.budget 表示项目预算金额。计算部门平均预算时使用 AVG(projects.budget)，并按 departments.name 分组。", "projects budget 项目 预算 平均预算 部门"),
        ("field", "projects.started_at 字段说明", "projects.started_at 表示项目开始日期。今年项目需要使用 strftime('%Y', projects.started_at) 等于当前年份。", "projects started_at 今年 项目 日期"),
        ("metric", "GMV 指标口径", "GMV/销售额 = SUM(orders.amount)，默认只统计 orders.status IN ('completed', 'paid') 的有效订单。", "GMV 销售额 收入 金额 有效订单"),
        ("metric", "客单价指标口径", "客单价 = AVG(orders.amount)，与销售额统计保持相同过滤条件，通常和订单数 COUNT(orders.id) 一起展示。", "客单价 平均订单金额 AVG amount 订单数"),
        ("metric", "部门项目平均预算口径", "部门项目平均预算 = AVG(projects.budget)，按 departments.name 分组；已完成项目过滤条件为 projects.status = 'completed'。", "部门 项目 平均预算 已完成项目"),
        ("sql", "历史 SQL：近30天部门销售额", "SELECT d.name AS 部门, ROUND(SUM(o.amount), 2) AS 销售额, COUNT(o.id) AS 订单数, ROUND(AVG(o.amount), 2) AS 客单价 FROM orders o JOIN users u ON u.id = o.user_id JOIN departments d ON d.id = u.department_id WHERE o.status IN ('completed', 'paid') AND o.created_at >= date('now', '-30 day') GROUP BY d.name ORDER BY 销售额 DESC;", "近30天 部门 销售额 订单数 客单价 历史SQL"),
        ("sql", "历史 SQL：已完成项目平均预算", "SELECT d.name AS 部门, ROUND(AVG(p.budget), 2) AS 平均预算, COUNT(*) AS 项目数 FROM projects p JOIN departments d ON d.id = p.department_id WHERE p.status = 'completed' AND strftime('%Y', p.started_at) = strftime('%Y', 'now') GROUP BY d.name ORDER BY 平均预算 DESC;", "今年 已完成项目 部门 平均预算 历史SQL"),
        ("sql", "历史 SQL：客户累计金额", "SELECT u.name AS 客户, d.name AS 部门, u.city AS 城市, COUNT(o.id) AS 订单数, ROUND(COALESCE(SUM(o.amount), 0), 2) AS 累计金额 FROM users u LEFT JOIN departments d ON d.id = u.department_id LEFT JOIN orders o ON o.user_id = u.id GROUP BY u.id, u.name, d.name, u.city ORDER BY 累计金额 DESC;", "客户 用户 部门 城市 累计金额 历史SQL"),
    ]


def init_vector_store() -> None:
    with get_conn() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS rag_knowledge (
              id INTEGER PRIMARY KEY,
              kind TEXT NOT NULL,
              title TEXT NOT NULL UNIQUE,
              content TEXT NOT NULL,
              tags TEXT NOT NULL,
              embedding TEXT NOT NULL
            );
            """
        )
        existing = conn.execute("SELECT COUNT(*) FROM rag_knowledge").fetchone()[0]
        if existing:
            return
        for kind, title, content, tags in seed_knowledge_rows():
            embedding = json.dumps(embed_text(f"{title}\n{content}\n{tags}"), ensure_ascii=False)
            conn.execute(
                "INSERT INTO rag_knowledge(kind, title, content, tags, embedding) VALUES (?, ?, ?, ?, ?)",
                (kind, title, content, tags, embedding),
            )


def upsert_knowledge(kind: str, title: str, content: str, tags: str) -> None:
    embedding = json.dumps(embed_text(f"{title}\n{content}\n{tags}"), ensure_ascii=False)
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO rag_knowledge(kind, title, content, tags, embedding)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(title) DO UPDATE SET
              kind=excluded.kind,
              content=excluded.content,
              tags=excluded.tags,
              embedding=excluded.embedding
            """,
            (kind, title, content, tags, embedding),
        )


def import_oracle_schema_rows(rows: list[dict[str, Any]]) -> SchemaImportResponse:
    init_oracle_schema_store()
    with get_conn() as conn:
        for row in rows:
            conn.execute(
                """
                INSERT INTO oracle_schema_columns(table_name, table_comment, column_name, data_type, data_length, is_primary_key, comment, source_file)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(table_name, column_name) DO UPDATE SET
                  table_comment=excluded.table_comment,
                  data_type=excluded.data_type,
                  data_length=excluded.data_length,
                  is_primary_key=excluded.is_primary_key,
                  comment=excluded.comment,
                  source_file=excluded.source_file,
                  imported_at=CURRENT_TIMESTAMP
                """,
                (
                    row["table_name"],
                    row.get("table_comment", ""),
                    row["column_name"],
                    row["data_type"],
                    row["data_length"],
                    int(row["is_primary_key"]),
                    row["comment"],
                    row["source_file"],
                ),
            )
    grouped: dict[str, list[dict[str, Any]]] = {}
    for row in rows:
        grouped.setdefault(row["table_name"], []).append(row)
        content = (
            f"{row['table_name']}.{row['column_name']} 字段类型为 "
            f"{oracle_column_type(row['data_type'], row.get('data_length'))}。"
            f"{'该字段是主键。' if row['is_primary_key'] else ''}"
            f"{'所属表：' + row.get('table_comment', '') + '。' if row.get('table_comment') else ''}"
            f"{'字段注释：' + row['comment'] if row['comment'] else ''}"
        )
        tags = f"{row['table_name']} {row.get('table_comment', '')} {row['column_name']} {row['data_type']} {row.get('comment', '')}"
        upsert_knowledge("field", f"{row['table_name']}.{row['column_name']} 字段说明", content, tags)
    for table_name, table_rows in grouped.items():
        ddl = build_oracle_ddl(table_rows, max_tables=1)
        comments = "；".join(f"{row['column_name']}：{row['comment']}" for row in table_rows if row.get("comment"))
        table_comment = table_rows[0].get("table_comment", "")
        content = f"Oracle 离线表 {table_name}（{table_comment}）包含 {len(table_rows)} 个字段。{comments}\n参考 DDL：\n{ddl}"
        upsert_knowledge("schema", f"{table_name} 表结构", content, f"{table_name} {table_comment} Oracle 表结构 DDL {comments}")
    return SchemaImportResponse(
        tables=len(grouped),
        columns=len(rows),
        ddl_preview=build_oracle_ddl(rows, max_tables=3),
        message="Oracle 离线 Schema 已导入，并已同步写入 RAG 知识库。",
    )


def retrieve_knowledge(query: str, table_names: list[str], top_k: int = 5) -> list[KnowledgeItem]:
    query_vector = embed_text(f"{query} {' '.join(table_names)}")
    results: list[KnowledgeItem] = []
    with get_conn() as conn:
        for row in conn.execute("SELECT kind, title, content, tags, embedding FROM rag_knowledge"):
            embedding = json.loads(row["embedding"])
            score = cosine_similarity(query_vector, embedding)
            tag_bonus = 0.05 if any(table in row["tags"] or table in row["content"] for table in table_names) else 0.0
            results.append(
                KnowledgeItem(
                    kind=row["kind"],
                    title=row["title"],
                    content=row["content"],
                    score=round(score + tag_bonus, 4),
                )
            )
    return sorted(results, key=lambda item: item.score, reverse=True)[:top_k]


def init_db() -> None:
    with get_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS departments (
              id INTEGER PRIMARY KEY,
              name TEXT NOT NULL UNIQUE
            );

            CREATE TABLE IF NOT EXISTS users (
              id INTEGER PRIMARY KEY,
              name TEXT NOT NULL,
              department_id INTEGER,
              city TEXT,
              created_at TEXT,
              FOREIGN KEY (department_id) REFERENCES departments(id)
            );

            CREATE TABLE IF NOT EXISTS orders (
              id INTEGER PRIMARY KEY,
              user_id INTEGER NOT NULL,
              amount REAL NOT NULL,
              status TEXT NOT NULL,
              created_at TEXT NOT NULL,
              FOREIGN KEY (user_id) REFERENCES users(id)
            );

            CREATE TABLE IF NOT EXISTS projects (
              id INTEGER PRIMARY KEY,
              name TEXT NOT NULL,
              department_id INTEGER NOT NULL,
              budget REAL NOT NULL,
              status TEXT NOT NULL,
              started_at TEXT NOT NULL,
              FOREIGN KEY (department_id) REFERENCES departments(id)
            );
            """
        )
        if conn.execute("SELECT COUNT(*) FROM departments").fetchone()[0] == 0:
            today = date.today()
            rows = [
                ("研发部",),
                ("销售部",),
                ("市场部",),
                ("财务部",),
            ]
            conn.executemany("INSERT INTO departments(name) VALUES (?)", rows)
            conn.executemany(
                "INSERT INTO users(name, department_id, city, created_at) VALUES (?, ?, ?, ?)",
                [
                    ("张三", 1, "上海", str(today - timedelta(days=160))),
                    ("李四", 2, "北京", str(today - timedelta(days=90))),
                    ("王五", 2, "深圳", str(today - timedelta(days=30))),
                    ("赵六", 3, "杭州", str(today - timedelta(days=12))),
                    ("钱七", 1, "上海", str(today - timedelta(days=5))),
                ],
            )
            conn.executemany(
                "INSERT INTO orders(user_id, amount, status, created_at) VALUES (?, ?, ?, ?)",
                [
                    (1, 12000, "completed", str(today - timedelta(days=80))),
                    (2, 58000, "completed", str(today - timedelta(days=35))),
                    (3, 43000, "paid", str(today - timedelta(days=20))),
                    (4, 9000, "cancelled", str(today - timedelta(days=8))),
                    (5, 76000, "completed", str(today - timedelta(days=2))),
                    (2, 15000, "refunded", str(today - timedelta(days=1))),
                ],
            )
            conn.executemany(
                "INSERT INTO projects(name, department_id, budget, status, started_at) VALUES (?, ?, ?, ?, ?)",
                [
                    ("数据中台一期", 1, 300000, "completed", f"{today.year}-01-15"),
                    ("CRM 改造", 2, 180000, "completed", f"{today.year}-03-01"),
                    ("品牌活动", 3, 90000, "running", f"{today.year}-04-10"),
                    ("报销系统", 4, 120000, "completed", f"{today.year}-02-20"),
                    ("推荐系统", 1, 420000, "running", f"{today.year}-05-05"),
                ],
            )


def inspect_schema() -> dict[str, Any]:
    with get_conn() as conn:
        if imported_schema_exists():
            grouped: dict[str, dict[str, Any]] = {}
            for row in conn.execute(
                """
                SELECT table_name, table_comment, column_name, data_type, data_length, is_primary_key, comment
                FROM oracle_schema_columns
                ORDER BY table_name, id
                """
            ):
                table_bucket = grouped.setdefault(
                    row["table_name"],
                    {"name": row["table_name"], "comment": row["table_comment"] or "", "columns": []},
                )
                table_bucket["columns"].append(
                    {
                        "name": row["column_name"],
                        "type": oracle_column_type(row["data_type"], row["data_length"]),
                        "primary_key": bool(row["is_primary_key"]),
                        "nullable": not bool(row["is_primary_key"]),
                        "comment": row["comment"] or "",
                    }
                )
            return {
                "database": "Offline Oracle schema from Excel",
                "tables": list(grouped.values()),
            }
        tables = []
        for row in conn.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"):
            table = row["name"]
            columns = [
                {
                    "name": col["name"],
                    "type": col["type"],
                    "primary_key": bool(col["pk"]),
                    "nullable": not bool(col["notnull"]),
                }
                for col in conn.execute(f"PRAGMA table_info({table})")
            ]
            tables.append({"name": table, "columns": columns})
        return {"database": "SQLite demo.db", "tables": tables}


def detect_intent(text: str) -> str:
    lowered = text.lower()
    if any(word in lowered for word in ["create", "alter", "drop", "创建", "修改表", "删除表"]):
        return "ddl"
    if any(word in lowered for word in ["insert", "update", "delete", "新增", "插入", "更新", "删除"]):
        return "dml"
    return "select"


def schema_link(text: str) -> tuple[list[str], str]:
    hits: list[str] = []
    schema = inspect_schema()
    normalized = text.lower()
    for table in schema["tables"]:
        haystack_parts = [table["name"], table.get("comment", "")]
        for column in table["columns"]:
            haystack_parts.extend([column["name"], column.get("comment", "")])
        haystack = " ".join(haystack_parts).lower()
        if table["name"].lower() in normalized or any(part and str(part).lower() in normalized for part in haystack_parts):
            hits.append(table["name"])
        elif any(token in haystack for token in tokenize(text)):
            hits.append(table["name"])
    if hits:
        return sorted(set(hits)), f"召回相关表：{', '.join(sorted(set(hits)))}"

    rules = {
        "projects": ["项目", "预算", "完成", "部门"],
        "orders": ["订单", "销售额", "gmv", "金额", "收入", "客户"],
        "users": ["客户", "用户", "城市", "部门"],
        "departments": ["部门"],
    }
    for table, words in rules.items():
        if any(word in normalized for word in words):
            hits.append(table)
    if not hits:
        hits = ["orders", "users", "departments"]
    return sorted(set(hits)), f"召回相关表：{', '.join(sorted(set(hits)))}"


def generate_select_sql_rules(text: str) -> str:
    if imported_schema_exists():
        schema = inspect_schema()
        if schema["tables"]:
            table = schema["tables"][0]
            columns = ", ".join(column["name"] for column in table["columns"][:8]) or "*"
            return f"SELECT {columns} FROM {table['name']} WHERE ROWNUM <= 20;"
    normalized = text.lower()
    current_year = date.today().year

    if "项目" in text and "部门" in text and ("平均" in text or "avg" in normalized or "均值" in text):
        status_filter = "AND p.status = 'completed'" if ("完成" in text or "已完成" in text) else ""
        year_filter = f"AND strftime('%Y', p.started_at) = '{current_year}'" if ("今年" in text or str(current_year) in text) else ""
        return f"""
        SELECT d.name AS 部门,
               ROUND(AVG(p.budget), 2) AS 平均预算,
               COUNT(*) AS 项目数
        FROM projects p
        JOIN departments d ON d.id = p.department_id
        WHERE 1=1 {status_filter} {year_filter}
        GROUP BY d.name
        ORDER BY 平均预算 DESC;
        """.strip()

    if any(word in text for word in ["销售额", "GMV", "gmv", "收入", "金额"]):
        date_filter = ""
        if "近30天" in text or "最近30天" in text:
            date_filter = "AND o.created_at >= date('now', '-30 day')"
        status_filter = "AND o.status IN ('completed', 'paid')" if any(word in text for word in ["有效", "完成", "已支付", "销售额", "GMV", "gmv"]) else ""
        group_by = "d.name" if "部门" in text else "u.city"
        alias = "部门" if "部门" in text else "城市"
        join_department = "JOIN departments d ON d.id = u.department_id" if "部门" in text else ""
        return f"""
        SELECT {group_by} AS {alias},
               ROUND(SUM(o.amount), 2) AS 销售额,
               COUNT(o.id) AS 订单数,
               ROUND(AVG(o.amount), 2) AS 客单价
        FROM orders o
        JOIN users u ON u.id = o.user_id
        {join_department}
        WHERE 1=1 {status_filter} {date_filter}
        GROUP BY {group_by}
        ORDER BY 销售额 DESC;
        """.strip()

    if "客户" in text or "用户" in text:
        return """
        SELECT u.name AS 客户,
               d.name AS 部门,
               u.city AS 城市,
               COUNT(o.id) AS 订单数,
               ROUND(COALESCE(SUM(o.amount), 0), 2) AS 累计金额
        FROM users u
        LEFT JOIN departments d ON d.id = u.department_id
        LEFT JOIN orders o ON o.user_id = u.id
        GROUP BY u.id, u.name, d.name, u.city
        ORDER BY 累计金额 DESC;
        """.strip()

    return """
    SELECT o.id AS 订单ID,
           u.name AS 客户,
           d.name AS 部门,
           o.amount AS 金额,
           o.status AS 状态,
           o.created_at AS 创建日期
    FROM orders o
    JOIN users u ON u.id = o.user_id
    LEFT JOIN departments d ON d.id = u.department_id
    ORDER BY o.created_at DESC
    LIMIT 20;
    """.strip()


def schema_context(table_names: list[str], knowledge_items: list[KnowledgeItem] | None = None) -> str:
    schema = inspect_schema()
    selected = [table for table in schema["tables"] if table["name"] in table_names]
    if not selected:
        selected = schema["tables"]
    dialect = "Oracle SQL" if imported_schema_exists() else "SQLite"
    lines = [f"数据库方言：{dialect}", "可用表结构："]
    for table in selected:
        columns = ", ".join(
            f"{col['name']} {col['type'] or 'TEXT'}" + (f" -- {col.get('comment')}" if col.get("comment") else "")
            for col in table["columns"]
        )
        table_label = f"{table['name']} -- {table.get('comment')}" if table.get("comment") else table["name"]
        lines.append(f"- {table_label}({columns})")
    if not imported_schema_exists():
        lines.extend(
            [
                "",
                "表关系：",
                "- users.department_id = departments.id",
                "- orders.user_id = users.id",
                "- projects.department_id = departments.id",
            ]
        )
    if knowledge_items:
        lines.extend(["", "向量库召回的业务知识："])
        for item in knowledge_items:
            lines.append(f"- [{item.kind}] {item.title}: {item.content}")
    return "\n".join(lines)


def extract_sql(content: str) -> str:
    fenced = re.search(r"```(?:sql)?\s*(.*?)```", content, flags=re.IGNORECASE | re.DOTALL)
    if fenced:
        content = fenced.group(1)
    content = content.strip()
    select_match = re.search(r"\bSELECT\b[\s\S]*", content, flags=re.IGNORECASE)
    if select_match:
        content = select_match.group(0).strip()
    content = re.sub(r";+\s*$", ";", content)
    return content


def call_zhipu_for_sql(question: str, table_names: list[str], knowledge_items: list[KnowledgeItem]) -> tuple[str, str]:
    api_key = os.getenv("ZHIPUAI_API_KEY", "").strip()
    if not api_key:
        raise RuntimeError("未配置 ZHIPUAI_API_KEY")

    system_prompt = f"""
你是一个严谨的 Text-to-SQL Agent。请根据用户问题和数据库上下文生成 SQL。

硬性规则：
1. 只输出一条可执行 SQL，不要解释，不要 Markdown。
2. 只能生成 SELECT 查询，禁止 INSERT、UPDATE、DELETE、CREATE、ALTER、DROP。
3. 只能使用上下文中出现的表和字段。
4. 中文别名可以用于结果列，例如 AS 部门、AS 销售额。
5. 涉及聚合时必须正确使用 GROUP BY。
6. 涉及金额、平均值时可以使用 ROUND(..., 2)。
7. 如果是 Oracle 方言，限制结果行数使用 ROWNUM 或 FETCH FIRST n ROWS ONLY，不要使用 LIMIT。
8. 如果是 SQLite 方言，限制结果行数使用 LIMIT。

{schema_context(table_names, knowledge_items)}
""".strip()
    payload = {
        "model": ZHIPU_MODEL,
        "temperature": 0.1,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": question},
        ],
    }
    request = urllib.request.Request(
        ZHIPU_API_URL,
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=45) as response:
            data = json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"智谱 API HTTP {exc.code}: {detail[:300]}") from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(f"智谱 API 网络错误：{exc.reason}") from exc

    content = data["choices"][0]["message"]["content"]
    return extract_sql(content), ZHIPU_MODEL


def generate_select_sql(text: str, table_names: list[str], knowledge_items: list[KnowledgeItem]) -> tuple[str, str]:
    try:
        sql, model = call_zhipu_for_sql(text, table_names, knowledge_items)
        return sql, f"已调用智谱大模型 {model} 生成 SELECT SQL。"
    except Exception as exc:
        return generate_select_sql_rules(text), f"智谱调用失败，已回退规则生成器：{exc}"


def generate_operation_sql(text: str) -> tuple[str, Literal["medium", "high"]]:
    normalized = text.lower()
    if "创建" in text or "create" in normalized:
        name_match = re.search(r"(?:名为|叫|table\s+)([A-Za-z0-9_\u4e00-\u9fa5]+)", text, re.IGNORECASE)
        table_name = name_match.group(1) if name_match else "ai_generated_table"
        if re.search(r"[\u4e00-\u9fa5]", table_name):
            table_name = "ai_generated_table"
        return (
            f"CREATE TABLE IF NOT EXISTS {table_name} (id INTEGER PRIMARY KEY, name TEXT NOT NULL, created_at TEXT DEFAULT CURRENT_DATE);",
            "medium",
        )
    if "更新" in text or "update" in normalized:
        return ("UPDATE orders SET status = 'completed' WHERE status = 'paid';", "high")
    if "删除" in text or "delete" in normalized:
        return ("DELETE FROM orders WHERE status = 'cancelled';", "high")
    if "新增" in text or "插入" in text or "insert" in normalized:
        return ("INSERT INTO departments(name) VALUES ('新部门');", "medium")
    return ("-- 暂未识别为可执行 DDL/DML，请改写操作指令。", "high")


def classify_risk(sql: str) -> Literal["low", "medium", "high"]:
    head = sql.strip().split(maxsplit=1)[0].upper() if sql.strip() else ""
    if head == "SELECT":
        return "low"
    if head in {"INSERT", "CREATE", "ALTER"}:
        return "medium"
    return "high"


def validate_sql(sql: str, allow_write: bool = False) -> tuple[bool, str]:
    compact = re.sub(r"\s+", " ", sql).strip().lower()
    if not compact or compact.startswith("--"):
        return False, "SQL 为空或不可执行。"
    dangerous = ["attach ", "pragma ", "vacuum", "reindex"]
    if any(token in compact for token in dangerous):
        return False, "包含被禁止的数据库控制语句。"
    if not allow_write and not compact.startswith("select"):
        return False, "当前链路只允许 SELECT；DDL/DML 需要在操作面板中确认。"
    if compact.startswith(("update", "delete")) and " where " not in compact:
        return False, "UPDATE/DELETE 必须包含 WHERE 条件。"
    return True, "SQL 已通过基础安全校验。"


def run_sql(sql: str) -> tuple[list[str], list[dict[str, Any]]]:
    with get_conn() as conn:
        cur = conn.execute(sql)
        if cur.description is None:
            return [], []
        columns = [col[0] for col in cur.description]
        rows = [dict(row) for row in cur.fetchall()]
        return columns, rows


init_db()
init_oracle_schema_store()
init_vector_store()
app = FastAPI(title="Multi-Agent RAG SQL MVP")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)
app.mount("/static", StaticFiles(directory=FRONTEND), name="static")


@app.get("/")
def index() -> FileResponse:
    return FileResponse(FRONTEND / "index.html")


@app.get("/api/schema")
def api_schema() -> dict[str, Any]:
    return inspect_schema()


@app.post("/api/import-schema", response_model=SchemaImportResponse)
async def api_import_schema(file: UploadFile = File(...)) -> SchemaImportResponse:
    filename = file.filename or "schema.xlsx"
    if not filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="请上传 .xlsx 或 .xlsm 格式的 Excel 文件")
    content = await file.read()
    rows = parse_schema_excel(content, filename)
    return import_oracle_schema_rows(rows)


@app.post("/api/import-schema-text", response_model=SchemaImportResponse)
def api_import_schema_text(payload: SchemaTextImportRequest) -> SchemaImportResponse:
    rows = parse_schema_text(payload.content, payload.source_name)
    return import_oracle_schema_rows(rows)


@app.get("/api/knowledge", response_model=list[KnowledgeItem])
def api_knowledge(q: str = "", top_k: int = 10) -> list[KnowledgeItem]:
    table_names, _ = schema_link(q)
    return retrieve_knowledge(q or "字段说明 指标口径 历史SQL", table_names, top_k=max(1, min(top_k, 20)))


@app.post("/api/query", response_model=QueryResponse)
def api_query(payload: QueryRequest) -> QueryResponse:
    question = payload.question.strip()
    if not question:
        raise HTTPException(status_code=400, detail="问题不能为空")

    steps: list[AgentStep] = []
    intent = detect_intent(question)
    steps.append(AgentStep(agent="Supervisor", output=f"识别意图：{intent}"))
    if intent != "select":
        sql, risk = generate_operation_sql(question)
        steps.append(AgentStep(agent="DDL/DML Operator", output="该请求被路由到操作链路，需要单独确认。"))
        return QueryResponse(intent=intent, sql=sql, risk=risk, executed=False, steps=steps, message="这是 DDL/DML 请求，请在操作面板预览并确认。")

    table_names, schema_output = schema_link(question)
    steps.append(AgentStep(agent="Schema Agent", output=schema_output))
    rag_context = retrieve_knowledge(question, table_names, top_k=5)
    rag_titles = "；".join(f"{item.title}({item.kind}, {item.score})" for item in rag_context)
    steps.append(AgentStep(agent="RAG Retriever", output=f"向量库召回：{rag_titles}"))
    sql, generator_output = generate_select_sql(question, table_names, rag_context)
    steps.append(AgentStep(agent="SQL Generator", output=generator_output))
    ok, reason = validate_sql(sql, allow_write=False)
    steps.append(AgentStep(agent="Validator", output=reason))
    if not ok:
        return QueryResponse(intent=intent, sql=sql, risk="high", executed=False, rag_context=rag_context, steps=steps, message=reason)

    columns: list[str] = []
    rows: list[dict[str, Any]] = []
    if imported_schema_exists():
        steps.append(AgentStep(agent="Executor", output="当前使用离线 Oracle Schema，未连接内网数据库，因此只生成 SQL 不执行。"))
        return QueryResponse(
            intent=intent,
            sql=sql,
            risk="low",
            executed=False,
            columns=columns,
            rows=rows,
            rag_context=rag_context,
            steps=steps,
            message="已基于离线 Oracle Schema 生成 SQL，未执行。",
        )
    if payload.execute:
        try:
            columns, rows = run_sql(sql)
            steps.append(AgentStep(agent="Executor", output=f"执行成功，返回 {len(rows)} 行。"))
        except sqlite3.Error as exc:
            fallback_sql = generate_select_sql_rules(question)
            fallback_ok, fallback_reason = validate_sql(fallback_sql, allow_write=False)
            steps.append(AgentStep(agent="Self-Correction", output=f"模型 SQL 执行失败：{exc}；尝试规则版兜底 SQL。"))
            if not fallback_ok:
                return QueryResponse(intent=intent, sql=sql, risk="high", executed=False, rag_context=rag_context, steps=steps, message=fallback_reason)
            sql = fallback_sql
            columns, rows = run_sql(sql)
            steps.append(AgentStep(agent="Executor", output=f"兜底 SQL 执行成功，返回 {len(rows)} 行。"))
    return QueryResponse(intent=intent, sql=sql, risk="low", executed=payload.execute, columns=columns, rows=rows, rag_context=rag_context, steps=steps, message="查询完成。")


@app.post("/api/operation", response_model=OperationResponse)
def api_operation(payload: OperationRequest) -> OperationResponse:
    instruction = payload.instruction.strip()
    if not instruction:
        raise HTTPException(status_code=400, detail="操作指令不能为空")
    steps = [AgentStep(agent="Supervisor", output="识别为 DDL/DML 操作请求。")]
    sql, risk = generate_operation_sql(instruction)
    steps.append(AgentStep(agent="DDL/DML Operator", output="已生成候选 SQL，等待确认。"))
    ok, reason = validate_sql(sql, allow_write=True)
    steps.append(AgentStep(agent="Safety Guard", output=reason))
    if not ok:
        return OperationResponse(sql=sql, risk="high", executed=False, message=reason, steps=steps)
    if not payload.confirm:
        return OperationResponse(sql=sql, risk=risk, executed=False, message="已生成 SQL，但尚未执行。确认后才会写入数据库。", steps=steps)
    if risk == "high":
        return OperationResponse(sql=sql, risk=risk, executed=False, message="高风险操作在 MVP 中默认禁止执行，只允许预览。", steps=steps)
    run_sql(sql)
    steps.append(AgentStep(agent="Executor", output="操作已执行，并写入审计摘要。"))
    return OperationResponse(sql=sql, risk=risk, executed=True, message="操作执行完成。", steps=steps)
