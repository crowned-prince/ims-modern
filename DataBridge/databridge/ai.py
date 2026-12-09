from __future__ import annotations
import json
import re
import ipaddress
from urllib.parse import urlsplit
from typing import Any
import duckdb
import pandas as pd
import requests
import sqlglot
from sqlglot import exp
from .naming import safe_identifier

DEFAULT_OLLAMA_URL = "http://localhost:11434"
MAX_RESULT_ROWS = 500


def validate_local_ollama_url(base_url: str) -> str:
    """Accept only a plain HTTP loopback Ollama endpoint.

    DataBridge's analyst is designed to process private inventory data locally;
    rejecting non-loopback targets prevents accidental data disclosure to a
    remote host when a user pastes an arbitrary URL.
    """
    value = (base_url or "").strip().rstrip("/")
    try:
        parsed = urlsplit(value)
        host = (parsed.hostname or "").casefold()
        is_loopback = host == "localhost"
        if not is_loopback and host:
            try:
                is_loopback = ipaddress.ip_address(host).is_loopback
            except ValueError:
                is_loopback = False
        if parsed.scheme != "http" or not is_loopback or parsed.port not in (None, 11434) or parsed.username or parsed.password or parsed.query or parsed.fragment:
            raise ValueError
    except (ValueError, TypeError):
        raise ValueError("Use the local Ollama address http://localhost:11434. Remote AI endpoints are disabled to protect IMS business data.") from None
    return value


def list_ollama_models(base_url: str = DEFAULT_OLLAMA_URL, timeout: int = 5) -> list[str]:
    base_url = validate_local_ollama_url(base_url)
    response = requests.get(f"{base_url}/api/tags", timeout=timeout)
    response.raise_for_status()
    payload = response.json()
    return sorted(item.get("name", "") for item in payload.get("models", []) if item.get("name"))


def _table_name_map(datasets: dict[str, pd.DataFrame]) -> dict[str, str]:
    """Give every selected dataset a unique SQL name, even if names normalize alike."""
    mapping: dict[str, str] = {}
    used: set[str] = set()
    for original_name in datasets:
        base = safe_identifier(original_name)
        candidate = base
        suffix = 2
        while candidate.casefold() in used:
            candidate = f"{base}_{suffix}"
            suffix += 1
        used.add(candidate.casefold())
        mapping[original_name] = candidate
    return mapping


def _schema_context(datasets: dict[str, pd.DataFrame], max_sample_rows: int = 3) -> str:
    sections = []
    table_names = _table_name_map(datasets)
    for original_name, frame in datasets.items():
        table = table_names[original_name]
        schema = [{"column": str(c), "dtype": str(frame[c].dtype)} for c in frame.columns]
        sample = frame.head(max_sample_rows).copy()
        sample = sample.astype("string").fillna("")
        for col in sample.columns:
            sample[col] = sample[col].map(lambda x: str(x)[:120])
        sections.append({"table": table, "original_dataset": original_name, "columns": schema, "sample_rows": sample.to_dict(orient="records")})
    return json.dumps(sections, ensure_ascii=False, default=str)[:24_000]


def _extract_json(content: str) -> dict[str, Any]:
    content = content.strip()
    if content.startswith("```"):
        content = re.sub(r"^```(?:json)?\s*|\s*```$", "", content, flags=re.IGNORECASE)
    try:
        parsed = json.loads(content)
        if isinstance(parsed, dict):
            return parsed
    except json.JSONDecodeError:
        pass
    match = re.search(r"\{.*\}", content, flags=re.DOTALL)
    if match:
        parsed = json.loads(match.group(0))
        if isinstance(parsed, dict):
            return parsed
    raise ValueError("The AI did not return valid structured JSON. Try a more specific question or another local model.")


def _call_ollama(base_url: str, model: str, messages: list[dict[str, str]], schema: dict[str, Any], timeout: int = 180) -> dict[str, Any]:
    base_url = validate_local_ollama_url(base_url)
    if not model or len(model) > 160:
        raise ValueError("Choose a valid installed local Ollama model.")
    payload = {
        "model": model, "messages": messages, "stream": False, "format": schema,
        "options": {"temperature": 0, "num_ctx": 8192},
    }
    response = requests.post(f"{base_url.rstrip('/')}/api/chat", json=payload, timeout=timeout)
    response.raise_for_status()
    body = response.json()
    content = body.get("message", {}).get("content", "")
    return _extract_json(content)


def _validate_read_only_sql(sql: str, allowed_tables: set[str]) -> str:
    sql = sql.strip().rstrip(";").strip()
    if not sql:
        raise ValueError("The AI did not produce a SQL query.")
    statements = duckdb.extract_statements(sql)
    if len(statements) != 1 or statements[0].type != duckdb.StatementType.SELECT:
        raise ValueError("Safety check blocked this query. Only one read-only SELECT query is allowed.")
    try:
        tree = sqlglot.parse_one(sql, read="duckdb")
    except Exception as exc:
        raise ValueError(f"The generated SQL could not be parsed safely: {exc}") from exc
    if not isinstance(tree, exp.Select):
        raise ValueError("Safety check blocked a query that is not a SELECT statement.")
    cte_names = {cte.alias_or_name.casefold() for cte in tree.find_all(exp.CTE)}
    allowed = {name.casefold() for name in allowed_tables} | cte_names
    for table in tree.find_all(exp.Table):
        # Only plain identifiers matching selected in-memory datasets or CTEs are permitted.
        if not isinstance(table.this, exp.Identifier) or table.db or table.catalog:
            raise ValueError("Safety check blocked a table function or external/schema-qualified table reference.")
        if table.name.casefold() not in allowed:
            raise ValueError(f"Safety check blocked access to a table not selected for analysis: {table.name}")
    blocked_functions = {
        "read_csv", "read_csv_auto", "read_parquet", "read_json", "read_json_auto",
        "read_ndjson", "read_ndjson_auto", "read_text", "read_blob", "read_file",
        "read_binary", "read_xlsx", "glob", "parquet_scan", "csv_scan", "sqlite_scan",
        "postgres_scan", "mysql_scan", "http_get", "http_post", "httpfs",
        "load_extension", "query", "query_table", "query_table_function", "sniff_csv",
    }
    for function in tree.find_all(exp.Anonymous):
        if str(function.this).casefold() in blocked_functions:
            raise ValueError("Safety check blocked a file, network, extension, or dynamic-query function.")
    return sql


def _run_read_only_query(datasets: dict[str, pd.DataFrame], sql: str) -> pd.DataFrame:
    table_names = _table_name_map(datasets)
    sql = _validate_read_only_sql(sql, set(table_names.values()))
    # External file/network access is disabled at the DuckDB connection level as a second safeguard.
    connection = duckdb.connect(database=":memory:", config={"enable_external_access": "false", "threads": "2"})
    try:
        for original_name, frame in datasets.items():
            table = table_names[original_name]
            connection.register(table, frame)
        wrapped = f"SELECT * FROM ({sql}) AS _databridge_result LIMIT {MAX_RESULT_ROWS}"
        return connection.execute(wrapped).fetchdf()
    finally:
        connection.close()


def ask_data(
    datasets: dict[str, pd.DataFrame], question: str, model: str,
    base_url: str = DEFAULT_OLLAMA_URL
) -> dict[str, Any]:
    if not datasets:
        raise ValueError("Select at least one dataset first.")
    if not question.strip():
        raise ValueError("Enter a question for the AI analyst.")
    base_url = validate_local_ollama_url(base_url)
    context = _schema_context(datasets)
    sql_schema = {
        "type": "object",
        "properties": {"sql": {"type": "string"}, "notes": {"type": "string"}},
        "required": ["sql", "notes"],
    }
    system = (
        "You are a careful business data analyst. Generate one DuckDB-compatible, read-only SQL SELECT query only. "
        "Available tables and sample rows are supplied as JSON. Table names are the values in each 'table' field. "
        "Use exact column names. Never invent columns. Do not write, modify, delete, attach, copy, export, or access files/network. "
        "Never produce more than one statement. If the requested metric cannot be calculated from available columns, return sql as an empty string and explain the missing fields in notes. "
        "For reorder suggestions, distinguish historical sales from actual stock/on-order quantities; do not claim a stockout or reorder amount unless the data supports it. "
        "Return only the requested JSON object."
    )
    generated = _call_ollama(
        base_url, model,
        [{"role": "system", "content": system}, {"role": "user", "content": f"DATA CATALOG:\n{context}\n\nQUESTION:\n{question}"}],
        sql_schema,
    )
    sql = str(generated.get("sql", "")).strip()
    notes = str(generated.get("notes", "")).strip()
    if not sql:
        return {"sql": "", "notes": notes or "The selected data does not contain enough information to answer this question.", "result": pd.DataFrame(), "answer": ""}
    result = _run_read_only_query(datasets, sql)
    preview = result.head(100).to_dict(orient="records")
    answer_schema = {"type": "object", "properties": {"answer": {"type": "string"}}, "required": ["answer"]}
    answer_system = (
        "Explain the query results clearly and conservatively for a small business manager. "
        "Use only the supplied result rows and SQL. State limitations, avoid unsupported predictions, and do not invent currency or units. "
        "If the result is empty, say so. Return JSON with one 'answer' string."
    )
    try:
        explained = _call_ollama(
            base_url, model,
            [{"role": "system", "content": answer_system},
             {"role": "user", "content": json.dumps({"question": question, "sql": sql, "result_rows": preview}, ensure_ascii=False, default=str)[:18_000]}],
            answer_schema, timeout=180,
        )
        answer = str(explained.get("answer", "")).strip()
    except Exception:
        answer = "The query ran successfully. Review the result table below; the explanation step was unavailable."
    if notes:
        answer = f"{answer}\n\nAI notes: {notes}" if answer else notes
    if len(result) == MAX_RESULT_ROWS:
        answer += f"\n\nShowing the first {MAX_RESULT_ROWS} rows only."
    return {"sql": sql, "notes": notes, "result": result, "answer": answer}
