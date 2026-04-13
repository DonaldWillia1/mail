from __future__ import annotations

import re
import sqlite3
from collections.abc import Mapping
from dataclasses import dataclass
from typing import Any, Iterable, Optional
from urllib.parse import urlparse

from outlook_web import config

try:
    import psycopg2
except Exception:  # pragma: no cover - optional dependency
    psycopg2 = None


INTEGRITY_ERROR_CLASSES = tuple(
    exc
    for exc in (
        sqlite3.IntegrityError,
        getattr(psycopg2, "IntegrityError", None),
    )
    if exc is not None
)

_POSTGRES_SCHEMES = {"postgres", "postgresql", "cockroach", "cockroachdb"}
_RETURNING_ID_TABLES = {"accounts", "groups", "schema_migrations", "tags"}
_OR_REPLACE_CONFLICT_COLUMNS = {
    "settings": ("key",),
    "temp_email_messages": ("email_address", "message_id"),
    "temp_email_messages_v2": ("email_address", "message_id"),
}
_NOOP_SQL_PATTERNS = (
    re.compile(r"^\s*PRAGMA\s+foreign_keys\s*=\s*ON\s*$", re.IGNORECASE),
    re.compile(r"^\s*PRAGMA\s+busy_timeout\s*=\s*\d+\s*$", re.IGNORECASE),
    re.compile(r"^\s*PRAGMA\s+journal_mode\s*=\s*WAL\s*$", re.IGNORECASE),
    re.compile(r"^\s*PRAGMA\s+synchronous\s*=\s*NORMAL\s*$", re.IGNORECASE),
    re.compile(r"^\s*BEGIN\s+IMMEDIATE\s*$", re.IGNORECASE),
)
_PRAGMA_TABLE_INFO_RE = re.compile(
    r"^\s*PRAGMA\s+table_info\((?:'|\")?([A-Za-z_][A-Za-z0-9_]*)(?:'|\")?\)\s*$",
    re.IGNORECASE,
)
_PRAGMA_INDEX_LIST_RE = re.compile(
    r"^\s*PRAGMA\s+index_list\((?:'|\")?([A-Za-z_][A-Za-z0-9_]*)(?:'|\")?\)\s*$",
    re.IGNORECASE,
)
_SQLITE_MASTER_NAME_RE = re.compile(
    r"^\s*SELECT\s+name\s+FROM\s+sqlite_master\s+WHERE\s+type\s*=\s*'(?P<type>table|index)'\s+AND\s+name\s*=\s*'(?P<name>[^']+)'\s*$",
    re.IGNORECASE,
)
_SQLITE_MASTER_SQL_RE = re.compile(
    r"^\s*SELECT\s+sql\s+FROM\s+sqlite_master\s+WHERE\s+type\s*=\s*'table'\s+AND\s+name\s*=\s*'(?P<name>[^']+)'\s*$",
    re.IGNORECASE,
)


def _normalize_database_url(database_url: str) -> str:
    normalized = str(database_url or "").strip()
    if not normalized:
        return normalized
    parsed = urlparse(normalized)
    if parsed.scheme.lower() in {"cockroach", "cockroachdb"}:
        normalized = "postgresql" + normalized[normalized.find("://") :]
    return normalized


def get_database_backend_name() -> str:
    database_url = config.get_database_url()
    if not database_url:
        return "sqlite"
    scheme = urlparse(_normalize_database_url(database_url)).scheme.lower()
    if scheme in _POSTGRES_SCHEMES:
        return "postgres"
    if scheme == "sqlite":
        return "sqlite"
    return "sqlite"


def is_postgres_backend() -> bool:
    return get_database_backend_name() == "postgres"


def is_sqlite_backend() -> bool:
    return not is_postgres_backend()


def get_database_target(database_path: Optional[str] = None) -> str:
    if is_postgres_backend():
        return _normalize_database_url(config.get_database_url() or "")
    return database_path or config.get_database_path()


def get_database_display_target(database_path: Optional[str] = None) -> str:
    target = get_database_target(database_path)
    if not target or not is_postgres_backend():
        return target

    parsed = urlparse(target)
    host = parsed.hostname or ""
    if parsed.port:
        host = f"{host}:{parsed.port}"
    if parsed.username:
        auth = f"{parsed.username}:***@"
    else:
        auth = ""
    return parsed._replace(netloc=f"{auth}{host}").geturl()


def create_connection(database_path: Optional[str] = None):
    if is_postgres_backend():
        database_url = _normalize_database_url(config.get_database_url() or "")
        if not database_url:
            raise RuntimeError("DATABASE_URL is required for PostgreSQL backend")
        if psycopg2 is None:
            raise RuntimeError(
                "PostgreSQL backend requires psycopg2-binary. "
                "Install dependencies with: pip install -r requirements.txt"
            )
        return PostgresConnection(database_url)

    path = database_path or config.get_database_path()
    conn = sqlite3.connect(path, timeout=30)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute("PRAGMA foreign_keys = ON")
    except Exception:
        pass
    try:
        conn.execute("PRAGMA busy_timeout = 5000")
    except Exception:
        pass
    return conn


class CompatRow(Mapping[str, Any]):
    def __init__(self, columns: Iterable[str], values: Iterable[Any]):
        self._columns = tuple(columns)
        self._values = tuple(values)
        self._mapping = {name: self._values[idx] for idx, name in enumerate(self._columns)}

    def __getitem__(self, key: Any) -> Any:
        if isinstance(key, int):
            return self._values[key]
        return self._mapping[key]

    def __iter__(self):
        return iter(self._columns)

    def __len__(self) -> int:
        return len(self._columns)

    def get(self, key: Any, default: Any = None) -> Any:
        try:
            return self[key]
        except Exception:
            return default


@dataclass
class _QueryPlan:
    sql: str = ""
    params: Any = None
    append_returning_id: bool = False
    noop: bool = False


def _convert_qmark_placeholders(sql: str) -> str:
    result: list[str] = []
    in_single = False
    in_double = False
    for char in sql:
        if char == "'" and not in_double:
            in_single = not in_single
            result.append(char)
            continue
        if char == '"' and not in_single:
            in_double = not in_double
            result.append(char)
            continue
        if char == "?" and not in_single and not in_double:
            result.append("%s")
            continue
        result.append(char)
    return "".join(result)


def _extract_insert_table(sql: str) -> Optional[str]:
    match = re.match(r"^\s*INSERT\s+INTO\s+([A-Za-z_][A-Za-z0-9_]*)\b", sql, re.IGNORECASE)
    return match.group(1).lower() if match else None


def _translate_insert_or_replace(sql: str) -> str:
    match = re.match(
        r"^\s*INSERT\s+OR\s+REPLACE\s+INTO\s+([A-Za-z_][A-Za-z0-9_]*)\s*\((.*?)\)\s*(.*)$",
        sql,
        re.IGNORECASE | re.DOTALL,
    )
    if not match:
        return sql

    table_name = match.group(1)
    columns_sql = match.group(2)
    tail_sql = match.group(3).strip()
    conflict_columns = _OR_REPLACE_CONFLICT_COLUMNS.get(table_name.lower())
    if not conflict_columns:
        return re.sub(
            r"^\s*INSERT\s+OR\s+REPLACE\s+INTO",
            "INSERT INTO",
            sql,
            count=1,
            flags=re.IGNORECASE,
        )

    columns = [col.strip() for col in columns_sql.split(",") if col.strip()]
    update_columns = [
        col for col in columns if col.strip('"').strip().lower() not in set(conflict_columns)
    ]
    if not update_columns:
        return re.sub(
            r"^\s*INSERT\s+OR\s+REPLACE\s+INTO",
            "INSERT INTO",
            sql,
            count=1,
            flags=re.IGNORECASE,
        )

    assignments = ", ".join(f"{col} = EXCLUDED.{col}" for col in update_columns)
    conflict_target = ", ".join(conflict_columns)
    return (
        f"INSERT INTO {table_name} ({columns_sql}) {tail_sql} "
        f"ON CONFLICT ({conflict_target}) DO UPDATE SET {assignments}"
    )


def _translate_sql(sql: str, params: Any) -> _QueryPlan:
    normalized = (sql or "").strip().rstrip(";")
    if not normalized:
        return _QueryPlan(noop=True)

    upper_sql = normalized.upper()
    if upper_sql == "COMMIT":
        return _QueryPlan(sql="COMMIT")
    if upper_sql == "ROLLBACK":
        return _QueryPlan(sql="ROLLBACK")
    if upper_sql.startswith("SAVEPOINT ") or upper_sql.startswith("RELEASE SAVEPOINT "):
        return _QueryPlan(sql=normalized)

    for pattern in _NOOP_SQL_PATTERNS:
        if pattern.match(normalized):
            return _QueryPlan(noop=True)

    pragma_table_match = _PRAGMA_TABLE_INFO_RE.match(normalized)
    if pragma_table_match:
        table_name = pragma_table_match.group(1)
        return _QueryPlan(
            sql="""
                SELECT
                    c.ordinal_position - 1 AS cid,
                    c.column_name AS name,
                    UPPER(COALESCE(NULLIF(c.udt_name, ''), c.data_type)) AS type,
                    CASE WHEN c.is_nullable = 'NO' THEN 1 ELSE 0 END AS notnull,
                    c.column_default AS dflt_value,
                    CASE WHEN pk.column_name IS NULL THEN 0 ELSE 1 END AS pk
                FROM information_schema.columns c
                LEFT JOIN (
                    SELECT
                        kcu.table_schema,
                        kcu.table_name,
                        kcu.column_name
                    FROM information_schema.table_constraints tc
                    JOIN information_schema.key_column_usage kcu
                      ON tc.constraint_name = kcu.constraint_name
                     AND tc.table_schema = kcu.table_schema
                     AND tc.table_name = kcu.table_name
                    WHERE tc.constraint_type = 'PRIMARY KEY'
                ) pk
                  ON pk.table_schema = c.table_schema
                 AND pk.table_name = c.table_name
                 AND pk.column_name = c.column_name
                WHERE c.table_schema = current_schema()
                  AND c.table_name = %s
                ORDER BY c.ordinal_position
            """,
            params=(table_name,),
        )

    pragma_index_match = _PRAGMA_INDEX_LIST_RE.match(normalized)
    if pragma_index_match:
        table_name = pragma_index_match.group(1)
        return _QueryPlan(
            sql="""
                SELECT
                    ROW_NUMBER() OVER (ORDER BY indexname) - 1 AS seq,
                    indexname AS name,
                    CASE WHEN indexdef ILIKE 'CREATE UNIQUE INDEX%' THEN 1 ELSE 0 END AS unique,
                    'c' AS origin,
                    0 AS partial
                FROM pg_indexes
                WHERE schemaname = current_schema()
                  AND tablename = %s
                ORDER BY indexname
            """,
            params=(table_name,),
        )

    sqlite_master_name_match = _SQLITE_MASTER_NAME_RE.match(normalized)
    if sqlite_master_name_match:
        object_type = sqlite_master_name_match.group("type").lower()
        object_name = sqlite_master_name_match.group("name")
        if object_type == "table":
            return _QueryPlan(
                sql="""
                    SELECT table_name AS name
                    FROM information_schema.tables
                    WHERE table_schema = current_schema()
                      AND table_name = %s
                """,
                params=(object_name,),
            )
        return _QueryPlan(
            sql="""
                SELECT indexname AS name
                FROM pg_indexes
                WHERE schemaname = current_schema()
                  AND indexname = %s
            """,
            params=(object_name,),
        )

    sqlite_master_sql_match = _SQLITE_MASTER_SQL_RE.match(normalized)
    if sqlite_master_sql_match:
        table_name = sqlite_master_sql_match.group("name")
        if table_name == "temp_email_messages":
            return _QueryPlan(
                sql="""
                    SELECT CASE
                        WHEN EXISTS (
                            SELECT 1
                            FROM pg_indexes
                            WHERE schemaname = current_schema()
                              AND tablename = %s
                              AND indexdef ILIKE '%%UNIQUE%%'
                              AND REPLACE(indexdef, ' ', '') ILIKE '%%(email_address,message_id)%%'
                        )
                        THEN 'CREATE TABLE temp_email_messages (... UNIQUE(email_address, message_id))'
                        ELSE 'CREATE TABLE temp_email_messages (...)'
                    END AS sql
                """,
                params=(table_name,),
            )
        return _QueryPlan(
            sql="""
                SELECT 'CREATE TABLE ' || table_name || ' (...)' AS sql
                FROM information_schema.tables
                WHERE table_schema = current_schema()
                  AND table_name = %s
            """,
            params=(table_name,),
        )

    translated = normalized
    translated = re.sub(
        r"INTEGER\s+PRIMARY\s+KEY\s+AUTOINCREMENT",
        "INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY",
        translated,
        flags=re.IGNORECASE,
    )
    translated = re.sub(
        r"ON\s+([A-Za-z_][A-Za-z0-9_]*)\s*\(\s*([A-Za-z_][A-Za-z0-9_]*)\s+COLLATE\s+NOCASE\s*\)",
        r"ON \1(LOWER(\2))",
        translated,
        flags=re.IGNORECASE,
    )
    translated = re.sub(
        r"([A-Za-z0-9_.]+)\s*=\s*\?\s+COLLATE\s+NOCASE",
        r"LOWER(\1) = LOWER(?)",
        translated,
        flags=re.IGNORECASE,
    )
    translated = re.sub(r"\binstr\s*\(", "strpos(", translated, flags=re.IGNORECASE)

    if re.match(r"^\s*INSERT\s+OR\s+IGNORE\s+INTO\b", translated, re.IGNORECASE):
        translated = re.sub(
            r"^\s*INSERT\s+OR\s+IGNORE\s+INTO",
            "INSERT INTO",
            translated,
            count=1,
            flags=re.IGNORECASE,
        )
        translated = f"{translated} ON CONFLICT DO NOTHING"
    elif re.match(r"^\s*INSERT\s+OR\s+REPLACE\s+INTO\b", translated, re.IGNORECASE):
        translated = _translate_insert_or_replace(translated)

    translated = _convert_qmark_placeholders(translated)

    insert_table = _extract_insert_table(translated)
    append_returning_id = (
        insert_table in _RETURNING_ID_TABLES
        and "RETURNING" not in translated.upper()
    )
    if append_returning_id:
        translated = f"{translated} RETURNING id"

    if isinstance(params, list):
        params = tuple(params)

    return _QueryPlan(
        sql=translated,
        params=params,
        append_returning_id=append_returning_id,
    )


class PostgresCursor:
    def __init__(self, connection: "PostgresConnection"):
        self._connection = connection
        self._cursor = connection._conn.cursor()
        self._prefetched_rows: list[tuple[Any, ...]] = []
        self.lastrowid: Optional[int] = None
        self.rowcount: int = -1

    @property
    def description(self):
        return self._cursor.description

    def _set_empty_result(self):
        self._prefetched_rows = []
        self.lastrowid = None
        self.rowcount = 0

    def execute(self, sql: str, params: Any = None):
        plan = _translate_sql(sql, params)
        if plan.noop:
            self._set_empty_result()
            return self

        upper_sql = plan.sql.strip().upper()
        if upper_sql == "COMMIT":
            self._connection._conn.commit()
            self._set_empty_result()
            return self
        if upper_sql == "ROLLBACK":
            self._connection._conn.rollback()
            self._set_empty_result()
            return self

        if plan.params is None:
            self._cursor.execute(plan.sql)
        else:
            self._cursor.execute(plan.sql, plan.params)

        self.rowcount = self._cursor.rowcount
        self.lastrowid = None
        self._prefetched_rows = []
        if plan.append_returning_id and self._cursor.description:
            row = self._cursor.fetchone()
            if row is not None:
                self._prefetched_rows = [row]
                try:
                    self.lastrowid = int(row[0])
                except Exception:
                    self.lastrowid = None
        return self

    def fetchone(self):
        if self._prefetched_rows:
            row = self._prefetched_rows.pop(0)
        else:
            row = self._cursor.fetchone()
        return self._wrap_row(row)

    def fetchall(self):
        rows = list(self._prefetched_rows)
        self._prefetched_rows = []
        rows.extend(self._cursor.fetchall())
        return [self._wrap_row(row) for row in rows]

    def close(self):
        self._cursor.close()

    def _wrap_row(self, row: Any):
        if row is None:
            return None
        if self._cursor.description is None:
            return row
        columns = [col.name if hasattr(col, "name") else col[0] for col in self._cursor.description]
        return CompatRow(columns, row)


class PostgresConnection:
    def __init__(self, database_url: str):
        self._conn = psycopg2.connect(_normalize_database_url(database_url))
        self.row_factory = CompatRow

    def cursor(self) -> PostgresCursor:
        return PostgresCursor(self)

    def execute(self, sql: str, params: Any = None) -> PostgresCursor:
        cursor = self.cursor()
        cursor.execute(sql, params)
        return cursor

    def commit(self):
        self._conn.commit()

    def rollback(self):
        self._conn.rollback()

    def close(self):
        self._conn.close()

    def __getattr__(self, item: str):
        return getattr(self._conn, item)
