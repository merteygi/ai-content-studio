from __future__ import annotations

import sqlite3
import uuid
from datetime import datetime
from typing import Any

import pandas as pd

from .settings import HISTORY_DB, MODEL_INFO


def estimated_cost(prompt_tokens: int, completion_tokens: int, model: str) -> float:
    rates = MODEL_INFO[model]
    return round(
        (
            prompt_tokens * rates["input_per_million"]
            + completion_tokens * rates["output_per_million"]
        )
        / 1_000_000,
        7,
    )


def history_connection():
    HISTORY_DB.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(HISTORY_DB), timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout = 15000")
    conn.execute("PRAGMA journal_mode = WAL")
    return conn


def _insert_history_row(conn, record: dict[str, Any]):
    """Insert into the original dashboard history schema plus new metadata."""
    values = {
        "request_id": record.get("request_id") or str(uuid.uuid4()),
        "created_at": record.get("created_at")
        or datetime.now().isoformat(timespec="seconds"),
        "sku": record.get("sku") or "",
        "product_title": record.get("product_title") or "",
        "model": record.get("model") or "unknown",
        "input_tokens": int(record.get("input_tokens") or 0),
        "output_tokens": int(record.get("output_tokens") or 0),
        "total_tokens": int(record.get("total_tokens") or 0),
        "estimated_cost_usd": float(record.get("estimated_cost_usd") or 0),
        "duration_seconds": float(record.get("duration_seconds") or 0),
        "prompt": record.get("prompt") or "",
        "generated_text": record.get("generated_text") or "",
        "batch_id": record.get("batch_id"),
        "product_id": record.get("product_id"),
        "workflow": record.get("workflow"),
        "language": record.get("language"),
    }
    conn.execute(
        """
        INSERT OR IGNORE INTO generation_history (
            request_id, created_at, sku, product_title, model,
            input_tokens, output_tokens, total_tokens, estimated_cost_usd,
            duration_seconds, prompt, generated_text,
            batch_id, product_id, workflow, language
        ) VALUES (
            :request_id, :created_at, :sku, :product_title, :model,
            :input_tokens, :output_tokens, :total_tokens, :estimated_cost_usd,
            :duration_seconds, :prompt, :generated_text,
            :batch_id, :product_id, :workflow, :language
        )
    """,
        values,
    )


def initialize_history():
    with history_connection() as conn:
        # This is the original history table. Existing rows remain intact.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS generation_history (
                request_id TEXT PRIMARY KEY,
                created_at TEXT NOT NULL,
                sku TEXT,
                product_title TEXT,
                model TEXT NOT NULL,
                input_tokens INTEGER NOT NULL,
                output_tokens INTEGER NOT NULL,
                total_tokens INTEGER NOT NULL,
                estimated_cost_usd REAL NOT NULL,
                duration_seconds REAL NOT NULL,
                prompt TEXT NOT NULL,
                generated_text TEXT NOT NULL,
                batch_id TEXT,
                product_id INTEGER,
                workflow TEXT,
                language TEXT
            )
        """)
        existing_columns = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(generation_history)").fetchall()
        }
        optional_columns = {
            "batch_id": "TEXT",
            "product_id": "INTEGER",
            "workflow": "TEXT",
            "language": "TEXT",
        }
        for column, column_type in optional_columns.items():
            if column not in existing_columns:
                conn.execute(
                    f"ALTER TABLE generation_history ADD COLUMN {column} {column_type}"
                )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_history_date ON generation_history(created_at)"
        )


def save_history(record: dict[str, Any]):
    with history_connection() as conn:
        _insert_history_row(conn, record)


def read_history() -> pd.DataFrame:
    with history_connection() as conn:
        return pd.read_sql_query(
            "SELECT * FROM generation_history ORDER BY created_at DESC", conn
        )
