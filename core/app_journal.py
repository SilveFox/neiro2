# -*- coding: utf-8 -*-
"""Application journal: startup, visits, request duration, timeouts."""
from __future__ import annotations

import sqlite3
import threading
from contextvars import ContextVar
from datetime import datetime
from typing import Any

from core import config

_LOCK = threading.Lock()
_READY = False
_IN_REQUEST: ContextVar[bool] = ContextVar("journal_in_request", default=False)
_NOTE: ContextVar[str] = ContextVar("journal_note", default="")

_MAX_ROWS = 5000
_SKIP_PREFIXES = ("/static", "/favicon")
_SKIP_EXACT = {"/api/journal"}


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _connect() -> sqlite3.Connection:
    path = config.APP_JOURNAL_DB
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path), timeout=5, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    global _READY
    if _READY:
        return
    with _LOCK:
        if _READY:
            return
        conn = _connect()
        try:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS journal (
                    id INTEGER PRIMARY KEY,
                    ts TEXT NOT NULL,
                    kind TEXT NOT NULL,
                    message TEXT NOT NULL DEFAULT '',
                    method TEXT NOT NULL DEFAULT '',
                    path TEXT NOT NULL DEFAULT '',
                    status INTEGER,
                    duration_ms INTEGER,
                    client TEXT NOT NULL DEFAULT ''
                )
                """
            )
            conn.execute("CREATE INDEX IF NOT EXISTS idx_journal_ts ON journal(ts)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_journal_kind ON journal(kind)")
            conn.commit()
        finally:
            conn.close()
        _READY = True


def record(
    kind: str,
    message: str = "",
    *,
    method: str = "",
    path: str = "",
    status: int | None = None,
    duration_ms: int | None = None,
    client: str = "",
) -> None:
    """Append one journal row. Failures must not break the request."""
    try:
        init_db()
        with _LOCK:
            conn = _connect()
            try:
                conn.execute(
                    """
                    INSERT INTO journal (ts, kind, message, method, path, status, duration_ms, client)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        _now(),
                        str(kind or "request")[:32],
                        str(message or "")[:500],
                        str(method or "")[:12],
                        str(path or "")[:240],
                        None if status is None else int(status),
                        None if duration_ms is None else int(duration_ms),
                        str(client or "")[:80],
                    ),
                )
                conn.execute(
                    """
                    DELETE FROM journal
                    WHERE id < (
                        SELECT MIN(id) FROM (
                            SELECT id FROM journal ORDER BY id DESC LIMIT ?
                        )
                    )
                    """,
                    (_MAX_ROWS,),
                )
                conn.commit()
            finally:
                conn.close()
    except Exception:
        return


def begin_request() -> tuple[Any, Any]:
    return _IN_REQUEST.set(True), _NOTE.set("")


def end_request(tokens: tuple[Any, Any]) -> None:
    in_token, note_token = tokens
    _IN_REQUEST.reset(in_token)
    _NOTE.reset(note_token)


def note_timeout(message: str) -> None:
    """Mark the current request as a timeout, or write a row if no request is open."""
    text = str(message or "Таймаут")[:500]
    _NOTE.set(text)
    if not _IN_REQUEST.get():
        record("timeout", text)


def skip_path(path: str) -> bool:
    clean = path.split("?", 1)[0]
    if clean in _SKIP_EXACT:
        return True
    return any(clean.startswith(prefix) for prefix in _SKIP_PREFIXES)


def finish_request(
    *,
    method: str,
    path: str,
    status: int | None,
    duration_ms: int,
    client: str = "",
    error: str = "",
) -> None:
    clean = path.split("?", 1)[0] or "/"
    if skip_path(clean):
        return
    note = _NOTE.get()
    if note or _looks_like_timeout(error) or status == 504:
        kind = "timeout"
        message = note or error or "Таймаут запроса"
    elif error or (status is not None and status >= 500):
        kind = "error"
        message = error or f"HTTP {status}"
    elif method.upper() == "GET" and clean == "/":
        kind = "visit"
        message = "Открыта страница"
    else:
        kind = "request"
        message = ""
    record(
        kind,
        message,
        method=method.upper(),
        path=clean,
        status=status,
        duration_ms=max(0, int(duration_ms)),
        client=client,
    )


def _looks_like_timeout(text: str) -> bool:
    folded = str(text or "").casefold()
    return "таймаут" in folded or "timeout" in folded or "timed out" in folded


def list_entries(kind: str = "", limit: int = 300) -> list[dict[str, Any]]:
    init_db()
    cap = max(1, min(int(limit), 1000))
    wanted = str(kind or "").strip()
    conn = _connect()
    try:
        if wanted:
            rows = conn.execute(
                """
                SELECT id, ts, kind, message, method, path, status, duration_ms, client
                FROM journal
                WHERE kind = ?
                ORDER BY id DESC
                LIMIT ?
                """,
                (wanted, cap),
            ).fetchall()
        else:
            rows = conn.execute(
                """
                SELECT id, ts, kind, message, method, path, status, duration_ms, client
                FROM journal
                ORDER BY id DESC
                LIMIT ?
                """,
                (cap,),
            ).fetchall()
    finally:
        conn.close()
    return [dict(row) for row in rows]
