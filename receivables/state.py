"""SQLite delivery journal preventing duplicate Telegram notifications."""

from __future__ import annotations

import sqlite3
from datetime import datetime, timezone
from pathlib import Path
from typing import Literal

DeliveryStatus = Literal["sending", "sent", "failed"]


class DeliveryStateStore:
    """Persistent SQLite store tracking daily notification status per recipient."""

    def __init__(self, db_path: Path) -> None:
        """Initialize the SQLite database and create schema if needed.

        Args:
            db_path: Path to the SQLite database file (e.g. out/state.db).
        """
        self._db_path = db_path
        self._db_path.parent.mkdir(parents=True, exist_ok=True)
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS deliveries (
                    run_date TEXT NOT NULL,
                    recipient TEXT NOT NULL,
                    status TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (run_date, recipient)
                )
                """
            )

    def _connect(self) -> sqlite3.Connection:
        """Open a SQLite connection."""
        return sqlite3.connect(self._db_path)

    def get_status(self, run_date: str, recipient: str) -> DeliveryStatus | None:
        """Return current delivery status for (run_date, recipient) or None."""
        with self._connect() as conn:
            row = conn.execute(
                "SELECT status FROM deliveries WHERE run_date = ? AND recipient = ?",
                (run_date, recipient),
            ).fetchone()
        if row is None:
            return None
        return row[0]  # type: ignore[return-value]

    def mark_status(self, run_date: str, recipient: str, status: DeliveryStatus) -> None:
        """Upsert delivery status with UTC timestamp."""
        now_iso = datetime.now(timezone.utc).isoformat()
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO deliveries (run_date, recipient, status, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(run_date, recipient) DO UPDATE SET
                    status = excluded.status,
                    updated_at = excluded.updated_at
                """,
                (run_date, recipient, status, now_iso),
            )