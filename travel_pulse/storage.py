from __future__ import annotations

import sqlite3
from dataclasses import dataclass
from datetime import datetime, timezone
from zoneinfo import ZoneInfo
from pathlib import Path

import pandas as pd


@dataclass(frozen=True)
class Storage:
    path: Path
    _local_tz: ZoneInfo = ZoneInfo("America/Mexico_City")

    def connect(self) -> sqlite3.Connection:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(self.path)
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS snapshots (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                destino TEXT NOT NULL,
                precio REAL NOT NULL,
                tendencia_score REAL NOT NULL,
                oportunidad_score REAL NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS daily_usage (
                usage_day TEXT PRIMARY KEY,
                trend_queries INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        return conn

    def save_snapshot(self, frame: pd.DataFrame) -> None:
        if frame.empty:
            return
        now = datetime.now(timezone.utc).isoformat()
        with self.connect() as conn:
            for _, row in frame.iterrows():
                conn.execute(
                    """
                    INSERT INTO snapshots (created_at, destino, precio, tendencia_score, oportunidad_score)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        now,
                        row["Destino"],
                        float(row["Precio"]),
                        float(row["TendenciaScore"]),
                        float(row["OportunidadScore"]),
                    ),
                )
            conn.commit()

    def recent_snapshots(self, limit: int = 200) -> pd.DataFrame:
        with self.connect() as conn:
            rows = conn.execute(
                """
                SELECT created_at, destino, precio, tendencia_score, oportunidad_score
                FROM snapshots
                ORDER BY created_at DESC
                LIMIT ?
                """,
                (limit,),
            ).fetchall()
        return pd.DataFrame(
            rows,
            columns=["created_at", "destino", "precio", "tendencia_score", "oportunidad_score"],
        )

    def latest_prices(self, destinations: list[str]) -> dict[str, float]:
        if not destinations:
            return {}
        with self.connect() as conn:
            rows = conn.execute(
                """
                SELECT destino, precio
                FROM snapshots
                ORDER BY created_at DESC
                """
            ).fetchall()
        latest: dict[str, float] = {}
        for destino, precio in rows:
            if destino in destinations and destino not in latest:
                latest[destino] = float(precio)
            if len(latest) == len(destinations):
                break
        return latest

    def daily_trend_usage(self) -> int:
        today = datetime.now(self._local_tz).date().isoformat()
        with self.connect() as conn:
            row = conn.execute(
                "SELECT trend_queries FROM daily_usage WHERE usage_day = ?",
                (today,),
            ).fetchone()
        return int(row[0]) if row else 0

    def consume_trend_query(self, daily_limit: int) -> tuple[bool, int]:
        today = datetime.now(self._local_tz).date().isoformat()
        with self.connect() as conn:
            row = conn.execute(
                "SELECT trend_queries FROM daily_usage WHERE usage_day = ?",
                (today,),
            ).fetchone()
            used = int(row[0]) if row else 0
            if used >= daily_limit:
                return False, used

            next_used = used + 1
            conn.execute(
                """
                INSERT INTO daily_usage (usage_day, trend_queries)
                VALUES (?, ?)
                ON CONFLICT(usage_day) DO UPDATE SET trend_queries = excluded.trend_queries
                """,
                (today, next_used),
            )
            conn.commit()
        return True, next_used
