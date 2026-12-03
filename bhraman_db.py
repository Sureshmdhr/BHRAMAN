import sqlite3
from pathlib import Path
from typing import Dict, List, Tuple

WORKSPACE = Path(__file__).resolve().parent
DB_PATH = WORKSPACE / "bhraman.db"

DEFAULT_RATES = {
    "कम्प्युटर अधिकृत": 1600,
    "सर्भेक्षक": 1200,
    "अमिन": 1200,
    "नापी अधिकृत": 1600,
}

SCHEMA = """
CREATE TABLE IF NOT EXISTS offices (
    code TEXT,
    number INTEGER,
    name_ne TEXT NOT NULL,
    name_en TEXT
);
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL UNIQUE,
    employee_code TEXT,
    designation TEXT,
    office TEXT,
    address TEXT,
    updated_at TEXT DEFAULT (datetime('now'))
);
"""


def connect() -> sqlite3.Connection:
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    return connection


def init() -> None:
    connection = connect()
    try:
        connection.executescript(SCHEMA)
        count = connection.execute("SELECT COUNT(*) FROM offices").fetchone()[0]
        if count == 0:
            from office_seed import OFFICES

            connection.executemany(
                "INSERT INTO offices (code, number, name_ne, name_en) VALUES (?, ?, ?, ?)",
                OFFICES,
            )
        connection.commit()
    finally:
        connection.close()


def get_offices() -> List[Tuple[str, int, str, str]]:
    connection = connect()
    try:
        rows = connection.execute(
            "SELECT code, number, name_ne, name_en FROM offices ORDER BY name_ne"
        ).fetchall()
        return [(row["code"], row["number"], row["name_ne"], row["name_en"]) for row in rows]
    finally:
        connection.close()


def get_users() -> List[Dict[str, str]]:
    connection = connect()
    try:
        rows = connection.execute(
            "SELECT name, employee_code, designation, office, address "
            "FROM users ORDER BY name"
        ).fetchall()
        return [
            {
                "name": row["name"] or "",
                "employee_code": row["employee_code"] or "",
                "designation": row["designation"] or "",
                "office": row["office"] or "",
                "address": row["address"] or "",
            }
            for row in rows
        ]
    finally:
        connection.close()


def save_user(
    name: str,
    employee_code: str,
    designation: str,
    office: str,
    address: str,
) -> None:
    connection = connect()
    try:
        connection.execute(
            "INSERT INTO users (name, employee_code, designation, office, address, updated_at) "
            "VALUES (?, ?, ?, ?, ?, datetime('now')) "
            "ON CONFLICT(name) DO UPDATE SET "
            "employee_code=excluded.employee_code, "
            "designation=excluded.designation, "
            "office=excluded.office, "
            "address=excluded.address, "
            "updated_at=datetime('now')",
            (name, employee_code, designation, office, address),
        )
        connection.commit()
    finally:
        connection.close()


def delete_user(name: str) -> None:
    connection = connect()
    try:
        connection.execute("DELETE FROM users WHERE name = ?", (name,))
        connection.commit()
    finally:
        connection.close()