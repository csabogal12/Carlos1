"""
SQLite database module for expense tracking.
Stores expenses by category with amount, description, date, and raw message.
"""

import sqlite3
import os
from datetime import datetime
from typing import Optional
from contextlib import contextmanager

DB_PATH = os.environ.get("DB_PATH", "expenses.db")


@contextmanager
def get_db():
    """Context manager for database connections."""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db():
    """Create tables if they don't exist."""
    with get_db() as conn:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS expenses (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                amount      REAL    NOT NULL,
                currency    TEXT    NOT NULL DEFAULT 'COP',
                category    TEXT    NOT NULL,
                subcategory TEXT,
                description TEXT    NOT NULL,
                raw_message TEXT    NOT NULL,
                phone       TEXT,
                recorded_at TEXT    NOT NULL,
                expense_date TEXT   NOT NULL
            );

            CREATE TABLE IF NOT EXISTS categories (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                name        TEXT    NOT NULL UNIQUE,
                emoji       TEXT    NOT NULL DEFAULT '💰',
                description TEXT
            );

            CREATE INDEX IF NOT EXISTS idx_expenses_category   ON expenses(category);
            CREATE INDEX IF NOT EXISTS idx_expenses_date       ON expenses(expense_date);
            CREATE INDEX IF NOT EXISTS idx_expenses_recorded   ON expenses(recorded_at);
        """)

        # Seed default categories
        default_categories = [
            ("Alimentación",     "🍽️",  "Restaurantes, supermercado, comida"),
            ("Transporte",       "🚗",  "Gasolina, taxi, Uber, bus, parqueadero"),
            ("Salud",            "💊",  "Médico, farmacia, exámenes"),
            ("Entretenimiento",  "🎬",  "Cine, streaming, eventos, diversión"),
            ("Hogar",            "🏠",  "Servicios, arriendo, reparaciones"),
            ("Ropa",             "👕",  "Ropa, calzado, accesorios"),
            ("Educación",        "📚",  "Cursos, libros, universidades"),
            ("Tecnología",       "💻",  "Celular, computador, software, internet"),
            ("Trabajo",          "💼",  "Gastos laborales, herramientas"),
            ("Ahorros",          "💰",  "Ahorro, inversiones"),
            ("Otros",            "📦",  "Gastos no categorizados"),
        ]
        conn.executemany(
            "INSERT OR IGNORE INTO categories (name, emoji, description) VALUES (?, ?, ?)",
            default_categories,
        )

    print(f"✅ Base de datos inicializada: {os.path.abspath(DB_PATH)}")


def save_expense(
    amount: float,
    currency: str,
    category: str,
    description: str,
    raw_message: str,
    phone: Optional[str] = None,
    subcategory: Optional[str] = None,
    expense_date: Optional[str] = None,
) -> int:
    """Insert an expense and return its ID."""
    now = datetime.now().isoformat()
    if not expense_date:
        expense_date = datetime.now().strftime("%Y-%m-%d")

    with get_db() as conn:
        cursor = conn.execute(
            """
            INSERT INTO expenses
                (amount, currency, category, subcategory, description,
                 raw_message, phone, recorded_at, expense_date)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (amount, currency, category, subcategory, description,
             raw_message, phone, now, expense_date),
        )
        return cursor.lastrowid


def get_summary(period: str = "month") -> list[dict]:
    """
    Return total expenses grouped by category for the given period.
    period: 'today' | 'week' | 'month' | 'year'
    """
    date_filter = {
        "today": "date(expense_date) = date('now')",
        "week":  "expense_date >= date('now', '-7 days')",
        "month": "strftime('%Y-%m', expense_date) = strftime('%Y-%m', 'now')",
        "year":  "strftime('%Y', expense_date) = strftime('%Y', 'now')",
    }.get(period, "strftime('%Y-%m', expense_date) = strftime('%Y-%m', 'now')")

    with get_db() as conn:
        rows = conn.execute(
            f"""
            SELECT
                e.category,
                c.emoji,
                COUNT(*)        AS count,
                SUM(e.amount)   AS total,
                e.currency
            FROM expenses e
            LEFT JOIN categories c ON c.name = e.category
            WHERE {date_filter}
            GROUP BY e.category, e.currency
            ORDER BY total DESC
            """,
        ).fetchall()
        return [dict(r) for r in rows]


def get_recent_expenses(limit: int = 10) -> list[dict]:
    """Return the most recent expenses."""
    with get_db() as conn:
        rows = conn.execute(
            """
            SELECT id, amount, currency, category, description, expense_date, recorded_at
            FROM expenses
            ORDER BY recorded_at DESC
            LIMIT ?
            """,
            (limit,),
        ).fetchall()
        return [dict(r) for r in rows]


def get_categories() -> list[dict]:
    """Return all categories."""
    with get_db() as conn:
        rows = conn.execute(
            "SELECT name, emoji, description FROM categories ORDER BY name"
        ).fetchall()
        return [dict(r) for r in rows]


def delete_expense(expense_id: int) -> bool:
    """Delete an expense by ID. Returns True if deleted."""
    with get_db() as conn:
        cursor = conn.execute("DELETE FROM expenses WHERE id = ?", (expense_id,))
        return cursor.rowcount > 0
