"""
FastAPI backend for the WhatsApp expense agent.
Receives messages from the WhatsApp connector, processes them with Claude,
and stores expenses in SQLite.

Endpoints:
  POST /message          → process incoming WhatsApp message
  GET  /summary          → expense summary (period: today/week/month/year)
  GET  /expenses         → recent expenses list
  GET  /categories       → available categories
  DELETE /expenses/{id}  → delete an expense
  GET  /health           → health check
"""

import os
from datetime import datetime
from typing import Optional

from dotenv import load_dotenv
load_dotenv(dotenv_path=os.path.join(os.path.dirname(__file__), '..', '.env'))

from fastapi import FastAPI, HTTPException, Query
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

from database import init_db, save_expense, get_summary, get_recent_expenses, get_categories, delete_expense
from agent import parse_expense, generate_summary_message

# ── App setup ──────────────────────────────────────────────────────────────

app = FastAPI(
    title="WhatsApp Expense Agent",
    description="Agente de gastos personales con IA",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# Initialize database on startup
@app.on_event("startup")
async def startup():
    init_db()
    print("🚀 Servidor de gastos iniciado")


# ── Request/Response models ────────────────────────────────────────────────

class IncomingMessage(BaseModel):
    text: str
    phone: Optional[str] = None
    timestamp: Optional[int] = None
    message_id: Optional[str] = None


class MessageResponse(BaseModel):
    success: bool
    reply: Optional[str]
    expense_id: Optional[int] = None
    category: Optional[str] = None
    amount: Optional[float] = None


# ── Helpers ────────────────────────────────────────────────────────────────

COMMANDS = {
    "/resumen":       "month",
    "/resumen mes":   "month",
    "/resumen semana":"week",
    "/resumen hoy":   "today",
    "/resumen año":   "year",
    "/ayuda":         None,
    "/help":          None,
}

HELP_TEXT = (
    "🤖 *Agente de Gastos — Comandos*\n\n"
    "Escribe cualquier gasto en lenguaje natural:\n"
    "  • _Almuerzo 25000_\n"
    "  • _Taxi al aeropuerto $45.000_\n"
    "  • _Netflix USD 15.99_\n"
    "  • _Gasté 120k en mercado ayer_\n\n"
    "📊 *Consultas:*\n"
    "  /resumen — resumen del mes\n"
    "  /resumen semana — resumen semanal\n"
    "  /resumen hoy — gastos de hoy\n"
    "  /resumen año — resumen anual\n\n"
    "❓ /ayuda — muestra este mensaje"
)


def _handle_command(text: str) -> Optional[str]:
    """If the message is a command, handle it and return the reply. Else None."""
    lower = text.strip().lower()

    if lower in ("/ayuda", "/help"):
        return HELP_TEXT

    for cmd, period in COMMANDS.items():
        if lower == cmd and period is not None:
            summary = get_summary(period)
            return generate_summary_message(summary, period)

    return None


# ── Endpoints ──────────────────────────────────────────────────────────────

@app.get("/health")
async def health():
    return {"status": "ok", "timestamp": datetime.now().isoformat()}


@app.post("/message", response_model=MessageResponse)
async def process_message(msg: IncomingMessage):
    """
    Main endpoint. Receives a WhatsApp message, determines if it's an expense
    or a command, and responds accordingly.
    """
    text = msg.text.strip()
    if not text:
        return MessageResponse(success=False, reply=None)

    # 1. Check for slash commands first
    command_reply = _handle_command(text)
    if command_reply is not None:
        return MessageResponse(success=True, reply=command_reply)

    # 2. Parse as expense with Claude
    today = datetime.now().strftime("%Y-%m-%d")
    result = parse_expense(text, today=today)

    # 3. If not an expense (greeting, random text), return no reply
    if not result.parsed or not result.parsed.is_expense:
        # Still reply with help hint if it's not an expense
        hint = (
            "💡 Escríbeme tus gastos en lenguaje natural. "
            "Ejemplo: _Almuerzo 25000_ o escribe /ayuda"
        )
        return MessageResponse(success=False, reply=hint if not result.parsed else None)

    # 4. If needs clarification
    if result.parsed.clarification:
        return MessageResponse(success=False, reply=result.reply)

    # 5. Save to database
    if result.success and result.parsed:
        expense_id = save_expense(
            amount=result.parsed.amount,
            currency=result.parsed.currency,
            category=result.parsed.category,
            description=result.parsed.description,
            raw_message=text,
            phone=msg.phone,
            subcategory=result.parsed.subcategory,
            expense_date=result.parsed.expense_date,
        )
        return MessageResponse(
            success=True,
            reply=result.reply,
            expense_id=expense_id,
            category=result.parsed.category,
            amount=result.parsed.amount,
        )

    return MessageResponse(success=False, reply=result.reply)


@app.get("/summary")
async def summary(period: str = Query("month", pattern="^(today|week|month|year)$")):
    """Return expense summary grouped by category for the given period."""
    data = get_summary(period)
    total = sum(r["total"] for r in data)
    return {
        "period": period,
        "total": total,
        "categories": data,
    }


@app.get("/expenses")
async def expenses(limit: int = Query(20, ge=1, le=100)):
    """Return the most recent expenses."""
    return {"expenses": get_recent_expenses(limit)}


@app.get("/categories")
async def categories():
    """Return all available expense categories."""
    return {"categories": get_categories()}


@app.delete("/expenses/{expense_id}")
async def remove_expense(expense_id: int):
    """Delete an expense by ID."""
    deleted = delete_expense(expense_id)
    if not deleted:
        raise HTTPException(status_code=404, detail="Gasto no encontrado")
    return {"success": True, "deleted_id": expense_id}
