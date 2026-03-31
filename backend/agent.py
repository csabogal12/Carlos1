"""
Claude-powered expense agent.
Parses free-text expense messages and returns structured data.
Uses claude-opus-4-6 with adaptive thinking for best accuracy.
"""

import json
import re
import os
from datetime import datetime
from typing import Optional
import anthropic
from pydantic import BaseModel

# ── Pydantic models ────────────────────────────────────────────────────────

class ParsedExpense(BaseModel):
    amount: float
    currency: str          # "COP", "USD", "EUR", etc.
    category: str
    subcategory: Optional[str] = None
    description: str
    expense_date: str      # "YYYY-MM-DD"
    is_expense: bool       # False if the message is NOT an expense
    clarification: Optional[str] = None  # set when we need more info

class AgentResponse(BaseModel):
    parsed: Optional[ParsedExpense]
    reply: str             # WhatsApp reply text
    success: bool


# ── System prompt ──────────────────────────────────────────────────────────

SYSTEM_PROMPT = """Eres un asistente financiero personal que recibe mensajes de WhatsApp con gastos del usuario.
Tu trabajo es extraer la información del gasto y categorizarla.

CATEGORÍAS DISPONIBLES (úsalas exactamente como están escritas):
- Alimentación       → restaurantes, supermercado, comida, bebidas, domicilios
- Transporte         → gasolina, taxi, Uber, bus, parqueadero, peajes, vuelos
- Salud              → médico, farmacia, exámenes, consultas, seguros de salud
- Entretenimiento    → cine, streaming, Netflix/Spotify, eventos, bares, fiestas
- Hogar              → arriendo, servicios públicos, reparaciones, muebles, decoración
- Ropa               → ropa, zapatos, accesorios, joyería
- Educación          → cursos, libros, universidad, capacitaciones
- Tecnología         → celular, computador, software, internet, gadgets
- Trabajo            → gastos laborales, papelería, herramientas de trabajo
- Ahorros            → ahorro, inversiones, CDT, acciones
- Otros              → todo lo que no encaje en las anteriores

MONEDAS: Por defecto usa COP (pesos colombianos). Si el usuario escribe "$" asume COP.
Si escribe "usd", "dólares", "dollars" usa USD. Si escribe "eur" o "euros" usa EUR.

FORMATOS DE MONTO VÁLIDOS:
- "25000", "25.000", "25,000" → 25000
- "25k", "25K" → 25000
- "2.5M", "2500000" → 2500000
- "$150.000" → 150000
- "150 mil" → 150000

FECHA: Si el usuario no especifica fecha, usa hoy. Si dice "ayer" usa ayer. Si dice un día específico úsalo.

RESPONDE SIEMPRE con un JSON válido con esta estructura exacta:
{
  "amount": <número>,
  "currency": "<moneda>",
  "category": "<categoría exacta de la lista>",
  "subcategory": "<subcategoría opcional o null>",
  "description": "<descripción corta y clara del gasto>",
  "expense_date": "<YYYY-MM-DD>",
  "is_expense": <true|false>,
  "clarification": "<pregunta si el mensaje es ambiguo, o null>"
}

Si el mensaje NO es un gasto (saludos, preguntas, comandos como /resumen), pon is_expense: false.
Si el monto no está claro, pon clarification con una pregunta.
No incluyas texto fuera del JSON."""


# ── Claude client ──────────────────────────────────────────────────────────

_client: Optional[anthropic.Anthropic] = None

def _get_client() -> anthropic.Anthropic:
    global _client
    if _client is None:
        api_key = os.environ.get("ANTHROPIC_API_KEY")
        if not api_key:
            raise ValueError("ANTHROPIC_API_KEY no está configurada en el entorno")
        _client = anthropic.Anthropic(api_key=api_key)
    return _client


# ── Expense parser ─────────────────────────────────────────────────────────

def _format_amount(amount: float, currency: str) -> str:
    """Format amount for display."""
    if currency == "COP":
        if amount >= 1_000_000:
            return f"${amount/1_000_000:.1f}M COP"
        if amount >= 1_000:
            return f"${amount:,.0f} COP"
        return f"${amount:.0f} COP"
    return f"{amount:.2f} {currency}"


def parse_expense(text: str, today: Optional[str] = None) -> AgentResponse:
    """
    Send a WhatsApp message text to Claude and parse it as an expense.
    Returns an AgentResponse with the parsed data and a reply string.
    """
    if today is None:
        today = datetime.now().strftime("%Y-%m-%d")

    client = _get_client()

    # Build the user message with context
    user_message = f"Fecha de hoy: {today}\n\nMensaje del usuario: {text}"

    try:
        response = client.messages.create(
            model="claude-opus-4-6",
            max_tokens=1024,
            thinking={"type": "adaptive"},
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": user_message}],
        )

        # Extract text block from response
        raw_json = None
        for block in response.content:
            if block.type == "text":
                raw_json = block.text.strip()
                break

        if not raw_json:
            return AgentResponse(
                parsed=None,
                reply="❌ No pude procesar tu mensaje. Intenta describir el gasto más claramente.",
                success=False,
            )

        # Parse JSON (Claude may wrap in ```json ... ```)
        json_match = re.search(r'\{[\s\S]*\}', raw_json)
        if not json_match:
            return AgentResponse(
                parsed=None,
                reply="❌ Respuesta inesperada del agente. Intenta de nuevo.",
                success=False,
            )

        data = json.loads(json_match.group())
        parsed = ParsedExpense(**data)

        # Build reply
        if not parsed.is_expense:
            return AgentResponse(parsed=parsed, reply=None, success=False)

        if parsed.clarification:
            return AgentResponse(
                parsed=parsed,
                reply=f"🤔 {parsed.clarification}",
                success=False,
            )

        # Build success confirmation
        cat_emoji = _category_emoji(parsed.category)
        amount_str = _format_amount(parsed.amount, parsed.currency)
        reply = (
            f"✅ Gasto registrado!\n"
            f"{cat_emoji} *{parsed.category}*"
            + (f" › {parsed.subcategory}" if parsed.subcategory else "")
            + f"\n💵 {amount_str}\n"
            f"📝 {parsed.description}\n"
            f"📅 {parsed.expense_date}"
        )

        return AgentResponse(parsed=parsed, reply=reply, success=True)

    except json.JSONDecodeError as e:
        return AgentResponse(
            parsed=None,
            reply="❌ Error interpretando el gasto. ¿Puedes reformularlo?",
            success=False,
        )
    except anthropic.AuthenticationError:
        return AgentResponse(
            parsed=None,
            reply="❌ Error de configuración del agente (API key inválida).",
            success=False,
        )
    except anthropic.RateLimitError:
        return AgentResponse(
            parsed=None,
            reply="⏳ El agente está ocupado. Intenta en unos segundos.",
            success=False,
        )
    except Exception as e:
        return AgentResponse(
            parsed=None,
            reply=f"❌ Error inesperado: {str(e)[:100]}",
            success=False,
        )


def generate_summary_message(summary: list[dict], period: str = "month") -> str:
    """Generate a formatted WhatsApp summary message from DB summary data."""
    period_labels = {
        "today": "Hoy",
        "week":  "Esta semana",
        "month": "Este mes",
        "year":  "Este año",
    }
    label = period_labels.get(period, "Este mes")

    if not summary:
        return f"📊 *{label}* — No hay gastos registrados todavía."

    total = sum(r["total"] for r in summary)
    lines = [f"📊 *Resumen — {label}*\n"]

    for row in summary:
        emoji = row.get("emoji") or "💰"
        cat = row["category"]
        tot = row["total"]
        currency = row.get("currency", "COP")
        count = row["count"]
        lines.append(
            f"{emoji} {cat}: {_format_amount(tot, currency)} ({count} gasto{'s' if count != 1 else ''})"
        )

    lines.append(f"\n💰 *Total: {_format_amount(total, 'COP')}*")
    return "\n".join(lines)


def _category_emoji(category: str) -> str:
    emojis = {
        "Alimentación":    "🍽️",
        "Transporte":      "🚗",
        "Salud":           "💊",
        "Entretenimiento": "🎬",
        "Hogar":           "🏠",
        "Ropa":            "👕",
        "Educación":       "📚",
        "Tecnología":      "💻",
        "Trabajo":         "💼",
        "Ahorros":         "💰",
        "Otros":           "📦",
    }
    return emojis.get(category, "💰")
