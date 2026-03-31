#!/usr/bin/env bash
# ─────────────────────────────────────────────────────────────────────────────
# setup.sh — Configura e instala el agente de gastos WhatsApp
# ─────────────────────────────────────────────────────────────────────────────
set -e

ROOT_DIR="$(cd "$(dirname "$0")" && pwd)"
echo "📁 Directorio raíz: $ROOT_DIR"

# 1. Crear .env desde .env.example si no existe
if [ ! -f "$ROOT_DIR/.env" ]; then
  cp "$ROOT_DIR/.env.example" "$ROOT_DIR/.env"
  echo ""
  echo "⚠️  Se creó el archivo .env — DEBES editarlo antes de continuar:"
  echo "    $ROOT_DIR/.env"
  echo ""
  echo "   Variables requeridas:"
  echo "   - ANTHROPIC_API_KEY  → tu API key de Anthropic"
  echo "   - OWNER_NUMBER       → tu número WhatsApp (ej: 573001234567)"
  echo ""
  echo "   Edita el archivo y vuelve a ejecutar: bash setup.sh"
  exit 1
fi

# 2. Verificar que las variables estén configuradas
source "$ROOT_DIR/.env"

if [[ -z "$ANTHROPIC_API_KEY" || "$ANTHROPIC_API_KEY" == sk-ant-xxx* ]]; then
  echo "❌ ANTHROPIC_API_KEY no está configurada en .env"
  exit 1
fi

if [[ -z "$OWNER_NUMBER" || "$OWNER_NUMBER" == "573001234567" ]]; then
  echo "❌ OWNER_NUMBER no está configurado en .env (pon tu número real)"
  exit 1
fi

echo "✅ Variables de entorno OK"

# 3. Python backend
echo ""
echo "🐍 Instalando dependencias Python..."
cd "$ROOT_DIR/backend"

if ! command -v python3 &>/dev/null; then
  echo "❌ Python 3 no encontrado. Instálalo desde https://python.org"
  exit 1
fi

python3 -m venv .venv
source .venv/bin/activate
pip install -q --upgrade pip
pip install -q -r requirements.txt
echo "✅ Dependencias Python instaladas"

# 4. Node.js connector
echo ""
echo "📦 Instalando dependencias Node.js..."
cd "$ROOT_DIR/whatsapp_connector"

if ! command -v node &>/dev/null; then
  echo "❌ Node.js no encontrado. Instálalo desde https://nodejs.org (v18+)"
  exit 1
fi

npm install --silent
echo "✅ Dependencias Node.js instaladas"

echo ""
echo "════════════════════════════════════════════════════════"
echo "✅ Instalación completa!"
echo ""
echo "Para iniciar el agente, abre DOS terminales:"
echo ""
echo "  Terminal 1 — Backend Python:"
echo "    cd $ROOT_DIR/backend"
echo "    source .venv/bin/activate"
echo "    uvicorn main:app --reload --port 8000"
echo ""
echo "  Terminal 2 — Conector WhatsApp:"
echo "    cd $ROOT_DIR/whatsapp_connector"
echo "    node index.js"
echo ""
echo "En la Terminal 2 verás un QR code. Escanéalo con tu"
echo "WhatsApp → Dispositivos vinculados → Vincular dispositivo"
echo ""
echo "Después escríbete a ti mismo tus gastos:"
echo "  → 'Almuerzo 25000'"
echo "  → 'Taxi aeropuerto \$45.000'"
echo "  → 'Netflix USD 15.99'"
echo "  → '/resumen' para ver el resumen del mes"
echo "════════════════════════════════════════════════════════"
