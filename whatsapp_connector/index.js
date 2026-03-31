/**
 * WhatsApp Expense Agent - Connector
 * Uses whatsapp-web.js to listen for messages and forward them to the Python backend.
 *
 * Only processes messages sent TO this WhatsApp number (messages you send to yourself
 * or messages in a dedicated group). Configure OWNER_NUMBER in .env.
 */

require('dotenv').config({ path: '../.env' });
const { Client, LocalAuth } = require('whatsapp-web.js');
const qrcode = require('qrcode-terminal');
const axios = require('axios');

const BACKEND_URL = process.env.BACKEND_URL || 'http://localhost:8000';
const OWNER_NUMBER = process.env.OWNER_NUMBER; // e.g. "573001234567" (no + or spaces)

if (!OWNER_NUMBER) {
  console.error('ERROR: OWNER_NUMBER not set in .env');
  process.exit(1);
}

// ── WhatsApp client setup ──────────────────────────────────────────────────
const client = new Client({
  authStrategy: new LocalAuth({ dataPath: '.wwebjs_auth' }),
  puppeteer: {
    headless: true,
    args: ['--no-sandbox', '--disable-setuid-sandbox', '--disable-gpu'],
  },
});

// Show QR code in terminal on first run
client.on('qr', (qr) => {
  console.log('\n📱 Escanea este QR con WhatsApp > Dispositivos vinculados:\n');
  qrcode.generate(qr, { small: true });
});

client.on('authenticated', () => {
  console.log('✅ WhatsApp autenticado correctamente');
});

client.on('ready', () => {
  console.log('🤖 Agente de gastos listo! Escuchando mensajes...');
  console.log(`   Número configurado: ${OWNER_NUMBER}`);
  console.log(`   Backend: ${BACKEND_URL}`);
});

client.on('auth_failure', (msg) => {
  console.error('❌ Error de autenticación:', msg);
});

client.on('disconnected', (reason) => {
  console.warn('⚠️  WhatsApp desconectado:', reason);
});

// ── Message handler ────────────────────────────────────────────────────────
client.on('message', async (message) => {
  try {
    // Only process messages from the owner (messages you send to yourself)
    // The sender ID format is "NUMBER@c.us"
    const senderId = message.from.replace('@c.us', '').replace('@s.whatsapp.net', '');
    const isFromOwner = senderId === OWNER_NUMBER || message.fromMe;

    if (!isFromOwner) return;
    if (message.type !== 'chat') return; // Only text messages

    const text = message.body.trim();
    if (!text || text.length < 2) return;

    console.log(`\n📨 Mensaje recibido: "${text}"`);

    // Forward to Python backend
    const response = await axios.post(`${BACKEND_URL}/message`, {
      text,
      phone: OWNER_NUMBER,
      timestamp: message.timestamp,
      message_id: message.id._serialized,
    }, { timeout: 30000 });

    const reply = response.data.reply;

    // Send confirmation back to WhatsApp
    if (reply) {
      await message.reply(reply);
      console.log(`✉️  Respuesta enviada: "${reply}"`);
    }

  } catch (error) {
    console.error('❌ Error procesando mensaje:', error.message);
    try {
      await message.reply('❌ Hubo un error procesando tu gasto. Intenta de nuevo.');
    } catch (_) {}
  }
});

// ── Start ──────────────────────────────────────────────────────────────────
console.log('🚀 Iniciando conector WhatsApp...');
client.initialize();
