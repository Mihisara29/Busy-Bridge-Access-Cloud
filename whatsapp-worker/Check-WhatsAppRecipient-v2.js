'use strict';
// Diagnostic only: no sendMessage(), no queue interaction, no HTTP listener.
// Requires EXCLUSIVE access to the WhatsApp LocalAuth profile.
const fs = require('fs');
const path = require('path');
const { Client, LocalAuth } = require('whatsapp-web.js');

const number = String(process.env.BUSY_WA_TEST_PHONE || '').replace(/\D/g, '');
delete process.env.BUSY_WA_TEST_PHONE;
if (!/^[1-9][0-9]{7,14}$/.test(number)) {
  console.error('[CHECK] INVALID_NUMBER: Enter a country-code-prefixed phone number.');
  process.exit(2);
}
const chromePath = process.env.PUPPETEER_EXECUTABLE_PATH || '';
if (!chromePath || !fs.existsSync(chromePath)) {
  console.error('[CHECK] CHROME_MISSING: Set PUPPETEER_EXECUTABLE_PATH to installed Chrome.');
  process.exit(2);
}
const root = path.resolve(__dirname, '..', 'whatsapp');
const sessionDir = path.join(root, 'session');
if (!fs.existsSync(sessionDir)) {
  console.error('[CHECK] SESSION_MISSING: No linked-session folder found.');
  process.exit(2);
}
// Avoid showing recipient numbers or account IDs when an underlying library error contains one.
const safe = (s) => String(s || 'unknown error')
  .replace(/\b\d{8,15}(?:@(?:c\.us|lid))?\b/g, '[redacted]')
  .replace(/\+\d[\d\s-]{7,18}\d/g, '[redacted]');
let completed = false;
let timer;
const client = new Client({
  authStrategy: new LocalAuth({ clientId: 'busyweb', dataPath: sessionDir }),
  puppeteer: {
    executablePath: chromePath,
    headless: true,
    args: ['--no-first-run', '--no-default-browser-check']
  }
});
async function finish(code) {
  if (completed) return;
  completed = true;
  clearTimeout(timer);
  try { await client.destroy(); } catch (_) { /* Browser may not have started. */ }
  process.exit(code);
}
client.on('qr', () => {
  console.error('[CHECK] PAIRING_REQUIRED: Session needs pairing. No QR printed.');
  void finish(3);
});
client.on('auth_failure', (reason) => {
  console.error('[CHECK] AUTH_FAILURE: ' + safe(reason));
  void finish(3);
});
client.on('disconnected', (reason) => {
  if (!completed) {
    console.error('[CHECK] DISCONNECTED: ' + safe(reason));
    void finish(3);
  }
});
client.once('ready', async () => {
  console.log('[CHECK] CONNECTED: Linked WhatsApp session ready; lookup only, NO messages sent.');
  try {
    const wid = await client.getNumberId(number);
    if (!wid) {
      console.log('[CHECK] RESULT: NULL');
      console.log('[CHECK] WhatsApp returned no ID; this is not conclusive proof of non-registration.');
    } else {
      const serialized = String(wid._serialized || '');
      const type = serialized.includes('@') ? serialized.split('@').pop() : 'unknown';
      console.log('[CHECK] RESULT: ID_RETURNED');
      console.log('[CHECK] ID_TYPE: @' + (['c.us', 'lid'].includes(type) ? type : 'other'));
    }
    await finish(0);
  } catch (err) {
    console.error('[CHECK] LOOKUP_ERROR: ' + safe(err && err.message));
    await finish(4);
  }
});
timer = setTimeout(() => {
  console.error('[CHECK] TIMEOUT: WhatsApp did not become ready or complete lookup within 90 seconds.');
  void finish(4);
}, 90000);
client.initialize().catch((err) => {
  console.error('[CHECK] CLIENT_ERROR: ' + safe(err && err.message));
  if (err && err.stack) {
    const lines = safe(err.stack).split('\n').slice(0, 7).join('\n');
    console.error('[CHECK] STACK (first lines):\n' + lines);
  }
  console.error('[CHECK] HINT: Ensure the regular worker is fully stopped; both processes cannot share the LocalAuth browser profile.');
  void finish(4);
});
