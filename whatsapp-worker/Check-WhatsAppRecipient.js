'use strict';
// BUSYWEB WhatsApp diagnostic: recipient lookup only. Never reads jobs or sends messages.
const path = require('path');
const fs = require('fs');
const { Client, LocalAuth } = require('whatsapp-web.js');

const number = String(process.env.BUSY_WA_TEST_PHONE || '').replace(/\D/g, '');
delete process.env.BUSY_WA_TEST_PHONE;
if (!/^[1-9][0-9]{7,14}$/.test(number)) {
  console.error('[CHECK] Supply a valid international-format number via BUSY_WA_TEST_PHONE.');
  process.exit(2);
}

const root = path.resolve(__dirname, '..', 'whatsapp');
const sessionPath = path.join(root, 'session');
if (!fs.existsSync(sessionPath)) {
  console.error('[CHECK] Linked session directory does not exist. Expected sibling whatsapp/session.');
  process.exit(2);
}
const executablePath = process.env.PUPPETEER_EXECUTABLE_PATH || '';
if (!executablePath || !fs.existsSync(executablePath)) {
  console.error('[CHECK] Set PUPPETEER_EXECUTABLE_PATH to your existing Chrome executable.');
  process.exit(2);
}
const client = new Client({
  authStrategy: new LocalAuth({ clientId: 'busyweb', dataPath: sessionPath }),
  puppeteer: {
    headless: true,
    executablePath,
    args: ['--no-first-run', '--no-default-browser-check']
  }
});
let exiting = false;
let timeout;
async function finish(exitCode) {
  if (exiting) return;
  exiting = true;
  clearTimeout(timeout);
  try { await client.destroy(); } catch (_) { /* browser already stopped */ }
  process.exit(exitCode);
}
client.on('qr', () => {
  console.error('[CHECK] Pairing is required. Diagnostic stopped; no QR is printed. Pair using the normal worker.');
  void finish(3);
});
client.on('auth_failure', () => {
  console.error('[CHECK] Linked WhatsApp session authentication failed.');
  void finish(3);
});
client.on('disconnected', () => {
  if (!exiting) { console.error('[CHECK] WhatsApp disconnected during lookup.'); void finish(3); }
});
client.once('ready', async () => {
  console.log('[CHECK] Connected. Checking recipient; NO messages will be sent.');
  try {
    const wid = await client.getNumberId(number);
    if (!wid) {
      console.log('[CHECK] RESULT: NULL');
      console.log('[CHECK] The registration lookup returned no ID. This can mean the number is not registered OR the Web lookup returned a false negative.');
      await finish(0);
      return;
    }
    const serialized = String(wid._serialized || '');
    const type = serialized.includes('@') ? serialized.split('@').pop() : 'unknown';
    // Deliberately do not display the phone number or the full WhatsApp identifier.
    console.log('[CHECK] RESULT: ID_RETURNED');
    console.log('[CHECK] ID type: @' + (['c.us', 'lid'].includes(type) ? type : 'other'));
    console.log('[CHECK] Current worker accepts only @c.us. A different ID type needs a compatibility investigation.');
    await finish(0);
  } catch (err) {
    console.error('[CHECK] LOOKUP_ERROR: ' + (err && err.name ? err.name : 'Error'));
    console.error('[CHECK] Lookup threw an exception. Diagnose library compatibility before sending.');
    await finish(4);
  }
});
timeout = setTimeout(() => {
  console.error('[CHECK] TIMEOUT: WhatsApp did not complete login and recipient lookup.');
  void finish(4);
}, 90000);
client.initialize().catch(() => {
  console.error('[CHECK] CLIENT_ERROR: WhatsApp Web initialization failed.');
  void finish(4);
});
