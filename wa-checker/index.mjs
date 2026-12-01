import http from 'node:http';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import makeWASocket, {
  DisconnectReason,
  fetchLatestBaileysVersion,
  useMultiFileAuthState,
} from '@whiskeysockets/baileys';
import pino from 'pino';
import QRCode from 'qrcode';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const AUTH_DIR = path.join(__dirname, 'auth_info');
const PORT = Number(process.env.WA_CHECKER_PORT || 3131);
const HOST = '127.0.0.1';

const logger = pino({ level: process.env.LOG_LEVEL || 'silent' });

const state = {
  connection: 'idle', // 'idle' | 'connecting' | 'qr' | 'open' | 'closed'
  qrText: null,
  qrDataUrl: null,
  user: null,
  lastError: null,
};

let sock = null;
let starting = false;
let checkQueue = Promise.resolve();

function setCorsHeaders(res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  res.setHeader('Access-Control-Allow-Private-Network', 'true');
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
}

function sendJson(res, statusCode, payload) {
  setCorsHeaders(res);
  res.statusCode = statusCode;
  res.end(JSON.stringify(payload));
}

async function readJsonBody(req) {
  const chunks = [];
  for await (const chunk of req) {
    chunks.push(chunk);
  }
  const raw = Buffer.concat(chunks).toString('utf8').trim();
  if (!raw) return {};
  return JSON.parse(raw);
}

async function startSocket() {
  if (starting || state.connection === 'open') return;
  starting = true;
  state.connection = 'connecting';
  state.lastError = null;

  try {
    const { state: authState, saveCreds } = await useMultiFileAuthState(AUTH_DIR);
    let version;
    try {
      const latest = await fetchLatestBaileysVersion();
      version = latest.version;
    } catch {
      version = undefined;
    }

    sock = makeWASocket({
      ...(version ? { version } : {}),
      auth: authState,
      logger,
      browser: ['LANDLINK-HUB', 'Chrome', '1.0.0'],
      markOnlineOnConnect: false,
      syncFullHistory: false,
      shouldSyncHistoryMessage: () => false,
    });

    sock.ev.on('creds.update', saveCreds);

    sock.ev.on('connection.update', async (update) => {
      const { connection, lastDisconnect, qr } = update;

      if (qr) {
        state.connection = 'qr';
        state.qrText = qr;
        state.user = null;
        try {
          state.qrDataUrl = await QRCode.toDataURL(qr, { width: 260, margin: 1 });
          const ascii = await QRCode.toString(qr, { type: 'terminal', small: true });
          console.log('\n[LANDLINK WA-Checker] Scan QR WhatsApp (Linked Devices):');
          console.log(ascii);
        } catch (err) {
          state.lastError = err instanceof Error ? err.message : 'Gagal membuat QR code.';
        }
      }

      if (connection === 'open') {
        state.connection = 'open';
        state.qrText = null;
        state.qrDataUrl = null;
        state.lastError = null;
        state.user = sock?.user
          ? {
              id: sock.user.id.split(':')[0],
              name: sock.user.name || 'WhatsApp Terhubung',
            }
          : null;
        console.log(`[LANDLINK WA-Checker] Terhubung sebagai +${state.user?.id || 'unknown'}`);
      } else if (connection === 'close') {
        const statusCode = lastDisconnect?.error?.output?.statusCode;
        const loggedOut = statusCode === DisconnectReason.loggedOut;
        state.qrText = null;
        state.qrDataUrl = null;
        state.user = null;

        if (loggedOut) {
          state.connection = 'closed';
          state.lastError = 'Sesi WhatsApp logout. Klik Hubungkan ulang untuk scan QR baru.';
          sock = null;
          await fs.rm(AUTH_DIR, { recursive: true, force: true }).catch(() => {});
        } else {
          state.connection = 'connecting';
          state.lastError = lastDisconnect?.error?.message || 'Koneksi terputus, menyambung ulang...';
          setTimeout(() => {
            void startSocket();
          }, 2500);
        }
      }
    });
  } catch (err) {
    state.connection = 'closed';
    state.lastError = err instanceof Error ? err.message : 'Gagal memulai koneksi WhatsApp.';
  } finally {
    starting = false;
  }
}

async function checkSinglePhone(rawPhone) {
  const digits = String(rawPhone || '').replace(/\D/g, '');
  if (!digits) {
    return { phone: '', exists: false, jid: null, error: 'Nomor kosong' };
  }
  if (!sock || state.connection !== 'open') {
    throw new Error('WhatsApp belum terhubung. Scan QR terlebih dahulu.');
  }

  const results = await sock.onWhatsApp(digits);
  const hit = Array.isArray(results) ? results.find((r) => Boolean(r?.exists)) : null;
  return {
    phone: digits,
    exists: Boolean(hit),
    jid: hit?.jid || null,
  };
}

const server = http.createServer(async (req, res) => {
  if (req.method === 'OPTIONS') {
    setCorsHeaders(res);
    res.statusCode = 204;
    res.end();
    return;
  }

  const url = new URL(req.url || '/', `http://${HOST}:${PORT}`);

  if (req.method === 'GET' && url.pathname === '/status') {
    sendJson(res, 200, {
      ok: true,
      connection: state.connection,
      qrDataUrl: state.qrDataUrl,
      user: state.user,
      lastError: state.lastError,
    });
    return;
  }

  if (req.method === 'POST' && url.pathname === '/connect') {
    void startSocket();
    sendJson(res, 200, { ok: true, connection: state.connection });
    return;
  }

  if (req.method === 'POST' && url.pathname === '/logout') {
    try {
      if (sock) {
        await sock.logout().catch(() => {});
        sock = null;
      }
      await fs.rm(AUTH_DIR, { recursive: true, force: true }).catch(() => {});
      state.connection = 'idle';
      state.qrText = null;
      state.qrDataUrl = null;
      state.user = null;
      state.lastError = null;
      sendJson(res, 200, { ok: true });
    } catch (err) {
      sendJson(res, 500, { ok: false, error: err instanceof Error ? err.message : 'Logout gagal' });
    }
    return;
  }

  if (req.method === 'POST' && url.pathname === '/check') {
    try {
      if (state.connection !== 'open') {
        sendJson(res, 409, {
          ok: false,
          error: 'WhatsApp belum terhubung. Scan QR terlebih dahulu.',
        });
        return;
      }

      const body = await readJsonBody(req);
      const phones = Array.isArray(body.phones)
        ? body.phones.slice(0, 20)
        : body.phone
          ? [body.phone]
          : [];

      if (phones.length === 0) {
        sendJson(res, 400, { ok: false, error: 'Parameter phone/phones wajib diisi.' });
        return;
      }

      const task = checkQueue.then(async () => {
        const results = [];
        for (const p of phones) {
          results.push(await checkSinglePhone(p));
        }
        return results;
      });
      checkQueue = task.catch(() => {});
      const results = await task;

      sendJson(res, 200, { ok: true, results });
    } catch (err) {
      sendJson(res, 500, {
        ok: false,
        error: err instanceof Error ? err.message : 'Gagal memeriksa nomor WA.',
      });
    }
    return;
  }

  sendJson(res, 404, { ok: false, error: 'Endpoint tidak ditemukan.' });
});

server.listen(PORT, HOST, () => {
  console.log(`[LANDLINK WA-Checker] Bridge aktif di http://${HOST}:${PORT}`);
  console.log('[LANDLINK WA-Checker] Menunggu koneksi WhatsApp (atau klik Hubungkan di web)...');
  void startSocket();
});
