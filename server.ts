import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import express, { type Request, type Response } from 'express';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { GasSandbox } from './src/gas-vm.js';
import { GoogleWorkspaceError, verifyGoogleAccessToken } from './src/google-sync-client.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
app.set('trust proxy', 1);
const PORT = Number(process.env.PORT || 3000);

const PREFERRED_DEFAULT_EMAIL = 'qcc@jusantara.com';

const WORKSPACE_SCOPES = [
  'https://www.googleapis.com/auth/drive',
  'https://www.googleapis.com/auth/spreadsheets',
  'https://www.googleapis.com/auth/userinfo.email',
  'https://www.googleapis.com/auth/userinfo.profile'
];

const SESSION_COOKIE_NAME = 'cc_ws_session';

function loadOrCreateFallbackSecret(): Buffer {
  const keyFile = path.join(os.tmpdir(), 'cc-dashboard-session-secret.bin');
  try {
    if (fs.existsSync(keyFile)) {
      const existing = fs.readFileSync(keyFile);
      if (existing.length === 32) return existing;
    }
  } catch {
    // fall through to generate a new secret
  }
  const fresh = crypto.randomBytes(32);
  try {
    fs.writeFileSync(keyFile, fresh, { mode: 0o600 });
  } catch {
    // non-fatal; keep in memory for this process
  }
  return fresh;
}

const FALLBACK_SESSION_SECRET = loadOrCreateFallbackSecret();

function getSessionKey(): Buffer {
  const envSecret = process.env.CC_SESSION_SECRET;
  if (envSecret && envSecret.trim()) {
    return crypto.createHash('sha256').update(envSecret).digest();
  }
  return FALLBACK_SESSION_SECRET;
}

export interface SealedWorkspaceSession {
  accessToken: string;
  email: string;
  sub: string;
  name?: string;
  exp: number;
}

export function sealWorkspaceSession(payload: SealedWorkspaceSession): string {
  const iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv('aes-256-gcm', getSessionKey(), iv);
  const plaintext = Buffer.from(JSON.stringify(payload), 'utf8');
  const encrypted = Buffer.concat([cipher.update(plaintext), cipher.final()]);
  const tag = cipher.getAuthTag();
  return `${iv.toString('base64url')}.${tag.toString('base64url')}.${encrypted.toString('base64url')}`;
}

export function unsealWorkspaceSession(cookieHeader?: string): SealedWorkspaceSession | null {
  if (!cookieHeader) return null;
  let rawCookie = '';
  for (const part of String(cookieHeader).split(';')) {
    const eq = part.indexOf('=');
    if (eq === -1) continue;
    const key = part.slice(0, eq).trim();
    if (key === SESSION_COOKIE_NAME) {
      rawCookie = part.slice(eq + 1).trim();
      break;
    }
  }
  if (!rawCookie) return null;

  const segments = rawCookie.split('.');
  if (segments.length !== 3) return null;
  try {
    const iv = Buffer.from(segments[0], 'base64url');
    const tag = Buffer.from(segments[1], 'base64url');
    const ciphertext = Buffer.from(segments[2], 'base64url');
    if (iv.length !== 12 || tag.length !== 16 || !ciphertext.length) return null;

    const decipher = crypto.createDecipheriv('aes-256-gcm', getSessionKey(), iv);
    decipher.setAuthTag(tag);
    const decrypted = Buffer.concat([decipher.update(ciphertext), decipher.final()]).toString('utf8');
    const parsed = JSON.parse(decrypted) as SealedWorkspaceSession;
    if (
      !parsed ||
      typeof parsed.accessToken !== 'string' ||
      !parsed.accessToken ||
      typeof parsed.exp !== 'number' ||
      parsed.exp <= Date.now() + 5_000
    ) {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
}

function setWorkspaceSessionCookie(res: Response, payload: SealedWorkspaceSession, ttlSec: number): void {
  const sealed = sealWorkspaceSession(payload);
  res.setHeader(
    'Set-Cookie',
    `${SESSION_COOKIE_NAME}=${sealed}; Path=/; Max-Age=${Math.max(60, Math.floor(ttlSec))}; HttpOnly; Secure; SameSite=None; Partitioned`
  );
}

function clearWorkspaceSessionCookie(res: Response): void {
  res.setHeader(
    'Set-Cookie',
    `${SESSION_COOKIE_NAME}=; Path=/; Max-Age=0; Expires=Thu, 01 Jan 1970 00:00:00 GMT; HttpOnly; Secure; SameSite=None; Partitioned`
  );
}

export function isTrustedCookieMutationRequest(req: Pick<Request, 'headers'>): boolean {
  const xrw = String(req.headers['x-requested-with'] || '');
  if (xrw !== 'XMLHttpRequest') return false;

  const originHeader = req.headers.origin;
  if (originHeader) {
    const allowedHosts = new Set<string>();
    const addHost = (raw?: string | string[]) => {
      const text = Array.isArray(raw) ? raw.join(',') : String(raw || '');
      for (const item of text.split(',')) {
        const clean = item.trim().toLowerCase();
        if (clean) allowedHosts.add(clean);
      }
    };
    addHost(req.headers['x-forwarded-host']);
    addHost(req.headers.host);
    addHost(process.env.NG_ALLOWED_HOSTS);

    if (!allowedHosts.size) return false;
    try {
      const originHost = new URL(String(originHeader)).host.toLowerCase();
      if (!allowedHosts.has(originHost)) return false;
    } catch {
      return false;
    }
  }
  return true;
}

function loadFirebaseConfig(): Record<string, any> | null {
  const candidates = [
    path.join(__dirname, 'firebase-applet-config.json'),
    path.resolve(__dirname, '..', 'firebase-applet-config.json'),
    path.join(process.cwd(), 'firebase-applet-config.json')
  ];
  for (const file of candidates) {
    if (fs.existsSync(file)) {
      try {
        return JSON.parse(fs.readFileSync(file, 'utf8'));
      } catch {
        return null;
      }
    }
  }
  return null;
}

app.use(express.json({ limit: '25mb' }));

const publicDir = [
  path.join(__dirname, 'public'),
  path.resolve(__dirname, '..', 'public'),
  path.join(process.cwd(), 'public')
].find(dir => fs.existsSync(dir));

if (publicDir) {
  app.use(express.static(publicDir));
}

const gasSandbox = new GasSandbox(__dirname);

app.get('/health', (_req, res) => {
  res.json({ ok: true, service: 'cost-control-dashboard' });
});

app.get('/api/auth-config', (_req, res) => {
  const firebaseConfig = loadFirebaseConfig();
  if (!firebaseConfig) {
    res.status(500).json({
      ok: false,
      error: 'Konfigurasi Firebase (firebase-applet-config.json) tidak ditemukan di server.'
    });
    return;
  }
  res.json({
    ok: true,
    firebaseConfig,
    scopes: WORKSPACE_SCOPES,
    preferredEmail: PREFERRED_DEFAULT_EMAIL
  });
});

app.get('/', (req, res) => {
  try {
    const initialTool = typeof req.query.tool === 'string' ? req.query.tool : 'dashboard';
    const html = gasSandbox.renderIndexHtml(initialTool);
    res.setHeader('Content-Type', 'text/html; charset=utf-8');
    res.send(html);
  } catch (err: any) {
    res.status(500).send(`<pre>Gagal memuat dashboard: ${err?.message || String(err)}</pre>`);
  }
});

app.get('/api/auth-session', (req, res) => {
  const session = unsealWorkspaceSession(req.headers.cookie);
  if (!session) {
    clearWorkspaceSessionCookie(res);
    res.status(401).json({ ok: false, authenticated: false });
    return;
  }

  try {
    const user = verifyGoogleAccessToken(session.accessToken);
    res.json({
      ok: true,
      authenticated: true,
      email: user.email,
      name: user.name || session.name || user.email,
      sub: user.sub,
      scopes: user.scopes,
      expiresAt: session.exp
    });
  } catch {
    clearWorkspaceSessionCookie(res);
    res.status(401).json({ ok: false, authenticated: false });
  }
});

app.post('/api/auth-verify', (req, res) => {
  const authHeader = String(req.headers.authorization || '');
  const match = /^Bearer\s+(.+)$/i.exec(authHeader);
  const accessToken = match ? match[1].trim() : '';

  if (!accessToken) {
    res.status(401).json({
      ok: false,
      unauthorized: true,
      error: 'Token Google OAuth tidak ditemukan. Silakan Sign in with Google.'
    });
    return;
  }

  try {
    const user = verifyGoogleAccessToken(accessToken);
    const bodyName = typeof req.body?.displayName === 'string' ? req.body.displayName.trim().slice(0, 120) : '';
    const ttlSec = Math.max(60, Math.min(user.expiresInSec || 3500, 3500));
    const expiresAt = Date.now() + ttlSec * 1000;
    const displayName = user.name || bodyName || user.email;

    setWorkspaceSessionCookie(
      res,
      {
        accessToken,
        email: user.email,
        sub: user.sub,
        name: displayName,
        exp: expiresAt
      },
      ttlSec
    );

    res.json({
      ok: true,
      email: user.email,
      name: displayName,
      sub: user.sub,
      scopes: user.scopes,
      expiresAt
    });
  } catch (err: any) {
    const status = err instanceof GoogleWorkspaceError ? err.statusCode : 401;
    res.status(status).json({
      ok: false,
      unauthorized: status === 401,
      error: err?.message || String(err)
    });
  }
});

app.post('/api/auth-logout', (req, res) => {
  if (!isTrustedCookieMutationRequest(req)) {
    res.status(403).json({ ok: false, error: 'Permintaan logout ditolak.' });
    return;
  }
  clearWorkspaceSessionCookie(res);
  res.json({ ok: true });
});

app.post('/api/rpc/:fn', (req, res) => {
  const fnName = req.params.fn;
  const args = Array.isArray(req.body?.args) ? req.body.args : [];
  const authHeader = String(req.headers.authorization || '');
  const match = /^Bearer\s+(.+)$/i.exec(authHeader);
  let accessToken = match ? match[1].trim() : '';
  let usedCookieSession = false;

  if (!accessToken) {
    if (!isTrustedCookieMutationRequest(req)) {
      res.status(401).json({
        ok: false,
        unauthorized: true,
        error: 'Sesi Google Drive & Sheets berakhir. Silakan Sign in with Google terlebih dahulu.'
      });
      return;
    }
    const session = unsealWorkspaceSession(req.headers.cookie);
    if (session?.accessToken) {
      accessToken = session.accessToken;
      usedCookieSession = true;
    }
  }

  if (!accessToken) {
    res.status(401).json({
      ok: false,
      unauthorized: true,
      error: 'Sesi Google Drive & Sheets berakhir. Silakan Sign in with Google terlebih dahulu.'
    });
    return;
  }

  let verifiedEmail = '';
  try {
    const user = verifyGoogleAccessToken(accessToken);
    verifiedEmail = user.email;
    const result = gasSandbox.invokeLive(fnName, args, accessToken, user.email, user.sub);
    res.json({ ok: true, result });
  } catch (err: any) {
    if (err instanceof GoogleWorkspaceError) {
      if (err.statusCode === 401 || /insufficient.*scope/i.test(err.message)) {
        if (usedCookieSession) {
          clearWorkspaceSessionCookie(res);
        }
        res.status(401).json({
          ok: false,
          unauthorized: true,
          error: /insufficient.*scope/i.test(err.message)
            ? 'Izin Google Drive & Google Sheets belum dicentang saat login Google. Klik Sign in with Google ulang, lalu pastikan mencentang semua kotak izin (Pilih semua / Google Drive & Google Sheets) sebelum menekan Lanjutkan.'
            : err.message
        });
        return;
      }
      const permHint =
        (err.statusCode === 403 || err.statusCode === 404) && verifiedEmail
          ? ` (Akun: ${verifiedEmail} — pastikan akun Google ini memiliki akses ke folder/file Google Drive terkait)`
          : '';
      res.status(err.statusCode || 500).json({
        ok: false,
        error: err.message + permHint
      });
      return;
    }
    res.status(500).json({
      ok: false,
      error: err?.message || String(err)
    });
  }
});

app.use((err: any, req: Request, res: Response, _next: any) => {
  if (res.headersSent) return;
  const status = Number(err?.status || err?.statusCode) || 500;
  const message = err?.message || String(err || 'Terjadi kesalahan server.');
  if (req.path.startsWith('/api/')) {
    res.status(status).json({ ok: false, error: message });
    return;
  }
  res.status(status).send(`<pre>${message}</pre>`);
});

if (!process.env.VERCEL) {
  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Cost Control Dashboard listening on http://0.0.0.0:${PORT}`);
  });
}

export default app;
