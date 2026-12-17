import { execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

export class GoogleWorkspaceError extends Error {
  public readonly statusCode: number;

  constructor(message: string, statusCode = 500) {
    super(message);
    this.name = 'GoogleWorkspaceError';
    this.statusCode = statusCode;
  }
}

export interface SyncHttpResponse {
  ok: boolean;
  status: number;
  contentType: string;
  bodyText?: string;
  bodyBase64?: string;
}

const SYNC_FETCH_SCRIPT = `
import fs from 'node:fs';

const ALLOWED_HOSTS = new Set([
  'www.googleapis.com',
  'sheets.googleapis.com',
  'docs.google.com',
  'oauth2.googleapis.com'
]);

const [inFile, outFile] = process.argv.slice(1);
const raw = fs.readFileSync(inFile, 'utf8');
const req = JSON.parse(raw);

const writeOut = (obj) => {
  fs.writeFileSync(outFile, JSON.stringify(obj), 'utf8');
};

let parsed;
try {
  parsed = new URL(req.url);
} catch {
  writeOut({ ok: false, status: 400, contentType: 'text/plain', bodyText: 'Invalid URL' });
  process.exit(0);
}

if (parsed.protocol !== 'https:' || !ALLOWED_HOSTS.has(parsed.hostname)) {
  writeOut({ ok: false, status: 403, contentType: 'text/plain', bodyText: 'Blocked host: ' + parsed.hostname });
  process.exit(0);
}

const headers = Object.assign({}, req.headers || {});
if (req.token) {
  headers['Authorization'] = 'Bearer ' + req.token;
}

const init = {
  method: req.method || 'GET',
  headers
};
if (req.bodyBase64) {
  init.body = Buffer.from(req.bodyBase64, 'base64');
} else if (typeof req.bodyText === 'string') {
  init.body = req.bodyText;
}

const resp = await fetch(parsed.toString(), init);
const contentType = resp.headers.get('content-type') || 'application/octet-stream';

if (req.binary) {
  const ab = await resp.arrayBuffer();
  writeOut({
    ok: resp.ok,
    status: resp.status,
    contentType,
    bodyBase64: Buffer.from(ab).toString('base64')
  });
} else {
  const bodyText = await resp.text();
  writeOut({
    ok: resp.ok,
    status: resp.status,
    contentType,
    bodyText
  });
}
`;

export function syncGoogleRequest(
  token: string,
  url: string,
  opts: {
    method?: string;
    headers?: Record<string, string>;
    bodyText?: string;
    bodyBase64?: string;
    binary?: boolean;
  } = {}
): SyncHttpResponse {
  const payload = {
    token,
    url,
    method: opts.method || 'GET',
    headers: opts.headers || {},
    bodyText: opts.bodyText,
    bodyBase64: opts.bodyBase64,
    binary: !!opts.binary
  };

  const id = crypto.randomBytes(8).toString('hex');
  const tmpDir = os.tmpdir();
  const inFile = path.join(tmpDir, `cc-gsync-in-${id}.json`);
  const outFile = path.join(tmpDir, `cc-gsync-out-${id}.json`);

  let rawOut = '';
  try {
    fs.writeFileSync(inFile, JSON.stringify(payload), 'utf8');
    execFileSync(process.execPath, ['--input-type=module', '-e', SYNC_FETCH_SCRIPT, inFile, outFile], {
      stdio: ['ignore', 'pipe', 'pipe'],
      encoding: 'utf8',
      maxBuffer: 8 * 1024 * 1024,
      timeout: 120000
    });
    rawOut = fs.readFileSync(outFile, 'utf8');
  } catch (err: any) {
    const stderr = err?.stderr ? String(err.stderr).trim() : '';
    const detail = stderr || err?.message || String(err);
    throw new GoogleWorkspaceError('Gagal menghubungi Google Workspace API: ' + detail, 502);
  } finally {
    try { fs.unlinkSync(inFile); } catch {}
    try { fs.unlinkSync(outFile); } catch {}
  }

  let parsed: SyncHttpResponse;
  try {
    parsed = JSON.parse(rawOut);
  } catch {
    throw new GoogleWorkspaceError('Respons tidak valid dari Google Workspace API.', 502);
  }

  if (parsed.status === 401) {
    throw new GoogleWorkspaceError('Sesi Google OAuth kedaluwarsa atau tidak valid. Silakan login ulang.', 401);
  }

  if (!parsed.ok) {
    let errMsg = `Google API Error (${parsed.status})`;
    if (parsed.bodyText) {
      try {
        const j = JSON.parse(parsed.bodyText);
        if (j?.error?.message) errMsg = j.error.message;
      } catch {
        errMsg = parsed.bodyText.slice(0, 300);
      }
    }
    throw new GoogleWorkspaceError(errMsg, parsed.status >= 400 ? parsed.status : 500);
  }

  return parsed;
}

export function fetchGoogleJson<T = any>(
  token: string,
  url: string,
  opts: { method?: string; body?: any; headers?: Record<string, string> } = {}
): T {
  const headers: Record<string, string> = { ...(opts.headers || {}) };
  let bodyText: string | undefined;
  if (opts.body !== undefined) {
    headers['Content-Type'] = headers['Content-Type'] || 'application/json; charset=utf-8';
    bodyText = typeof opts.body === 'string' ? opts.body : JSON.stringify(opts.body);
  }
  const resp = syncGoogleRequest(token, url, {
    method: opts.method || 'GET',
    headers,
    bodyText
  });
  return resp.bodyText ? (JSON.parse(resp.bodyText) as T) : ({} as T);
}

const REQUIRED_WORKSPACE_SCOPES = [
  'https://www.googleapis.com/auth/drive',
  'https://www.googleapis.com/auth/spreadsheets'
];

const verifiedTokenCache = new Map<string, { sub: string; email: string; name?: string; scopes: string[]; expiresAt: number }>();

export function verifyGoogleAccessToken(token: string): { sub: string; email: string; name?: string; scopes: string[] } {
  const trimmed = String(token || '').trim();
  if (!trimmed) {
    throw new GoogleWorkspaceError('Token Google OAuth tidak ditemukan. Silakan Sign in with Google.', 401);
  }

  const key = crypto.createHash('sha256').update(trimmed).digest('hex');
  const cached = verifiedTokenCache.get(key);
  if (cached && cached.expiresAt > Date.now()) {
    return { sub: cached.sub, email: cached.email, name: cached.name, scopes: cached.scopes };
  }

  let tokenInfo: { sub?: string; email?: string; scope?: string };
  try {
    tokenInfo = fetchGoogleJson<{ sub?: string; email?: string; scope?: string }>(
      trimmed,
      'https://oauth2.googleapis.com/tokeninfo'
    );
  } catch (err: any) {
    if (err instanceof GoogleWorkspaceError && (err.statusCode === 400 || err.statusCode === 401)) {
      throw new GoogleWorkspaceError('Sesi Google OAuth kedaluwarsa atau tidak valid. Silakan login ulang.', 401);
    }
    throw err;
  }

  const grantedScopes = String(tokenInfo.scope || '').split(/\s+/).filter(Boolean);
  const scopeSet = new Set(grantedScopes);
  const missingScopes = REQUIRED_WORKSPACE_SCOPES.filter(sc => !scopeSet.has(sc));
  if (missingScopes.length > 0) {
    throw new GoogleWorkspaceError(
      'Izin Google Drive & Google Sheets belum dicentang saat login Google. Klik Sign in with Google ulang, lalu pastikan mencentang semua kotak izin (Pilih semua / Google Drive & Google Sheets) sebelum menekan Lanjutkan.',
      401
    );
  }

  let email = tokenInfo.email || '';
  let sub = tokenInfo.sub || '';
  let name: string | undefined;

  if (!email || !sub) {
    const info = fetchGoogleJson<{ sub?: string; email?: string; name?: string }>(
      trimmed,
      'https://www.googleapis.com/oauth2/v3/userinfo'
    );
    email = email || info.email || '';
    sub = sub || info.sub || '';
    name = info.name;
  }

  if (!email && !sub) {
    throw new GoogleWorkspaceError('Akun Google tidak terverifikasi. Silakan login ulang.', 401);
  }

  const user = {
    sub: sub || email || 'google-user',
    email: email || 'costcontrol@jusantara.local',
    name,
    scopes: grantedScopes
  };
  verifiedTokenCache.set(key, { ...user, expiresAt: Date.now() + 60_000 });
  if (verifiedTokenCache.size > 200) {
    const firstKey = verifiedTokenCache.keys().next().value;
    if (firstKey) verifiedTokenCache.delete(firstKey);
  }
  return user;
}
