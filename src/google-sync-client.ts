import { execFileSync } from 'node:child_process';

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

const raw = fs.readFileSync(0, 'utf8');
const req = JSON.parse(raw);

let parsed;
try {
  parsed = new URL(req.url);
} catch {
  process.stdout.write(JSON.stringify({ ok: false, status: 400, contentType: 'text/plain', bodyText: 'Invalid URL' }));
  process.exit(0);
}

if (parsed.protocol !== 'https:' || !ALLOWED_HOSTS.has(parsed.hostname)) {
  process.stdout.write(JSON.stringify({ ok: false, status: 403, contentType: 'text/plain', bodyText: 'Blocked host: ' + parsed.hostname }));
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
  process.stdout.write(JSON.stringify({
    ok: resp.ok,
    status: resp.status,
    contentType,
    bodyBase64: Buffer.from(ab).toString('base64')
  }));
} else {
  const bodyText = await resp.text();
  process.stdout.write(JSON.stringify({
    ok: resp.ok,
    status: resp.status,
    contentType,
    bodyText
  }));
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

  let stdout = '';
  try {
    stdout = execFileSync(process.execPath, ['--input-type=module', '-e', SYNC_FETCH_SCRIPT], {
      input: JSON.stringify(payload),
      encoding: 'utf8',
      maxBuffer: 64 * 1024 * 1024,
      timeout: 60000
    });
  } catch (err: any) {
    throw new GoogleWorkspaceError('Gagal menghubungi Google Workspace API: ' + (err?.message || String(err)), 502);
  }

  let parsed: SyncHttpResponse;
  try {
    parsed = JSON.parse(stdout);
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

export function verifyGoogleAccessToken(token: string): { sub: string; email: string; name?: string } {
  const trimmed = String(token || '').trim();
  if (!trimmed) {
    throw new GoogleWorkspaceError('Token Google OAuth tidak ditemukan. Silakan Sign in with Google.', 401);
  }
  const info = fetchGoogleJson<{ sub?: string; email?: string; name?: string }>(
    trimmed,
    'https://www.googleapis.com/oauth2/v3/userinfo'
  );
  if (!info.email && !info.sub) {
    throw new GoogleWorkspaceError('Akun Google tidak terverifikasi. Silakan login ulang.', 401);
  }
  return {
    sub: info.sub || info.email || 'google-user',
    email: info.email || 'costcontrol@jusantara.local',
    name: info.name
  };
}
