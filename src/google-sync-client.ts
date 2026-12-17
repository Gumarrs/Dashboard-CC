import crypto from 'node:crypto';
import { MessageChannel, receiveMessageOnPort, Worker } from 'node:worker_threads';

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

const WORKER_FETCH_SCRIPT = `
const { parentPort } = require('node:worker_threads');

const ALLOWED_HOSTS = new Set([
  'www.googleapis.com',
  'sheets.googleapis.com',
  'docs.google.com',
  'oauth2.googleapis.com'
]);

parentPort.on('message', async (msg) => {
  const { req, sab, replyPort } = msg;
  const sig = new Int32Array(sab);
  const finish = (res) => {
    try {
      replyPort.postMessage(res);
    } finally {
      try { replyPort.close(); } catch {}
      Atomics.store(sig, 0, 1);
      Atomics.notify(sig, 0, 1);
    }
  };

  try {
    let parsed;
    try {
      parsed = new URL(req.url);
    } catch {
      return finish({ ok: false, status: 400, contentType: 'text/plain', bodyText: 'Invalid URL' });
    }

    if (parsed.protocol !== 'https:' || !ALLOWED_HOSTS.has(parsed.hostname)) {
      return finish({ ok: false, status: 403, contentType: 'text/plain', bodyText: 'Blocked host: ' + parsed.hostname });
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

    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 110000);
    init.signal = controller.signal;

    let resp;
    try {
      resp = await fetch(parsed.toString(), init);
    } finally {
      clearTimeout(timer);
    }

    const contentType = resp.headers.get('content-type') || 'application/octet-stream';
    if (req.binary) {
      const ab = await resp.arrayBuffer();
      return finish({
        ok: resp.ok,
        status: resp.status,
        contentType,
        bodyBase64: Buffer.from(ab).toString('base64')
      });
    }

    const bodyText = await resp.text();
    return finish({
      ok: resp.ok,
      status: resp.status,
      contentType,
      bodyText
    });
  } catch (err) {
    return finish({
      __workerError: (err && err.message) ? err.message : String(err)
    });
  }
});
`;

let sharedFetchWorker: Worker | null = null;

function getFetchWorker(): Worker {
  if (sharedFetchWorker) return sharedFetchWorker;
  const worker = new Worker(WORKER_FETCH_SCRIPT, { eval: true });
  worker.unref();
  worker.on('error', () => {
    if (sharedFetchWorker === worker) sharedFetchWorker = null;
  });
  worker.on('exit', () => {
    if (sharedFetchWorker === worker) sharedFetchWorker = null;
  });
  sharedFetchWorker = worker;
  return worker;
}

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

  const worker = getFetchWorker();
  const sab = new SharedArrayBuffer(4);
  const sig = new Int32Array(sab);
  const { port1, port2 } = new MessageChannel();

  let parsed: SyncHttpResponse & { __workerError?: string };
  try {
    worker.postMessage({ req: payload, sab, replyPort: port2 }, [port2]);
    const waitStatus = Atomics.wait(sig, 0, 0, 120000);
    if (waitStatus === 'timed-out') {
      throw new GoogleWorkspaceError('Permintaan ke Google Workspace API timeout (120 detik).', 504);
    }
    const received = receiveMessageOnPort(port1);
    if (!received || !received.message) {
      throw new GoogleWorkspaceError('Respons tidak valid dari Google Workspace API worker.', 502);
    }
    parsed = received.message;
  } catch (err: any) {
    if (err instanceof GoogleWorkspaceError) throw err;
    throw new GoogleWorkspaceError('Gagal menghubungi Google Workspace API: ' + (err?.message || String(err)), 502);
  } finally {
    try { port1.close(); } catch {}
  }

  if (parsed.__workerError) {
    throw new GoogleWorkspaceError('Gagal menghubungi Google Workspace API: ' + parsed.__workerError, 502);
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
