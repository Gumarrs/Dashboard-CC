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
  headers?: Record<string, string>;
  bodyText?: string;
  bodyBase64?: string;
}

export interface SyncHttpRequest {
  token?: string;
  url: string;
  method?: string;
  headers?: Record<string, string>;
  bodyText?: string;
  bodyBase64?: string;
  binary?: boolean;
}

const WORKER_FETCH_SCRIPT = `
const { parentPort } = require('node:worker_threads');

const ALLOWED_HOSTS = new Set([
  'www.googleapis.com',
  'sheets.googleapis.com',
  'docs.google.com',
  'oauth2.googleapis.com',
  'api.imgur.com'
]);

let sheetsPacedUntil = 0;
let sheetsNextAllowedAt = 0;
const SHEETS_RETRY_DELAYS_MS = [15000, 22000, 30000];
const SHEETS_PACE_GAP_MS = 1050;

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

async function handleOneReq(req) {
  try {
    let parsed;
    try {
      parsed = new URL(req.url);
    } catch {
      return { ok: false, status: 400, contentType: 'text/plain', bodyText: 'Invalid URL' };
    }

    if (parsed.protocol !== 'https:' || !ALLOWED_HOSTS.has(parsed.hostname)) {
      return { ok: false, status: 403, contentType: 'text/plain', bodyText: 'Blocked host: ' + parsed.hostname };
    }

    const method = String(req.method || 'GET').toUpperCase();
    const isSheetsGet = parsed.hostname === 'sheets.googleapis.com' && method === 'GET';
    const maxAttempts = isSheetsGet ? 1 + SHEETS_RETRY_DELAYS_MS.length : 1;

    const headers = Object.assign({}, req.headers || {});
    if (req.token) {
      headers['Authorization'] = 'Bearer ' + req.token;
    }

    let resp;
    for (let attempt = 0; attempt < maxAttempts; attempt++) {
      if (isSheetsGet && Date.now() < sheetsPacedUntil) {
        const now = Date.now();
        const waitGap = Math.max(0, sheetsNextAllowedAt - now);
        sheetsNextAllowedAt = Math.max(now, sheetsNextAllowedAt) + SHEETS_PACE_GAP_MS;
        if (waitGap > 0) {
          await sleep(waitGap);
        }
      }

      const init = { method, headers };
      if (req.bodyBase64) {
        init.body = Buffer.from(req.bodyBase64, 'base64');
      } else if (typeof req.bodyText === 'string') {
        init.body = req.bodyText;
      }

      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), 110000);
      init.signal = controller.signal;

      try {
        resp = await fetch(parsed.toString(), init);
      } finally {
        clearTimeout(timer);
      }

      if (resp.status === 429 && isSheetsGet && attempt < maxAttempts - 1) {
        const retryAfterRaw = resp.headers.get('retry-after');
        const retryAfterSec = retryAfterRaw ? Number(retryAfterRaw) : NaN;
        const delayMs = Number.isFinite(retryAfterSec) && retryAfterSec > 0
          ? Math.min(45000, Math.max(5000, Math.round(retryAfterSec * 1000)))
          : SHEETS_RETRY_DELAYS_MS[attempt];
        try { await resp.text(); } catch {}
        sheetsPacedUntil = Date.now() + 65000;
        sheetsNextAllowedAt = Date.now() + delayMs + SHEETS_PACE_GAP_MS;
        await sleep(delayMs);
        continue;
      }
      break;
    }

    const contentType = resp.headers.get('content-type') || 'application/octet-stream';
    const respHeaders = {};
    try {
      resp.headers.forEach((v, k) => { respHeaders[k] = v; });
    } catch {}

    if (req.binary) {
      const ab = await resp.arrayBuffer();
      return {
        ok: resp.ok,
        status: resp.status,
        contentType,
        headers: respHeaders,
        bodyBase64: Buffer.from(ab).toString('base64')
      };
    }

    const bodyText = await resp.text();
    return {
      ok: resp.ok,
      status: resp.status,
      contentType,
      headers: respHeaders,
      bodyText
    };
  } catch (err) {
    return {
      __workerError: (err && err.message) ? err.message : String(err)
    };
  }
}

parentPort.on('message', async (msg) => {
  const { req, reqs, sab, replyPort } = msg;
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
    if (Array.isArray(reqs)) {
      const out = await Promise.all(reqs.map(handleOneReq));
      return finish(out);
    }
    const single = await handleOneReq(req);
    return finish(single);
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
  const worker = new Worker(WORKER_FETCH_SCRIPT, { eval: true, execArgv: [] });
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

function dispatchWorkerMessage(message: { req?: SyncHttpRequest; reqs?: SyncHttpRequest[] }): any {
  const worker = getFetchWorker();
  const sab = new SharedArrayBuffer(4);
  const sig = new Int32Array(sab);
  const { port1, port2 } = new MessageChannel();

  try {
    worker.postMessage({ ...message, sab, replyPort: port2 }, [port2]);
    const waitStatus = Atomics.wait(sig, 0, 0, 120000);
    if (waitStatus === 'timed-out') {
      throw new GoogleWorkspaceError('Permintaan ke Google Workspace API timeout (120 detik).', 504);
    }
    const received = receiveMessageOnPort(port1);
    if (!received || !received.message) {
      throw new GoogleWorkspaceError('Respons tidak valid dari Google Workspace API worker.', 502);
    }
    return received.message;
  } catch (err: any) {
    if (err instanceof GoogleWorkspaceError) throw err;
    throw new GoogleWorkspaceError('Gagal menghubungi Google Workspace API: ' + (err?.message || String(err)), 502);
  } finally {
    try { port1.close(); } catch {}
  }
}

function assertGoogleResponseOk(parsed: SyncHttpResponse & { __workerError?: string }): SyncHttpResponse {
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

export function httpFetchRaw(
  url: string,
  opts: {
    token?: string;
    method?: string;
    headers?: Record<string, string>;
    bodyText?: string;
    bodyBase64?: string;
    binary?: boolean;
  } = {}
): SyncHttpResponse {
  const payload: SyncHttpRequest = {
    token: opts.token,
    url,
    method: opts.method || 'GET',
    headers: opts.headers || {},
    bodyText: opts.bodyText,
    bodyBase64: opts.bodyBase64,
    binary: !!opts.binary
  };
  const parsed = dispatchWorkerMessage({ req: payload }) as SyncHttpResponse & { __workerError?: string };
  if (parsed.__workerError) {
    throw new GoogleWorkspaceError('Gagal menghubungi API eksternal: ' + parsed.__workerError, 502);
  }
  return parsed;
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
  const parsed = dispatchWorkerMessage({
    req: {
      token,
      url,
      method: opts.method || 'GET',
      headers: opts.headers || {},
      bodyText: opts.bodyText,
      bodyBase64: opts.bodyBase64,
      binary: !!opts.binary
    }
  }) as SyncHttpResponse & { __workerError?: string };
  return assertGoogleResponseOk(parsed);
}

export function syncGoogleBatchRequests(reqs: SyncHttpRequest[]): SyncHttpResponse[] {
  if (!reqs.length) return [];
  const results = dispatchWorkerMessage({ reqs });
  if (results && results.__workerError) {
    throw new GoogleWorkspaceError('Gagal menghubungi Google Workspace API: ' + results.__workerError, 502);
  }
  if (!Array.isArray(results)) {
    throw new GoogleWorkspaceError('Respons batch tidak valid dari Google Workspace API worker.', 502);
  }
  return results.map(assertGoogleResponseOk);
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

const verifiedTokenCache = new Map<
  string,
  { sub: string; email: string; name?: string; scopes: string[]; expiresAt: number; tokenExpiresAtMs: number }
>();

export function verifyGoogleAccessToken(token: string): {
  sub: string;
  email: string;
  name?: string;
  scopes: string[];
  expiresInSec: number;
} {
  const trimmed = String(token || '').trim();
  if (!trimmed) {
    throw new GoogleWorkspaceError('Token Google OAuth tidak ditemukan. Silakan Sign in with Google.', 401);
  }

  const key = crypto.createHash('sha256').update(trimmed).digest('hex');
  const cached = verifiedTokenCache.get(key);
  if (cached && cached.expiresAt > Date.now() && cached.tokenExpiresAtMs > Date.now() + 5000) {
    return {
      sub: cached.sub,
      email: cached.email,
      name: cached.name,
      scopes: cached.scopes,
      expiresInSec: Math.max(1, Math.floor((cached.tokenExpiresAtMs - Date.now()) / 1000))
    };
  }

  let tokenInfo: { sub?: string; email?: string; scope?: string; expires_in?: string | number; exp?: string | number };
  try {
    tokenInfo = fetchGoogleJson<{
      sub?: string;
      email?: string;
      scope?: string;
      expires_in?: string | number;
      exp?: string | number;
    }>(trimmed, 'https://oauth2.googleapis.com/tokeninfo');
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

  const rawExpiresIn = Number(tokenInfo.expires_in);
  const rawExp = Number(tokenInfo.exp);
  const expiresInSec =
    Number.isFinite(rawExpiresIn) && rawExpiresIn > 0
      ? Math.floor(rawExpiresIn)
      : Number.isFinite(rawExp) && rawExp > 0
      ? Math.max(60, Math.floor(rawExp - Date.now() / 1000))
      : 3500;
  const tokenExpiresAtMs = Date.now() + expiresInSec * 1000;

  const user = {
    sub: sub || email || 'google-user',
    email: email || 'costcontrol@jusantara.local',
    name,
    scopes: grantedScopes,
    expiresInSec
  };
  verifiedTokenCache.set(key, {
    sub: user.sub,
    email: user.email,
    name: user.name,
    scopes: user.scopes,
    expiresAt: Math.min(Date.now() + 60_000, tokenExpiresAtMs - 5_000),
    tokenExpiresAtMs
  });
  if (verifiedTokenCache.size > 200) {
    const firstKey = verifiedTokenCache.keys().next().value;
    if (firstKey) verifiedTokenCache.delete(firstKey);
  }
  return user;
}
