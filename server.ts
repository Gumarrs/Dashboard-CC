import fs from 'node:fs';
import express from 'express';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { GasSandbox } from './src/gas-vm.js';
import { GoogleWorkspaceError, verifyGoogleAccessToken } from './src/google-sync-client.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
const PORT = Number(process.env.PORT || 3000);

const WORKSPACE_SCOPES = [
  'https://www.googleapis.com/auth/drive',
  'https://www.googleapis.com/auth/spreadsheets',
  'https://www.googleapis.com/auth/userinfo.email',
  'https://www.googleapis.com/auth/userinfo.profile'
];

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
    scopes: WORKSPACE_SCOPES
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
    res.json({ ok: true, email: user.email, scopes: user.scopes });
  } catch (err: any) {
    const status = err instanceof GoogleWorkspaceError ? err.statusCode : 401;
    res.status(status).json({
      ok: false,
      unauthorized: status === 401,
      error: err?.message || String(err)
    });
  }
});

app.post('/api/rpc/:fn', (req, res) => {
  const fnName = req.params.fn;
  const args = Array.isArray(req.body?.args) ? req.body.args : [];
  const authHeader = String(req.headers.authorization || '');
  const match = /^Bearer\s+(.+)$/i.exec(authHeader);
  const accessToken = match ? match[1].trim() : '';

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

if (!process.env.VERCEL) {
  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Cost Control Dashboard listening on http://0.0.0.0:${PORT}`);
  });
}

export default app;
