import fs from 'node:fs';
import express from 'express';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { GasSandbox } from './src/gas-vm.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
const PORT = Number(process.env.PORT || 3000);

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

app.post('/api/rpc/:fn', (req, res) => {
  const fnName = req.params.fn;
  const args = Array.isArray(req.body?.args) ? req.body.args : [];
  try {
    const result = gasSandbox.invoke(fnName, args);
    res.json({ ok: true, result });
  } catch (err: any) {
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
