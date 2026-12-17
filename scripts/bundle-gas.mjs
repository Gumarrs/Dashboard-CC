import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const gasDir = path.join(rootDir, 'COST-CONTROL-DASHBOARD');
const outFile = path.join(rootDir, 'src', 'gas-bundle.ts');

function collectFiles(dir, baseDir, acc = {}) {
  if (!fs.existsSync(dir)) return acc;
  const entries = fs.readdirSync(dir, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name));
  for (const entry of entries) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      collectFiles(full, baseDir, acc);
    } else if (entry.isFile()) {
      const rel = path.relative(baseDir, full).replace(/\\/g, '/');
      acc[rel] = fs.readFileSync(full, 'utf8');
    }
  }
  return acc;
}

const bundle = collectFiles(gasDir, gasDir);
const content =
  '// Auto-generated from COST-CONTROL-DASHBOARD by scripts/bundle-gas.mjs\n' +
  'export const GAS_BUNDLE: Record<string, string> = ' +
  JSON.stringify(bundle, null, 2) +
  ';\n';

fs.writeFileSync(outFile, content, 'utf8');
console.log(`Bundled ${Object.keys(bundle).length} GAS files into src/gas-bundle.ts`);
