#!/usr/bin/env node
/**
 * Build production Microsoft 365 add-in manifests (TC-ADM-01, TC-ADM-02).
 *
 * Replaces https://localhost:3000 (and localhost domain entries) in:
 *   - manifests/unified-manifest.json
 *   - manifests/manifest-excel-word-ppt.xml
 *   - manifests/manifest-outlook.xml
 * with the target HTTPS production origin so M365 Admin Center Integrated Apps
 * validation passes without localhost references.
 *
 * Usage:
 *   GEMINI_AGENT_PUBLIC_URL=https://m365.gemini-agent.firm.com node scripts/build-production-manifests.mjs
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const srcDir = path.join(rootDir, 'manifests');
const outDir = path.resolve(process.env.GEMINI_AGENT_MANIFEST_OUT_DIR || path.join(rootDir, 'manifests', 'dist'));

const rawUrl = (process.env.GEMINI_AGENT_PUBLIC_URL || process.argv[2] || '').trim().replace(/\/+$/, '');
if (!rawUrl || !rawUrl.startsWith('https://')) {
  console.error(
    'Usage: GEMINI_AGENT_PUBLIC_URL=https://your-production-domain.example.com node scripts/build-production-manifests.mjs'
  );
  process.exit(1);
}

const parsed = new URL(rawUrl);
if (parsed.hostname === 'localhost' || parsed.hostname === '127.0.0.1') {
  console.error(`Refusing production manifest build with loopback hostname '${parsed.hostname}'.`);
  process.exit(1);
}

fs.mkdirSync(outDir, { recursive: true });

for (const filename of ['unified-manifest.json', 'manifest-excel-word-ppt.xml', 'manifest-outlook.xml']) {
  const srcPath = path.join(srcDir, filename);
  const raw = fs.readFileSync(srcPath, 'utf8');
  let rewritten = raw
    .replaceAll('https://localhost:3000', rawUrl)
    .replaceAll('http://localhost:5173', rawUrl)
    .replaceAll('http://127.0.0.1:8787', rawUrl)
    .replaceAll('localhost:3000', parsed.host)
    .replaceAll('localhost:5173', parsed.host)
    .replaceAll('127.0.0.1:8787', parsed.host)
    .replaceAll('"localhost"', JSON.stringify(parsed.hostname))
    .replaceAll('>https://localhost<', `>${parsed.origin}<`);
  if (filename.endsWith('.json')) {
    const obj = JSON.parse(rewritten);
    obj.validDomains = Array.from(new Set([parsed.host, 'accounts.google.com', 'login.microsoftonline.com']));
    rewritten = `${JSON.stringify(obj, null, 2)}\n`;
  }
  if (/localhost|127\.0\.0\.1/i.test(rewritten)) {
    throw new Error(`Residual localhost reference detected in ${filename}`);
  }
  const dstPath = path.join(outDir, filename);
  fs.writeFileSync(dstPath, rewritten, 'utf8');
  console.log(`✓ Built ${path.relative(rootDir, dstPath)} -> ${rawUrl}`);
}
