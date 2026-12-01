// Bundles src/ui/app.js + src/ui/card.js with @modelcontextprotocol/ext-apps into
// self-contained HTML files at dist/app.html and dist/card.html (Antigravity MCP Apps CSP).
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..', '..');
const distDir = path.join(repoRoot, 'dist');
fs.mkdirSync(distDir, { recursive: true });

async function buildBundle({ templateName, entryName, outName, placeholder }) {
  const templatePath = path.join(__dirname, templateName);
  const entryPath = path.join(__dirname, entryName);
  const outHtml = path.join(distDir, outName);

  const built = await esbuild.build({
    entryPoints: [entryPath],
    bundle: true,
    format: 'iife',
    target: ['chrome120'],
    minify: true,
    write: false,
    define: {
      'process.env.NODE_ENV': '"production"',
    },
  });

  const jsBundle = built.outputFiles[0].text;
  const template = fs.readFileSync(templatePath, 'utf8');
  if (!template.includes(placeholder)) {
    throw new Error(`src/ui/${templateName} must contain ${placeholder} placeholder`);
  }
  const html = template.replace(placeholder, () => `<script>${jsBundle}</script>`);
  fs.writeFileSync(outHtml, html, 'utf8');
  console.log(`Built ${outHtml} (${(Buffer.byteLength(html, 'utf8') / 1024).toFixed(1)} KB)`);
}

await buildBundle({
  templateName: 'index.html',
  entryName: 'app.js',
  outName: 'app.html',
  placeholder: '<!--APP_SCRIPT-->',
});

await buildBundle({
  templateName: 'card.html',
  entryName: 'card.js',
  outName: 'card.html',
  placeholder: '<!--CARD_SCRIPT-->',
});
