import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';
import JSZip from 'jszip';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');

async function copyDir(src, dst) {
  await fsp.mkdir(dst, { recursive: true });
  const entries = await fsp.readdir(src, { withFileTypes: true });
  for (const e of entries) {
    const s = path.join(src, e.name);
    const d = path.join(dst, e.name);
    if (e.isDirectory()) {
      await copyDir(s, d);
    } else if (e.isFile()) {
      await fsp.copyFile(s, d);
    }
  }
}

async function syncPdfJsAssets() {
  const cmapsSrc = path.join(ROOT, 'node_modules', 'pdfjs-dist', 'cmaps');
  const fontsSrc = path.join(ROOT, 'node_modules', 'pdfjs-dist', 'standard_fonts');
  const cmapsDst = path.join(ROOT, 'assets', 'pdfjs', 'cmaps');
  const fontsDst = path.join(ROOT, 'assets', 'pdfjs', 'standard_fonts');

  if (fs.existsSync(cmapsSrc)) {
    await copyDir(cmapsSrc, cmapsDst);
  }
  if (fs.existsSync(fontsSrc)) {
    await copyDir(fontsSrc, fontsDst);
  }
}

async function buildUi() {
  const result = await esbuild.build({
    entryPoints: [path.join(ROOT, 'src', 'app.js')],
    bundle: true,
    minify: true,
    format: 'iife',
    target: ['es2022', 'chrome114'],
    write: false,
    define: {
      'process.env.NODE_ENV': '"production"',
      global: 'window',
    },
  });

  const jsCode = result.outputFiles[0].text;
  const cssCode = await fsp.readFile(path.join(ROOT, 'src', 'styles.css'), 'utf-8');
  const template = await fsp.readFile(path.join(ROOT, 'src', 'template.html'), 'utf-8');

  const safeJs = jsCode.replace(/<\/script>/gi, '<\\/script>');
  const safeCss = cssCode.replace(/<\/style>/gi, '<\\/style>');

  const html = template
    .replace('/*__INLINE_CSS__*/', () => safeCss)
    .replace('/*__INLINE_JS__*/', () => safeJs);

  const distDir = path.join(ROOT, 'dist');
  await fsp.mkdir(distDir, { recursive: true });
  const outPath = path.join(distDir, 'app.html');
  await fsp.writeFile(outPath, html, 'utf-8');

  const bytes = Buffer.byteLength(html, 'utf-8');
  console.log(`Built UI:     ${outPath} (${(bytes / 1024 / 1024).toFixed(2)} MiB)`);
  if (bytes > 9.5 * 1024 * 1024) {
    throw new Error(`UI bundle exceeds safe MCP App size limit (10 MiB): ${bytes} bytes`);
  }
}

async function buildServer() {
  const outPath = path.join(ROOT, 'dist', 'server.mjs');
  await esbuild.build({
    entryPoints: [path.join(ROOT, 'server', 'index.mjs')],
    bundle: true,
    minify: true,
    platform: 'node',
    format: 'esm',
    target: 'node22',
    outfile: outPath,
    external: ['node:*', '@napi-rs/canvas', 'canvas'],
    banner: {
      js: `import { createRequire as __cpCreateRequire } from 'node:module'; const require = __cpCreateRequire(import.meta.url); console.log = (...a) => console.error(...a); console.warn = (...a) => console.error(...a); console.info = (...a) => console.error(...a);`,
    },
  });
  const stat = await fsp.stat(outPath);
  console.log(`Built Server: ${outPath} (${(stat.size / 1024 / 1024).toFixed(2)} MiB)`);
}

async function addPathToZip(zipFolder, diskPath, relPrefix = '') {
  const st = await fsp.stat(diskPath);
  if (st.isDirectory()) {
    const entries = await fsp.readdir(diskPath, { withFileTypes: true });
    for (const e of entries) {
      await addPathToZip(zipFolder, path.join(diskPath, e.name), relPrefix ? `${relPrefix}/${e.name}` : e.name);
    }
  } else if (st.isFile()) {
    const data = await fsp.readFile(diskPath);
    const opts = relPrefix.endsWith('.sh') ? { unixPermissions: 0o755 } : {};
    zipFolder.file(relPrefix, data, opts);
  }
}

async function createFreeZip() {
  const pkg = JSON.parse(await fsp.readFile(path.join(ROOT, 'package.json'), 'utf-8'));
  const ver = pkg.version || '1.1.0';
  const releasesDir = path.resolve(ROOT, '..', 'releases');
  await fsp.mkdir(releasesDir, { recursive: true });
  const zipPath = path.join(releasesDir, `CitePane-Free-v${ver}.zip`);

  const zip = new JSZip();
  const rootFolder = zip.folder(`CitePane-Free-v${ver}`);

  for (const rel of ['plugin.json', 'mcp_config.json', 'LICENSE', 'README.md', 'README.zh-CN.md', 'assets', 'dist', 'rules', 'skills']) {
    const p = path.join(ROOT, rel);
    if (fs.existsSync(p)) await addPathToZip(rootFolder, p, rel);
  }
  // Place install scripts right at top level of the zip AND in scripts/ for effortless 1-click install
  await addPathToZip(rootFolder, path.join(ROOT, 'scripts', 'install.ps1'), 'scripts/install.ps1');
  await addPathToZip(rootFolder, path.join(ROOT, 'scripts', 'install.sh'), 'scripts/install.sh');

  const buf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 9 }, platform: 'UNIX' });
  await fsp.writeFile(zipPath, buf);
  console.log(`Packaged Free Zip: ${zipPath} (${(buf.length / 1024 / 1024).toFixed(2)} MiB)`);
}

async function build() {
  await syncPdfJsAssets();
  await buildUi();
  await buildServer();
  if (process.argv.includes('--zip')) {
    await createFreeZip();
  }
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
