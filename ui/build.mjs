import esbuild from 'esbuild';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const outHtml = path.resolve(__dirname, '../src/excel_mcp/assets/app.html');

const jsResult = await esbuild.build({
  entryPoints: [path.join(__dirname, 'src/main.js')],
  bundle: true,
  format: 'iife',
  minify: true,
  write: false,
});

const bundledJs = jsResult.outputFiles[0].text;
const template = fs.readFileSync(path.join(__dirname, 'src/index.html'), 'utf8');
const marker = '<!-- __INLINE_SCRIPT__ -->';
const idx = template.indexOf(marker);
if (idx === -1) {
  throw new Error('Missing <!-- __INLINE_SCRIPT__ --> in index.html');
}

const finalHtml = `${template.slice(0, idx)}<script>\n${bundledJs}\n</script>${template.slice(idx + marker.length)}`;

fs.mkdirSync(path.dirname(outHtml), { recursive: true });
fs.writeFileSync(outHtml, finalHtml, 'utf8');
console.log(`Built ${outHtml} (${(finalHtml.length / 1024).toFixed(1)} KiB)`);
