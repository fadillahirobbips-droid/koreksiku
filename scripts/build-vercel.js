const fs = require('fs');
const path = require('path');

const rootDir = path.resolve(__dirname, '..');
const outDir = path.join(rootDir, 'public');

if (!fs.existsSync(outDir)) {
  fs.mkdirSync(outDir, { recursive: true });
}

const indexHtml = fs.readFileSync(path.join(rootDir, 'index.html'), 'utf8');
const cssHtml = fs.readFileSync(path.join(rootDir, 'css.html'), 'utf8');
const jsHtml = fs.readFileSync(path.join(rootDir, 'js.html'), 'utf8');

const cssBody = cssHtml.replace(/^\s*<style[^>]*>/i, '').replace(/<\/style>\s*$/i, '');
const jsBody = jsHtml.replace(/^\s*<script[^>]*>/i, '').replace(/<\/script>\s*$/i, '');

fs.writeFileSync(path.join(outDir, 'styles.css'), cssBody.trim() + '\n', 'utf8');
fs.writeFileSync(path.join(outDir, 'app.js'), jsBody.trim() + '\n', 'utf8');

let builtHtml = indexHtml
  .replace(/<\?!=\s*include\(['"]css['"]\);\s*\?>/, '<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=5, viewport-fit=cover">\n  <link rel="stylesheet" href="/styles.css">')
  .replace(/<\?!=\s*include\(['"]js['"]\);\s*\?>/, '<script src="/app.js"></script>');

if (builtHtml.includes('<?!=')) {
  throw new Error('Unresolved Apps Script include tag found in built public/index.html');
}

fs.writeFileSync(path.join(outDir, 'index.html'), builtHtml, 'utf8');
console.log('Vercel static bundle built cleanly into public/');
