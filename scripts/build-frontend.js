'use strict';
// Assembles public/index.html from the original template + CSS + React source.
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
const rd = f => fs.readFileSync(path.join(root, 'src', f), 'utf8');

let html = rd('index.html');
const css = rd('CSS.html');
let js = rd('JavaScript.html');

// product images / logo were Google Drive file ids -> now files served from /uploads
js = js.split("'https://lh3.google.com/u/0/d/' + ").join("'/uploads/' + ");

const swap = (s, from, to, once) => {
  if (!s.includes(from)) throw new Error('Build: pattern not found: ' + from);
  return once ? s.replace(from, () => to) : s.split(from).join(to);
};
// 1) edit the page template FIRST (before the big scripts are inserted, so only the real <head> is touched)
html = swap(html, 'href="?manifest=1"', 'href="/manifest.json"');
html = swap(html, "register('?sw=1', { scope: './' })", "register('/sw.js', { scope: '/' })");
html = swap(html, '<title>', '<script src="/shim.js"></script>\n  <title>', true);
// 2) now insert CSS and the React source (function replacers: no special handling of $ in the code)
html = swap(html, "<?!= include('CSS'); ?>", css, true);
html = swap(html, "<?!= include('JavaScript'); ?>", js, true);

if (html.split('/shim.js').length !== 2) throw new Error('Build check failed: shim must appear exactly once');
fs.writeFileSync(path.join(root, 'public', 'index.html'), html);
console.log('Built public/index.html (' + Math.round(html.length / 1024) + ' KB)');
