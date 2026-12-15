// KaTeX'in sembol tablosundan LaTeX komutu -> Unicode eşlemesi üretir.
import fs from 'node:fs';
const src = fs.readFileSync(new URL('../node_modules/katex/dist/katex.mjs', import.meta.url), 'utf8');
const re = /defineSymbol\((math|text),\s*\w+,\s*\w+,\s*("(?:[^"\\]|\\.)*"|null),\s*"((?:[^"\\]|\\.)*)"/g;
const math = {}, text = {};
let m;
while ((m = re.exec(src))) {
  if (m[2] === 'null') continue;
  const ch = JSON.parse(m[2]);
  const name = JSON.parse('"' + m[3] + '"');
  const t = m[1] === 'math' ? math : text;
  if (!(name in t)) t[name] = ch;
}
const out = `// Otomatik üretildi (scripts/gen-symbols.mjs) — KaTeX ${JSON.parse(fs.readFileSync(new URL('../node_modules/katex/package.json', import.meta.url))).version} sembol tablosu, MIT lisansı.\nexport const MATH_SYMBOLS = ${JSON.stringify(math)};\nexport const TEXT_SYMBOLS = ${JSON.stringify(text)};\n`;
fs.writeFileSync(new URL('../site/js/symbols.js', import.meta.url), out);
console.log('math', Object.keys(math).length, 'text', Object.keys(text).length);
