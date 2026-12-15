// Eski masaüstü MathType (Equation.DSMT4) formüllerini okur:
//   OLE dosyası (oleObjectN.bin) -> "Equation Native" akışı -> MTEF v5 -> LaTeX
// Biçim: Wiris "MathType MTEF v.5" ve "MTEF Storage" belgeleri.
import { MATH_SYMBOLS } from './symbols.js?v=1.2.1';

// ---------------------------------------------------------------- OLE (CFB) okuyucu
export function readOleStream(bytes, wanted = 'Equation Native') {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (o) => dv.getUint16(o, true);
  const u32 = (o) => dv.getUint32(o, true);
  if (u32(0) !== 0xe011cfd0 || u32(4) !== 0xe11ab1a1) throw new Error('OLE dosyası değil');
  const secSize = 1 << u16(30);
  const miniSize = 1 << u16(32);
  const nFatSecs = u32(44);
  const dirStart = u32(48);
  const miniCutoff = u32(56);
  const miniFatStart = u32(60);
  const difStart = u32(68);
  const nDif = u32(72);
  const secOff = (s) => (s + 1) * secSize;

  // FAT sektör listesi (ilk 109'u başlıkta, gerisi DIFAT zincirinde)
  const fatSecs = [];
  for (let i = 0; i < 109 && fatSecs.length < nFatSecs; i++) fatSecs.push(u32(76 + i * 4));
  let d = difStart;
  for (let k = 0; k < nDif && fatSecs.length < nFatSecs; k++) {
    const per = secSize / 4 - 1;
    for (let i = 0; i < per && fatSecs.length < nFatSecs; i++) fatSecs.push(u32(secOff(d) + i * 4));
    d = u32(secOff(d) + per * 4);
  }
  const fat = [];
  for (const s of fatSecs) for (let i = 0; i < secSize / 4; i++) fat.push(u32(secOff(s) + i * 4));
  const chain = (start, table) => {
    const out = [];
    for (let s = start, n = 0; s < 0xfffffffa && n < 1e6; s = table[s], n++) out.push(s);
    return out;
  };
  const readChain = (start, size) => {
    const out = new Uint8Array(size);
    let p = 0;
    for (const s of chain(start, fat)) {
      const n = Math.min(secSize, size - p);
      if (n <= 0) break;
      out.set(bytes.subarray(secOff(s), secOff(s) + n), p);
      p += n;
    }
    return out;
  };

  // Dizin
  const dirSecs = chain(dirStart, fat);
  const entries = [];
  for (const s of dirSecs) {
    for (let i = 0; i < secSize / 128; i++) {
      const o = secOff(s) + i * 128;
      const nameLen = u16(o + 64);
      let name = '';
      for (let c = 0; c + 2 < nameLen; c += 2) name += String.fromCharCode(u16(o + c));
      entries.push({ name, type: bytes[o + 66], start: u32(o + 116), size: u32(o + 120) });
    }
  }
  const root = entries[0];
  const entry = entries.find((e) => e.type === 2 && e.name === wanted);
  if (!entry) throw new Error(`"${wanted}" akışı yok`);
  if (entry.size >= miniCutoff) return readChain(entry.start, entry.size);

  // Küçük akış: mini akış içinden
  const miniStream = readChain(root.start, root.size);
  const miniFat = [];
  for (const s of chain(miniFatStart, fat)) for (let i = 0; i < secSize / 4; i++) miniFat.push(u32(secOff(s) + i * 4));
  const out = new Uint8Array(entry.size);
  let p = 0;
  for (const s of chain(entry.start, miniFat)) {
    const n = Math.min(miniSize, entry.size - p);
    if (n <= 0) break;
    out.set(miniStream.subarray(s * miniSize, s * miniSize + n), p);
    p += n;
  }
  return out;
}

// ---------------------------------------------------------------- MTEF v5 ayrıştırıcı
const REC = { END: 0, LINE: 1, CHAR: 2, TMPL: 3, PILE: 4, MATRIX: 5, EMBELL: 6, RULER: 7, FONT_STYLE_DEF: 8, SIZE: 9, FULL: 10, SUB: 11, SUB2: 12, SYM: 13, SUBSYM: 14, COLOR: 15, COLOR_DEF: 16, FONT_DEF: 17, EQN_PREFS: 18, ENCODING_DEF: 19 };

class Reader {
  constructor(b) { this.b = b; this.p = 0; }
  u8() { if (this.p >= this.b.length) throw new Error('MTEF beklenenden kısa'); return this.b[this.p++]; }
  u16() { const v = this.b[this.p] | (this.b[this.p + 1] << 8); this.p += 2; return v; }
  uint() { const v = this.u8(); return v === 0xff ? this.u16() : v; }
  cstr() { let s = ''; for (let c = this.u8(); c; c = this.u8()) s += String.fromCharCode(c); return s; }
  nudge() { const a = this.u8(), b = this.u8(); if (a === 128 && b === 128) { this.u16(); this.u16(); } }
  dims(n) { // yarım bayt dizisi
    let half = null;
    const nib = () => { if (half !== null) { const h = half; half = null; return h; } const v = this.u8(); half = v & 0x0f; return v >> 4; };
    for (let i = 0; i < n; i++) { nib(); while (nib() !== 0x0f); }
  }
  ruler() { const n = this.u8(); for (let i = 0; i < n; i++) { this.u8(); this.u16(); } }
}

export function parseMtef(bytes) {
  const r = new Reader(bytes);
  const version = r.u8();
  if (version !== 5) throw new Error(`MTEF sürümü ${version} desteklenmiyor`);
  r.u8(); r.u8(); r.u8(); r.u8(); // platform, ürün, sürüm, alt sürüm
  r.cstr(); // uygulama anahtarı
  r.u8(); // denklem seçenekleri
  return { body: readList(r, true) };
}

function readList(r, top = false) {
  const items = [];
  for (;;) {
    if (r.p >= r.b.length) { if (top) return items; throw new Error('MTEF beklenenden kısa'); }
    const tag = r.u8();
    if (tag === REC.END) return items;
    const obj = readRecord(r, tag);
    if (obj) items.push(obj);
  }
}

function readRecord(r, tag) {
  switch (tag) {
    case REC.LINE: {
      const o = r.u8();
      if (o & 0x08) r.nudge();
      if (o & 0x04) r.u16();
      if (o & 0x02) { r.u8(); r.u8(); r.ruler(); }
      return { t: 'line', items: o & 0x01 ? [] : readList(r), isNull: !!(o & 0x01) };
    }
    case REC.CHAR: {
      const o = r.u8();
      if (o & 0x08) r.nudge();
      const tf = r.u8() - 128;
      let code = null;
      if (!(o & 0x20)) code = r.u16();
      let pos8 = null;
      if (o & 0x04) pos8 = r.u8();
      if (o & 0x10) r.u16();
      const embell = o & 0x01 ? readList(r).filter((x) => x.t === 'embell').map((x) => x.code) : [];
      return { t: 'char', tf, code: code ?? pos8, funcStart: !!(o & 0x02), embell };
    }
    case REC.TMPL: {
      const o = r.u8();
      if (o & 0x08) r.nudge();
      const sel = r.u8();
      let v = r.u8();
      if (v & 0x80) v = (v & 0x7f) | (r.u8() << 8);
      r.u8(); // şablona özel seçenekler
      return { t: 'tmpl', sel, v, kids: readList(r) };
    }
    case REC.PILE: {
      const o = r.u8();
      if (o & 0x08) r.nudge();
      const halign = r.u8();
      r.u8(); // valign
      if (o & 0x02) { r.u8(); r.u8(); r.ruler(); }
      return { t: 'pile', halign, kids: readList(r) };
    }
    case REC.MATRIX: {
      const o = r.u8();
      if (o & 0x08) r.nudge();
      r.u8(); // valign
      const hjust = r.u8();
      r.u8(); // vjust
      const rows = r.u8(), cols = r.u8();
      r.p += Math.ceil(((rows + 1) * 2) / 8) + Math.ceil(((cols + 1) * 2) / 8);
      return { t: 'matrix', rows, cols, hjust, kids: readList(r) };
    }
    case REC.EMBELL: {
      const o = r.u8();
      if (o & 0x08) r.nudge();
      return { t: 'embell', code: r.u8() };
    }
    case REC.RULER: r.ruler(); return null;
    case REC.FONT_STYLE_DEF: r.uint(); r.u8(); return null;
    case REC.SIZE: {
      const l = r.u8();
      if (l === 101) r.u16(); else if (l === 100) { r.u8(); r.u16(); } else r.u8();
      return null;
    }
    case REC.FULL: case REC.SUB: case REC.SUB2: case REC.SYM: case REC.SUBSYM: return null;
    case REC.COLOR: r.uint(); return null;
    case REC.COLOR_DEF: {
      const o = r.u8();
      for (let i = 0; i < (o & 0x01 ? 4 : 3); i++) r.u16();
      if (o & 0x04) r.cstr();
      return null;
    }
    case REC.FONT_DEF: r.uint(); r.cstr(); return null;
    case REC.EQN_PREFS: {
      r.u8();
      r.dims(r.u8());
      r.dims(r.u8());
      const n = r.u8();
      for (let i = 0; i < n; i++) if (r.u8()) r.u8();
      return null;
    }
    case REC.ENCODING_DEF: r.cstr(); return null;
    default:
      if (tag >= 100) { const len = r.uint(); r.p += len; return null; }
      throw new Error(`Bilinmeyen MTEF kaydı ${tag} (konum ${r.p - 1})`);
  }
}

// ---------------------------------------------------------------- MTEF -> LaTeX
const TF = { TEXT: 1, FUNCTION: 2, VARIABLE: 3, LCGREEK: 4, UCGREEK: 5, SYMBOL: 6, VECTOR: 7, NUMBER: 8, USER1: 9, USER2: 10, MTEXTRA: 11 };

const FUNCS = new Set(['sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan', 'sinh', 'cosh', 'tanh', 'coth', 'ln', 'log', 'lg', 'exp', 'lim', 'max', 'min', 'sup', 'inf', 'det', 'gcd', 'deg', 'dim', 'ker', 'arg', 'Pr', 'liminf', 'limsup']);

// Unicode -> LaTeX komutu (KaTeX tablosunun tersi; harf/rakam olmayanlar)
const REVERSE = (() => {
  const m = {};
  const prefer = { '−': '-', '≤': '\\le', '≥': '\\ge', '≠': '\\ne', '→': '\\to', '∞': '\\infty', '⋅': '\\cdot', '·': '\\cdot', '×': '\\times', '÷': '\\div', '±': '\\pm', '∓': '\\mp', '′': "'", '∈': '\\in', '∉': '\\notin', '∪': '\\cup', '∩': '\\cap', '⊂': '\\subset', '⊆': '\\subseteq', '∅': '\\emptyset', '⇒': '\\Rightarrow', '⇔': '\\Leftrightarrow', '≈': '\\approx', '∠': '\\angle', '△': '\\triangle', '∥': '\\parallel', '⊥': '\\perp', '≅': '\\cong', '∼': '\\sim', '°': '^{\\circ}', '∘': '\\circ', '∂': '\\partial', '∇': '\\nabla', '∑': '\\sum', '∫': '\\int', '…': '\\ldots', '⋯': '\\cdots', '{': '\\{', '}': '\\}', '%': '\\%', '#': '\\#', '&': '\\&', '|': '|', '‖': '\\|', '\\': '\\backslash', '∖': '\\setminus', '∀': '\\forall', '∃': '\\exists', '¬': '\\neg', '∧': '\\wedge', '∨': '\\vee', '≡': '\\equiv', '∝': '\\propto', '↔': '\\leftrightarrow', '←': '\\leftarrow', '⟶': '\\longrightarrow', 'ℝ': '\\mathbb{R}', 'ℕ': '\\mathbb{N}', 'ℤ': '\\mathbb{Z}', 'ℚ': '\\mathbb{Q}', 'ℂ': '\\mathbb{C}', 'ℓ': '\\ell', 'ı': '\\imath' };
  for (const [cmd, ch] of Object.entries(MATH_SYMBOLS)) {
    if (/^\\[a-zA-Z]+$/.test(cmd) && !(ch in m)) m[ch] = cmd;
  }
  return { ...m, ...prefer };
})();

// MT Extra özel kodları
const MTEXTRA = {
  0xef00: '', 0xef01: '\\,', 0xef02: '\\:', 0xef03: '\\;', 0xef04: '\\quad', 0xef05: '', 0xef06: '', 0xef07: '', 0xef08: '\\!',
  0xec0b: '\\cdots', 0x2026: '\\ldots', 0x22ef: '\\cdots', 0x22ee: '\\vdots', 0x22f1: '\\ddots',
  0xe98f: '\\to', 0xeb05: "'", 0xeb06: "''",
};

const EMBELL = {
  2: '\\dot', 3: '\\ddot', 4: '\\dddot', 8: '\\tilde', 9: '\\hat', 11: '\\vec', 12: '\\overleftarrow', 13: '\\overleftrightarrow',
  17: '\\bar', 19: '\\overgroup', 10: '\\cancel', 16: '\\cancel',
};
const PRIME = { 5: "'", 6: "''", 18: "'''", 7: '`' };

function charLatex(c) {
  const ch = String.fromCodePoint(c.code ?? 0x3f);
  if (c.tf === TF.MTEXTRA || (c.code >= 0xe000 && c.code <= 0xf8ff)) {
    if (c.code in MTEXTRA) return MTEXTRA[c.code];
  }
  if (/[A-Za-z0-9]/.test(ch)) return ch;
  if (ch === ' ') return ' ';
  if (/[()[\]+=<>,.;:!?/'-]/.test(ch)) return ch;
  if (ch === '*') return '\\ast ';
  if (ch in REVERSE) {
    const s = REVERSE[ch];
    return /^\\[a-zA-Z]+$/.test(s) ? s + ' ' : s;
  }
  return ch; // Türkçe harfler vb. (metin içinde)
}

function withEmbell(lat, c) {
  let s = lat;
  for (const e of c.embell) {
    if (PRIME[e]) s += PRIME[e];
    else if (EMBELL[e]) s = `${EMBELL[e]}{${s}}`;
  }
  return s;
}

const latexOfLine = (line) => (line && line.t === 'line' ? items(line.items) : line ? items([line]) : '');
const kid = (t, i) => (t.kids[i] && t.kids[i].t === 'line' ? t.kids[i] : null);
const brace = (s) => `{${s.trim()}}`;

const FENCE_CHARS = { 0x28: '(', 0x29: ')', 0x5b: '[', 0x5d: ']', 0x7b: '\\{', 0x7d: '\\}', 0x7c: '|', 0x2016: '\\|', 0x2329: '\\langle', 0x232a: '\\rangle', 0x27e8: '\\langle', 0x27e9: '\\rangle', 0x230a: '\\lfloor', 0x230b: '\\rfloor', 0x2308: '\\lceil', 0x2309: '\\rceil' };
const DEFAULT_FENCES = { 0: ['\\langle', '\\rangle'], 1: ['(', ')'], 2: ['\\{', '\\}'], 3: ['[', ']'], 4: ['|', '|'], 5: ['\\|', '\\|'], 6: ['\\lfloor', '\\rfloor'], 7: ['\\lceil', '\\rceil'], 8: ['[', '['] };

function tmpl(t) {
  const v = t.v;
  const sel = t.sel;
  if (sel <= 8) {
    const chars = t.kids.filter((k) => k.t === 'char');
    const [dl, dr] = DEFAULT_FENCES[sel];
    let l = '.', rr = '.';
    let ci = 0;
    if (v & 1) l = chars[ci] ? FENCE_CHARS[chars[ci++].code] || dl : dl;
    if (v & 2) rr = chars[ci] ? FENCE_CHARS[chars[ci].code] || dr : dr;
    return `\\left${l}${latexOfLine(kid(t, 0))}\\right${rr}`;
  }
  switch (sel) {
    case 9: { // aralık
      const chars = t.kids.filter((k) => k.t === 'char');
      const l = chars[0] ? FENCE_CHARS[chars[0].code] || '(' : '(';
      const rr = chars[1] ? FENCE_CHARS[chars[1].code] || ')' : ')';
      return `\\left${l}${latexOfLine(kid(t, 0))}\\right${rr}`;
    }
    case 10: { // kök: [kök içi][derece]
      const radicand = latexOfLine(kid(t, 0));
      const index = latexOfLine(kid(t, 1)).trim();
      return v & 1 && index ? `\\sqrt[${index}]${brace(radicand)}` : `\\sqrt${brace(radicand)}`;
    }
    case 11: {
      const n = latexOfLine(kid(t, 0)), d = latexOfLine(kid(t, 1));
      if (v & 2) return `${brace(n)}/${brace(d)}`;
      return `\\frac${brace(n)}${brace(d)}`;
    }
    case 12: return `\\underline${brace(latexOfLine(kid(t, 0)))}`;
    case 13: return `\\overline${brace(latexOfLine(kid(t, 0)))}`;
    case 14: { // ok üstünde/altında metin
      const top = latexOfLine(kid(t, 0)), bot = latexOfLine(kid(t, 1));
      const cmd = v & 0x02 ? (v & 0x08 ? '\\xLeftarrow' : '\\xRightarrow') : v & 0x08 ? '\\xleftarrow' : '\\xrightarrow';
      return `${cmd}${bot.trim() ? `[${bot}]` : ''}${brace(top)}`;
    }
    case 15: case 16: case 17: case 18: case 19: case 20: case 21: case 22: {
      const opChar = t.kids.find((k) => k.t === 'char');
      let op = { 15: '\\int', 16: '\\sum', 17: '\\prod', 18: '\\coprod', 19: '\\bigcup', 20: '\\bigcap', 21: '\\int', 22: '\\sum' }[sel];
      if (sel === 15) {
        const count = v & 0x03;
        op = v & 0x04 ? ['\\oint', '\\oint', '\\oiint', '\\oiiint'][count] : ['\\int', '\\int', '\\iint', '\\iiint'][count];
      } else if (opChar && REVERSE[String.fromCodePoint(opChar.code)]) {
        op = REVERSE[String.fromCodePoint(opChar.code)];
      }
      const main = latexOfLine(kid(t, 0));
      // Belgeye göre büyük operatör çocuk sırası: ana, üst, alt, işaret
      const upper = latexOfLine(kid(t, 1)).trim();
      const lower = latexOfLine(kid(t, 2)).trim();
      let s = op;
      if (lower) s += `_${brace(lower)}`;
      if (upper) s += `^${brace(upper)}`;
      return `${s} ${main}`;
    }
    case 23: { // limit: [ana][alt][üst]
      const main = latexOfLine(kid(t, 0)).trim() || '\\lim';
      const lower = latexOfLine(kid(t, 1)).trim();
      const upper = latexOfLine(kid(t, 2)).trim();
      let s = main;
      if (lower) s += `_${brace(lower)}`;
      if (upper) s += `^${brace(upper)}`;
      return s + ' ';
    }
    case 24: case 25: {
      const main = latexOfLine(kid(t, 0)), lab = latexOfLine(kid(t, 1)).trim();
      if (v & 1) return `\\overbrace${brace(main)}${lab ? `^${brace(lab)}` : ''}`;
      return `\\underbrace${brace(main)}${lab ? `_${brace(lab)}` : ''}`;
    }
    case 26: return `${latexOfLine(kid(t, 1))}\\,\\overline{\\smash{)}\\,${latexOfLine(kid(t, 0))}}`;
    case 27: case 28: case 29: { // alt/üst indis: önceki öğeye bağlanır
      const sub = latexOfLine(kid(t, 0)).trim();
      const sup = latexOfLine(kid(t, 1)).trim();
      let s = '';
      if (sub) s += `_${brace(sub)}`;
      if (sup) s += `^${brace(sup)}`;
      return { script: s };
    }
    case 31: return `\\overrightarrow${brace(latexOfLine(kid(t, 0)))}`;
    case 32: return `\\widetilde${brace(latexOfLine(kid(t, 0)))}`;
    case 33: return `\\widehat${brace(latexOfLine(kid(t, 0)))}`;
    case 34: return `\\overgroup${brace(latexOfLine(kid(t, 0)))}`;
    case 36: return `\\cancel${brace(latexOfLine(kid(t, 0)))}`;
    case 37: return `\\boxed${brace(latexOfLine(kid(t, 0)))}`;
    default: return latexOfLine(kid(t, 0));
  }
}

function pile(p) {
  const lines = p.kids.filter((k) => k.t === 'line').map((l) => latexOfLine(l).trim());
  if (p.halign === 4) { // ilişkiye göre hizalı
    const al = lines.map((s) => s.replace(/(\\le|\\ge|\\ne|\\approx|\\equiv|[=<>])/, '&$1'));
    return `\\begin{aligned}${al.join('\\\\')}\\end{aligned}`;
  }
  const col = { 1: 'l', 2: 'c', 3: 'r' }[p.halign] || 'c';
  return `\\begin{array}{${col}}${lines.join('\\\\')}\\end{array}`;
}

function matrix(m) {
  const cells = m.kids.filter((k) => k.t === 'line').map((l) => latexOfLine(l).trim());
  const rows = [];
  for (let i = 0; i < m.rows; i++) rows.push(cells.slice(i * m.cols, (i + 1) * m.cols).join('&'));
  return `\\begin{matrix}${rows.join('\\\\')}\\end{matrix}`;
}

function items(list) {
  let out = '';
  for (let i = 0; i < list.length; i++) {
    const x = list[i];
    if (x.t === 'char') {
      // Fonksiyon adı (sin, cos, lim, ...): ardışık FUNCTION karakterleri
      if (x.tf === TF.FUNCTION && /[A-Za-z]/.test(String.fromCodePoint(x.code))) {
        let name = String.fromCodePoint(x.code);
        while (i + 1 < list.length && list[i + 1].t === 'char' && list[i + 1].tf === TF.FUNCTION && !list[i + 1].funcStart && /[A-Za-z]/.test(String.fromCodePoint(list[i + 1].code))) name += String.fromCodePoint(list[++i].code);
        out += FUNCS.has(name) ? `\\${name} ` : `\\operatorname{${name}} `;
        continue;
      }
      // Düz metin
      if (x.tf === TF.TEXT) {
        let txt = String.fromCodePoint(x.code);
        while (i + 1 < list.length && list[i + 1].t === 'char' && list[i + 1].tf === TF.TEXT) txt += String.fromCodePoint(list[++i].code);
        if (!txt.trim()) continue; // MathType'ın elle eklenmiş boşlukları
        if (/^[0-9.,()+=\-\s]+$/.test(txt)) { out += txt.trim(); continue; }
        out += `\\text{${txt.replace(/[{}\\]/g, '')}}`;
        continue;
      }
      let s = charLatex(x);
      if (x.tf === TF.VECTOR && /^[A-Za-z]$/.test(s)) s = `\\mathbf{${s}}`;
      out += withEmbell(s, x);
      continue;
    }
    if (x.t === 'tmpl') {
      const r = tmpl(x);
      if (typeof r === 'object') {
        if (!out.trim()) out += '{}';
        out = out.replace(/\s+$/, '') + r.script;
      } else out += r;
      continue;
    }
    if (x.t === 'line') { out += latexOfLine(x); continue; }
    if (x.t === 'pile') { out += pile(x); continue; }
    if (x.t === 'matrix') { out += matrix(x); continue; }
  }
  return out;
}

export function mtefToLatex(mtef) {
  return items(mtef.body).replace(/\s+/g, ' ').replace(/\s*([{}^_])\s*/g, '$1').replace(/\\([a-zA-Z]+)\{/g, '\\$1{').trim();
}

/** OLE nesnesinin ham baytlarından LaTeX */
export function oleToLatex(oleBytes) {
  const native = readOleStream(oleBytes, 'Equation Native');
  const hdr = native[0] | (native[1] << 8);
  return mtefToLatex(parseMtef(native.subarray(hdr)));
}
