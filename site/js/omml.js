// LaTeX -> Word denklemi (OMML) dönüştürücü.
// LaTeX, KaTeX'in ayrıştırıcısıyla ağaca çevrilir; ağaçtan doğrudan Office Math Markup üretilir.
import { MATH_SYMBOLS, TEXT_SYMBOLS } from './symbols.js';

export const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

// MathLive'ın kendine özgü komutları
export const MACROS = {
  '\\placeholder': '',
  '\\differentialD': '\\mathrm{d}',
  '\\capitalDifferentialD': '\\mathrm{D}',
  '\\exponentialE': '\\mathrm{e}',
  '\\imaginaryI': '\\mathrm{i}',
  '\\imaginaryJ': '\\mathrm{j}',
};

const NARY = {
  '\\int': '∫', '\\iint': '∬', '\\iiint': '∭', '\\oint': '∮', '\\oiint': '∯',
  '\\sum': '∑', '\\prod': '∏', '\\coprod': '∐', '\\bigcup': '⋃', '\\bigcap': '⋂',
  '\\bigvee': '⋁', '\\bigwedge': '⋀', '\\bigoplus': '⨁', '\\bigotimes': '⨂', '\\bigsqcup': '⨆',
};
const INTEGRALS = new Set(['\\int', '\\iint', '\\iiint', '\\oint', '\\oiint']);
const LIMIT_FUNCS = new Set(['\\lim', '\\max', '\\min', '\\sup', '\\inf', '\\limsup', '\\liminf', '\\argmax', '\\argmin', '\\det', '\\gcd', '\\Pr']);

const DELIMS = {
  '.': '', '(': '(', ')': ')', '[': '[', ']': ']', '|': '|', '/': '/',
  '\\{': '{', '\\}': '}', '\\lbrace': '{', '\\rbrace': '}', '\\lbrack': '[', '\\rbrack': ']',
  '\\langle': '⟨', '\\rangle': '⟩', '\\lvert': '|', '\\rvert': '|', '\\vert': '|',
  '\\|': '‖', '\\Vert': '‖', '\\lVert': '‖', '\\rVert': '‖',
  '\\lfloor': '⌊', '\\rfloor': '⌋', '\\lceil': '⌈', '\\rceil': '⌉', '<': '⟨', '>': '⟩',
};

const ACCENTS = {
  '\\vec': '⃗', '\\bar': '̅', '\\hat': '̂', '\\widehat': '̂',
  '\\tilde': '̃', '\\widetilde': '̃', '\\dot': '̇', '\\ddot': '̈',
  '\\check': '̌', '\\acute': '́', '\\grave': '̀', '\\breve': '̆',
  '\\mathring': '̊', '\\overgroup': '̑', '\\overarc': '̑',
};
const STRETCHY_TOP = {
  '\\overrightarrow': '→', '\\overleftarrow': '←', '\\overleftrightarrow': '↔',
  '\\Overrightarrow': '⇒', '\\overbrace': '⏞',
};
const STRETCHY_BOTTOM = {
  '\\underrightarrow': '→', '\\underleftarrow': '←', '\\underleftrightarrow': '↔', '\\underbrace': '⏟',
};

const FONTS = {
  mathrm: { sty: 'p' }, textrm: { sty: 'p' }, mathup: { sty: 'p' }, mathnormal: {},
  mathit: { sty: 'i' }, textit: { sty: 'i' },
  mathbf: { sty: 'b' }, textbf: { sty: 'b' }, boldsymbol: { sty: 'bi' }, bm: { sty: 'bi' },
  mathbb: { scr: 'double-struck', sty: 'p' }, Bbb: { scr: 'double-struck', sty: 'p' },
  mathcal: { scr: 'script', sty: 'p' }, mathscr: { scr: 'script', sty: 'p' },
  mathfrak: { scr: 'fraktur', sty: 'p' }, frak: { scr: 'fraktur', sty: 'p' },
  mathsf: { scr: 'sans-serif', sty: 'p' }, textsf: { scr: 'sans-serif', sty: 'p' },
  mathtt: { scr: 'monospace', sty: 'p' }, texttt: { scr: 'monospace', sty: 'p' },
};

const SPACES = {
  '\\,': ' ', '\\thinspace': ' ', '\\:': ' ', '\\>': ' ', '\\medspace': ' ',
  '\\;': ' ', '\\thickspace': ' ', '\\ ': ' ', '~': ' ', ' ': ' ',
  '\\quad': ' ', '\\qquad': '  ', '\\enspace': ' ', '\\!': '', '\\negthinspace': '',
};

export class UnsupportedError extends Error {}

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

function symbol(text, mode = 'math') {
  if (text === '-') return '−';
  if (text === '*') return '∗';
  if (text === "'") return '′';
  const t = mode === 'text' ? (TEXT_SYMBOLS[text] ?? MATH_SYMBOLS[text]) : (MATH_SYMBOLS[text] ?? TEXT_SYMBOLS[text]);
  if (t !== undefined) return t;
  if (text.startsWith('\\')) throw new UnsupportedError(text);
  return text;
}

// ---- Token akışı: ardışık aynı biçimli metin parçaları tek <m:r> içinde birleştirilir ----
const R = (text, ctx) => ({ r: true, text, key: styleKey(ctx), ctx });
const X = (xml) => ({ r: false, xml });
const styleKey = (c) => `${c.nor ? 1 : 0}|${c.sty || ''}|${c.scr || ''}`;

function runXml(text, ctx) {
  let rpr = '';
  if (ctx.nor) rpr += '<m:nor/>';
  if (ctx.scr) rpr += `<m:scr m:val="${ctx.scr}"/>`;
  if (ctx.sty) rpr += `<m:sty m:val="${ctx.sty}"/>`;
  const mr = rpr ? `<m:rPr>${rpr}</m:rPr>` : '';
  const wr = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
  return `<m:r>${mr}${wr}<m:t xml:space="preserve">${esc(text)}</m:t></m:r>`;
}

function xmlOf(tokens) {
  let out = '';
  let buf = null;
  const flush = () => { if (buf && buf.text) out += runXml(buf.text, buf.ctx); buf = null; };
  for (const t of tokens) {
    if (t.r) {
      if (buf && buf.key === t.key) buf.text += t.text;
      else { flush(); buf = { ...t }; }
    } else { flush(); out += t.xml; }
  }
  flush();
  return out;
}

const asList = (n) => (n == null ? [] : Array.isArray(n) ? n : n.type === 'ordgroup' ? n.body : [n]);
const conv = (n, ctx) => xmlOf(seq(asList(n), ctx));
const e = (n, ctx) => `<m:e>${conv(n, ctx)}</m:e>`;

function isRel(n) { return n && n.type === 'atom' && n.family === 'rel'; }
function isBreak(n) {
  return !n || (n.type === 'atom' && (n.family === 'rel' || n.family === 'bin' || n.family === 'punct')) || n.type === 'spacing' || n.type === 'kern';
}
const opName = (op) => (op.type === 'operatorname'
  ? op.body.map((b) => (b.text && b.text.startsWith('\\') ? symbol(b.text) : b.text || '')).join('')
  : op.name.replace(/^\\/, ''));
function isFuncOp(n) {
  return n && ((n.type === 'op' && !n.symbol && !NARY[n.name]) || n.type === 'operatorname');
}
function isNaryOp(n) { return n && n.type === 'op' && !!NARY[n.name]; }
function baseOf(n) { return n && n.type === 'supsub' ? n.base : n; }

// ---- Ana dizi işleyici ----
function seq(nodes, ctx) {
  const out = [];
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    const base = baseOf(n);

    // ∫, ∑ ... : gövde bir sonraki ilişki işaretine (=, <, ≤ ...) kadar
    if (isNaryOp(base)) {
      const body = [];
      while (i + 1 < nodes.length && !isRel(nodes[i + 1])) body.push(nodes[++i]);
      const sub = n.type === 'supsub' ? n.sub : null;
      const sup = n.type === 'supsub' ? n.sup : null;
      const loc = INTEGRALS.has(base.name) ? 'subSup' : 'undOvr';
      out.push(X(
        `<m:nary><m:naryPr><m:chr m:val="${NARY[base.name]}"/><m:limLoc m:val="${loc}"/>` +
        `${sub ? '' : '<m:subHide m:val="1"/>'}${sup ? '' : '<m:supHide m:val="1"/>'}</m:naryPr>` +
        `<m:sub>${conv(sub, ctx)}</m:sub><m:sup>${conv(sup, ctx)}</m:sup><m:e>${xmlOf(seq(body, ctx))}</m:e></m:nary>`));
      continue;
    }

    // sin, log, lim ... : Word fonksiyon yapısı
    if (isFuncOp(base)) {
      const nameXml = xmlOf([R(opName(base), { ...ctx, sty: 'p', nor: false })]);
      let fName = nameXml;
      if (n.type === 'supsub') {
        const limitLike = LIMIT_FUNCS.has(base.name) || base.limits;
        if (limitLike && n.sub && !n.sup) fName = `<m:limLow><m:e>${nameXml}</m:e><m:lim>${conv(n.sub, ctx)}</m:lim></m:limLow>`;
        else if (limitLike && n.sup && !n.sub) fName = `<m:limUpp><m:e>${nameXml}</m:e><m:lim>${conv(n.sup, ctx)}</m:lim></m:limUpp>`;
        else fName = scripts(nameXml, n.sub, n.sup, ctx);
      }
      const arg = [];
      while (i + 1 < nodes.length && !isBreak(nodes[i + 1]) && !isFuncOp(baseOf(nodes[i + 1])) && !isNaryOp(baseOf(nodes[i + 1]))) arg.push(nodes[++i]);
      if (arg.length) out.push(X(`<m:func><m:fName>${fName}</m:fName><m:e>${xmlOf(seq(arg, ctx))}</m:e></m:func>`));
      else out.push(X(fName));
      continue;
    }

    // Türkçe ondalık sayı (3{,}25): tek düz metin parçası, virgülden sonra boşluk olmasın
    if (isDigit(n) && isDecimalComma(nodes[i + 1]) && isDigit(nodes[i + 2])) {
      let s = n.text;
      while (isDecimalComma(nodes[i + 1]) && isDigit(nodes[i + 2])) {
        s += ',';
        i += 2;
        s += nodes[i].text;
        while (isDigit(nodes[i + 1])) s += nodes[++i].text;
      }
      // önceki rakamları da aynı parçaya kat
      while (out.length && out[out.length - 1].r && /^[0-9]+$/.test(out[out.length - 1].text) && out[out.length - 1].key === styleKey(ctx)) s = out.pop().text + s;
      out.push(R(s, { ...ctx, nor: true }));
      continue;
    }

    out.push(...node(n, ctx));
  }
  return out;
}

const isDigit = (n) => n && n.type === 'textord' && /^[0-9]$/.test(n.text);
const isDecimalComma = (n) => n && n.type === 'ordgroup' && n.body.length === 1 && n.body[0].type === 'atom' && n.body[0].text === ',';

function scripts(baseXml, sub, sup, ctx) {
  if (sub && sup) return `<m:sSubSup><m:e>${baseXml}</m:e><m:sub>${conv(sub, ctx)}</m:sub><m:sup>${conv(sup, ctx)}</m:sup></m:sSubSup>`;
  if (sup) return `<m:sSup><m:e>${baseXml}</m:e><m:sup>${conv(sup, ctx)}</m:sup></m:sSup>`;
  if (sub) return `<m:sSub><m:e>${baseXml}</m:e><m:sub>${conv(sub, ctx)}</m:sub></m:sSub>`;
  return baseXml;
}

function onlyPrimes(sup) {
  const l = asList(sup);
  return l.length > 0 && l.every((x) => x.type === 'textord' && x.text === '\\prime') ? l.length : 0;
}

function textBody(nodes, ctx) {
  const out = [];
  for (const n of nodes) {
    if (n.type === 'textord' || n.type === 'mathord') out.push(R(symbol(n.text, 'text'), ctx));
    else if (n.type === 'spacing') out.push(R(n.text === '\\quad' ? ' ' : ' ', ctx));
    else if (n.type === 'font' || n.type === 'text') {
      const f = FONTS[(n.font || '').replace(/^\\/, '')] || {};
      out.push(...textBody(asList(n.body), { ...ctx, ...f, nor: true }));
    } else if (n.type === 'ordgroup' || n.type === 'styling' || n.type === 'color') out.push(...textBody(asList(n.body), ctx));
    else out.push(...node(n, { ...ctx, nor: false }));
  }
  return out;
}

function matrix(arr, ctx) {
  const cols = (arr.cols || []).filter((c) => c.type === 'align');
  const nCols = Math.max(...arr.body.map((r) => r.length), 1);
  let mcs = '';
  for (let c = 0; c < nCols; c++) {
    const a = cols[c] ? cols[c].align : 'c';
    const jc = a === 'l' ? 'left' : a === 'r' ? 'right' : 'center';
    mcs += `<m:mc><m:mcPr><m:count m:val="1"/><m:mcJc m:val="${jc}"/></m:mcPr></m:mc>`;
  }
  const rows = arr.body
    .map((r) => {
      let cells = r.map((cell) => e(cell, ctx)).join('');
      for (let k = r.length; k < nCols; k++) cells += '<m:e/>';
      return `<m:mr>${cells}</m:mr>`;
    }).join('');
  return `<m:m><m:mPr><m:baseJc m:val="center"/><m:plcHide m:val="1"/><m:cGpRule m:val="3"/><m:cGp m:val="10"/><m:mcs>${mcs}</m:mcs></m:mPr>${rows}</m:m>`;
}

function delim(d) {
  if (d == null) return '';
  if (d in DELIMS) return DELIMS[d];
  return symbol(d);
}

function node(n, ctx) {
  switch (n.type) {
    case 'mathord':
      return [R(symbol(n.text), ctx)];
    case 'textord':
      return [R(symbol(n.text), ctx)];
    case 'atom':
      return [R(symbol(n.text), ctx)];
    case 'spacing':
      return [R(SPACES[n.text] ?? ' ', ctx)];
    case 'kern': {
      const d = n.dimension || {};
      const em = d.unit === 'mu' ? d.number / 18 : d.unit === 'em' ? d.number : 0.2;
      if (em <= 0.01) return [];
      return [R(em < 0.2 ? ' ' : em < 0.3 ? ' ' : em < 0.75 ? ' ' : ' ', ctx)];
    }
    case 'ordgroup': {
      // Türkçe ondalık virgül: 3{,}5
      if (n.body.length === 1 && n.body[0].type === 'atom' && n.body[0].family === 'punct') return [R(symbol(n.body[0].text), { ...ctx, nor: true })];
      return seq(n.body, ctx);
    }
    case 'styling': case 'color': case 'mclass': case 'sizing': case 'internal': case 'raisebox': case 'lap': case 'smash': case 'vcenter': case 'pmb': case 'href': case 'html': case 'htmlmathml':
      return seq(asList(n.type === 'htmlmathml' ? n.mathml : n.body), n.type === 'pmb' ? { ...ctx, sty: 'b' } : ctx);
    case 'font': {
      const f = FONTS[n.font.replace(/^\\/, '')];
      if (!f) throw new UnsupportedError('\\' + n.font);
      return seq(asList(n.body), { ...ctx, ...f });
    }
    case 'text':
      return textBody(n.body, { ...ctx, nor: true, ...(FONTS[(n.font || '').replace(/^\\/, '')] || {}) });
    case 'supsub': {
      const primes = n.sup ? onlyPrimes(n.sup) : 0;
      const baseTokens = n.base ? node(n.base, ctx) : [];
      if (primes && !n.sub) return [...baseTokens, R('′'.repeat(primes), { ...ctx, sty: 'p' })];
      const baseXml = xmlOf(baseTokens);
      if (n.base && n.base.type === 'horizBrace') {
        if (n.sub && !n.base.isOver) return [X(`<m:limLow><m:e>${baseXml}</m:e><m:lim>${conv(n.sub, ctx)}</m:lim></m:limLow>`)];
        if (n.sup && n.base.isOver) return [X(`<m:limUpp><m:e>${baseXml}</m:e><m:lim>${conv(n.sup, ctx)}</m:lim></m:limUpp>`)];
      }
      if (n.base && n.base.type === 'op' && n.base.limits) {
        let x = baseXml;
        if (n.sub) x = `<m:limLow><m:e>${x}</m:e><m:lim>${conv(n.sub, ctx)}</m:lim></m:limLow>`;
        if (n.sup) x = `<m:limUpp><m:e>${x}</m:e><m:lim>${conv(n.sup, ctx)}</m:lim></m:limUpp>`;
        return [X(x)];
      }
      if (primes && n.sub) {
        return [X(scripts(baseXml, n.sub, null, ctx)), R('′'.repeat(primes), { ...ctx, sty: 'p' })];
      }
      return [X(scripts(baseXml, n.sub, n.sup, ctx))];
    }
    case 'op':
      if (NARY[n.name]) return [X(`<m:nary><m:naryPr><m:chr m:val="${NARY[n.name]}"/><m:subHide m:val="1"/><m:supHide m:val="1"/></m:naryPr><m:sub/><m:sup/><m:e/></m:nary>`)];
      if (n.symbol) return [R(symbol(n.name), ctx)];
      if (n.body) return seq(asList(n.body), ctx);
      return [R(opName(n), { ...ctx, sty: 'p' })];
    case 'operatorname':
      return [R(opName(n), { ...ctx, sty: 'p' })];
    case 'genfrac': {
      const bar = n.hasBarLine;
      const f = `<m:f>${bar ? '' : '<m:fPr><m:type m:val="noBar"/></m:fPr>'}<m:num>${conv(n.numer, ctx)}</m:num><m:den>${conv(n.denom, ctx)}</m:den></m:f>`;
      if (n.leftDelim || n.rightDelim) {
        return [X(`<m:d><m:dPr><m:begChr m:val="${esc(delim(n.leftDelim))}"/><m:endChr m:val="${esc(delim(n.rightDelim))}"/></m:dPr><m:e>${f}</m:e></m:d>`)];
      }
      return [X(f)];
    }
    case 'sqrt':
      if (n.index) return [X(`<m:rad><m:deg>${conv(n.index, ctx)}</m:deg>${e(n.body, ctx)}</m:rad>`)];
      return [X(`<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>${e(n.body, ctx)}</m:rad>`)];
    case 'leftright': {
      const parts = [[]];
      const seps = [];
      for (const b of n.body) {
        if (b.type === 'middle') { seps.push(delim(b.delim)); parts.push([]); } else parts[parts.length - 1].push(b);
      }
      const sep = seps.length ? `<m:sepChr m:val="${esc(seps[0])}"/>` : '';
      return [X(`<m:d><m:dPr><m:begChr m:val="${esc(delim(n.left))}"/>${sep}<m:endChr m:val="${esc(delim(n.right))}"/></m:dPr>${parts.map((p) => `<m:e>${xmlOf(seq(p, ctx))}</m:e>`).join('')}</m:d>`)];
    }
    case 'leftright-right': case 'middle':
      return [R(delim(n.delim), ctx)];
    case 'delimsizing':
      return [R(delim(n.delim), ctx)];
    case 'array':
      return [X(matrix(n, ctx))];
    case 'accent': {
      const lab = n.label;
      if (STRETCHY_TOP[lab]) return [X(`<m:groupChr><m:groupChrPr><m:chr m:val="${STRETCHY_TOP[lab]}"/><m:pos m:val="top"/><m:vertJc m:val="bot"/></m:groupChrPr>${e(n.base, ctx)}</m:groupChr>`)];
      if (ACCENTS[lab]) return [X(`<m:acc><m:accPr><m:chr m:val="${ACCENTS[lab]}"/></m:accPr>${e(n.base, ctx)}</m:acc>`)];
      throw new UnsupportedError(lab);
    }
    case 'accentUnder': {
      const lab = n.label;
      if (STRETCHY_BOTTOM[lab]) return [X(`<m:groupChr><m:groupChrPr><m:chr m:val="${STRETCHY_BOTTOM[lab]}"/><m:pos m:val="bot"/><m:vertJc m:val="top"/></m:groupChrPr>${e(n.base, ctx)}</m:groupChr>`)];
      throw new UnsupportedError(lab);
    }
    case 'horizBrace': {
      const chr = n.isOver ? '⏞' : '⏟';
      return [X(`<m:groupChr><m:groupChrPr><m:chr m:val="${chr}"/><m:pos m:val="${n.isOver ? 'top' : 'bot'}"/><m:vertJc m:val="${n.isOver ? 'bot' : 'top'}"/></m:groupChrPr>${e(n.base, ctx)}</m:groupChr>`)];
    }
    case 'overline':
      return [X(`<m:bar><m:barPr><m:pos m:val="top"/></m:barPr>${e(n.body, ctx)}</m:bar>`)];
    case 'underline':
      return [X(`<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr>${e(n.body, ctx)}</m:bar>`)];
    case 'enclose': {
      if (n.label === '\\boxed' || n.label === '\\fbox') return [X(`<m:borderBox>${e(n.body, ctx)}</m:borderBox>`)];
      const strike = { '\\cancel': '<m:strikeBLTR m:val="1"/>', '\\bcancel': '<m:strikeTLBR m:val="1"/>', '\\xcancel': '<m:strikeBLTR m:val="1"/><m:strikeTLBR m:val="1"/>', '\\sout': '<m:strikeH m:val="1"/>' }[n.label];
      if (strike) return [X(`<m:borderBox><m:borderBoxPr><m:hideTop m:val="1"/><m:hideBot m:val="1"/><m:hideLeft m:val="1"/><m:hideRight m:val="1"/>${strike}</m:borderBoxPr>${e(n.body, ctx)}</m:borderBox>`)];
      throw new UnsupportedError(n.label);
    }
    case 'phantom': case 'hphantom': case 'vphantom':
      return [X(`<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr>${e(n.body, ctx)}</m:phant>`)];
    case 'xArrow': {
      const chr = { '\\xrightarrow': '→', '\\xleftarrow': '←', '\\xRightarrow': '⇒', '\\xLeftarrow': '⇐', '\\xleftrightarrow': '↔', '\\xLeftrightarrow': '⇔' }[n.label] || '→';
      let x = `<m:groupChr><m:groupChrPr><m:chr m:val="${chr}"/><m:pos m:val="top"/></m:groupChrPr><m:e>${conv(n.body, ctx)}</m:e></m:groupChr>`;
      if (n.below) x = `<m:limLow><m:e>${x}</m:e><m:lim>${conv(n.below, ctx)}</m:lim></m:limLow>`;
      return [X(x)];
    }
    case 'tag':
      return seq(asList(n.body), ctx);
    case 'cr':
      return [];
    default:
      throw new UnsupportedError(n.type);
  }
}

/**
 * LaTeX'i <m:oMath>...</m:oMath> (ya da display için <m:oMathPara>) iç XML'ine çevirir.
 * @param katex KaTeX modülü (katex.__parse için)
 */
export function latexToOmml(katex, latex, { display = false } = {}) {
  const tree = katex.__parse(latex, { throwOnError: true, strict: 'ignore', macros: { ...MACROS }, displayMode: display });
  const inner = xmlOf(seq(tree, {}));
  const math = `<m:oMath>${inner}</m:oMath>`;
  return display ? `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>${math}</m:oMathPara>` : math;
}

/** Word'ün insertOoxml'i için tek paragraflık paket. id verilirse formül bir içerik denetimine sarılır. */
export function buildPackage(mathXml, { tag = null } = {}) {
  const inner = tag
    ? `<w:sdt><w:sdtPr><w:alias w:val="Formül"/><w:tag w:val="${esc(tag)}"/><w15:appearance w15:val="hidden"/></w:sdtPr><w:sdtContent>${mathXml}</w:sdtContent></w:sdt>`
    : mathXml;
  const doc = `<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w:body><w:p>${inner}</w:p></w:body></w:document>`;
  return '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' +
    '</pkg:xmlData></pkg:part>' +
    `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>${doc}</pkg:xmlData></pkg:part>` +
    '</pkg:package>';
}
