// LaTeX -> MathType görünümünde formül resmi (STIX Two / Times uyumlu)
// MathJax (SVG çıktısı) ile çizilir; Word'e hem SVG (keskin baskı/PDF) hem PNG (yedek) olarak girer.
/* global MathJax */

const ready = () => MathJax.startup.promise;

// MathLive'ın kendine özgü komutlarını standart LaTeX'e çevirir
export function normalizeLatex(latex) {
  return latex
    .replace(/\\differentialD/g, '\\mathrm{d}')
    .replace(/\\capitalDifferentialD/g, '\\mathrm{D}')
    .replace(/\\exponentialE/g, '\\mathrm{e}')
    .replace(/\\imaginaryI/g, '\\mathrm{i}')
    .replace(/\\imaginaryJ/g, '\\mathrm{j}')
    .replace(/\\mleft/g, '\\left')
    .replace(/\\mright/g, '\\right')
    .replace(/\\placeholder(\[[^\]]*\])?\{\}/g, '')
    .trim();
}

/**
 * @returns {Promise<{svg:string, png:string, widthPt:number, heightPt:number, depthPt:number}>}
 *   png: base64 (önek yok)
 */
export async function renderLatex(latex, opts = {}) {
  const fontPt = opts.fontPt || 12;
  await ready();
  MathJax.texReset();
  const node = await MathJax.tex2svgPromise(latex, { display: true });
  const svgEl = node.querySelector('svg');
  const err = node.querySelector('[data-mjx-error]');
  if (err) throw new Error(err.getAttribute('data-mjx-error') || 'LaTeX hatası');

  const [, vy, vw, vh] = svgEl.getAttribute('viewBox').split(/\s+/).map(Number);
  const em = (v) => (v / 1000) * fontPt;
  const widthPt = em(vw);
  const heightPt = em(vh);
  const depthPt = Math.max(0, em(vy + vh));

  // Opak beyaz zemin: Word saydam yerlere yapılan tıklamayı yazıya yönlendiriyor;
  // zemin sayesinde formülün her yerine tıklanınca formül seçilir.
  const bg = document.createElementNS('http://www.w3.org/2000/svg', 'rect');
  const [vx0] = svgEl.getAttribute('viewBox').split(/\s+/).map(Number);
  bg.setAttribute('x', vx0);
  bg.setAttribute('y', vy);
  bg.setAttribute('width', vw);
  bg.setAttribute('height', vh);
  bg.setAttribute('fill', '#ffffff');
  svgEl.insertBefore(bg, svgEl.firstChild);
  svgEl.removeAttribute('style');
  svgEl.removeAttribute('role');
  svgEl.removeAttribute('focusable');
  svgEl.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
  svgEl.setAttribute('width', `${widthPt.toFixed(2)}pt`);
  svgEl.setAttribute('height', `${heightPt.toFixed(2)}pt`);
  let svg = new XMLSerializer().serializeToString(svgEl).replace(/currentColor/g, '#000000');
  if (!svg.startsWith('<?xml')) svg = '<?xml version="1.0" encoding="UTF-8"?>' + svg;

  if (opts.noPng) return { svg, widthPt, heightPt, depthPt, fontPt };
  const png = await svgToPng(svg, widthPt, heightPt);
  return { svg, png, widthPt, heightPt, depthPt, fontPt };
}

async function svgToPng(svg, widthPt, heightPt) {
  const scale = 600 / 72; // 600 dpi
  const w = Math.max(1, Math.ceil(widthPt * scale));
  const h = Math.max(1, Math.ceil(heightPt * scale));
  const img = new Image();
  const sized = svg.replace(/width="[^"]*pt"/, `width="${w}"`).replace(/height="[^"]*pt"/, `height="${h}"`);
  img.src = 'data:image/svg+xml;base64,' + utf8ToB64(sized);
  await img.decode();
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const g = canvas.getContext('2d');
  g.fillStyle = '#ffffff';
  g.fillRect(0, 0, w, h);
  g.drawImage(img, 0, 0, w, h);
  return canvas.toDataURL('image/png').split(',')[1];
}

export function utf8ToB64(s) {
  const bytes = new TextEncoder().encode(s);
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}
