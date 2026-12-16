// Word ile alışveriş: formül resmini OOXML paketine koyma, seçili formülü tanıma.
/* global Word, Office */
import { utf8ToB64 } from './render.js?v=1.2.3';
import { oleToLatex } from './mtef.js?v=1.2.3';

export const TITLE = 'Formül Editörü';
const EMU = 12700; // 1 pt

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/\n/g, '&#10;');

/** Satır içi formül resmi: PNG + SVG, alt metinde LaTeX, taban çizgisine oturtulmuş. */
export function buildPicturePackage(img, latex, { display = false } = {}) {
  const cx = Math.round(img.widthPt * EMU);
  const cy = Math.round(img.heightPt * EMU);
  const drop = Math.round(img.depthPt * 2); // yarım punto
  const alt = esc(latex);
  const run =
    `<w:r><w:rPr>${drop ? `<w:position w:val="-${drop}"/>` : ''}</w:rPr><w:drawing>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="1" name="Formül" title="${TITLE} | ${img.fontPt}" descr="${alt}"/>` +
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
    `<pic:nvPicPr><pic:cNvPr id="0" name="formul.png" descr="${alt}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    '<pic:blipFill><a:blip r:embed="rIdPng"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">' +
    '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/></a:ext></a:extLst></a:blip>' +
    '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const pPr = display ? '<w:pPr><w:jc w:val="center"/></w:pPr>' : '';
  const doc =
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<w:body><w:p>${pPr}${run}</w:p></w:body></w:document>`;
  const rels =
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/formul.png"/>' +
    '<Relationship Id="rIdSvg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/formul.svg"/>' +
    '</Relationships>';
  return '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' +
    '</pkg:xmlData></pkg:part>' +
    `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>${doc}</pkg:xmlData></pkg:part>` +
    `<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>${rels}</pkg:xmlData></pkg:part>` +
    `<pkg:part pkg:name="/word/media/formul.png" pkg:contentType="image/png" pkg:compression="store"><pkg:binaryData>${img.png}</pkg:binaryData></pkg:part>` +
    `<pkg:part pkg:name="/word/media/formul.svg" pkg:contentType="image/svg+xml" pkg:compression="store"><pkg:binaryData>${utf8ToB64(img.svg)}</pkg:binaryData></pkg:part>` +
    '</pkg:package>';
}

function b64ToBytes(b64) {
  const bin = atob(b64.replace(/\s+/g, ''));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/** Bir OOXML paketinde (getOoxml çıktısı) MathType OLE nesnesi varsa LaTeX'ini döndürür. */
export function mathTypeLatexFromOoxml(ooxml) {
  if (!/Equation\.DSMT|Equation\.3/.test(ooxml)) return null;
  const doc = new DOMParser().parseFromString(ooxml, 'application/xml');
  const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
  for (const part of doc.getElementsByTagNameNS(PKG, 'part')) {
    const name = part.getAttributeNS(PKG, 'name') || part.getAttribute('pkg:name') || '';
    if (!/embeddings\/.*\.bin$/i.test(name)) continue;
    const data = part.getElementsByTagNameNS(PKG, 'binaryData')[0];
    if (!data) continue;
    const latex = oleToLatex(b64ToBytes(data.textContent));
    // Nesnenin belgedeki yüksekliği (MathType'ın kendi yazı boyutunu bulmak için)
    const m = ooxml.match(/<v:shape [^>]*style="[^"]*height:([\d.]+)pt/);
    return { latex, heightPt: m ? parseFloat(m[1]) : null };
  }
  throw new Error('MathType nesnesinin verisi Word’den alınamadı');
}

// Office'in eski (ortak) API'si ile seçimin OOXML'i — Word.Range.getOoxml çalışmazsa yedek
function selectedOoxmlCommon() {
  return new Promise((resolve, reject) => {
    Office.context.document.getSelectedDataAsync(Office.CoercionType.Ooxml, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error));
  });
}

export const diag = { last: [] };
const note = (step, e) => { diag.last.push(`${step}: ${e && (e.code || e.name)} ${e && e.message}`); };

/**
 * Seçimde düzenlenebilir bir formül var mı?
 * @returns {Promise<null | {kind:'ours'|'mathtype', latex:string}>}
 */
export async function detectSelection() {
  diag.last = [];
  return Word.run(async (ctx) => {
    const sel = ctx.document.getSelection();
    sel.load('text,isEmpty');
    await ctx.sync();
    // Sadece imleç (seçim yok): formül tıklanmamıştır, Word'ü hiç yormadan çık
    if (sel.isEmpty) return null;
    const t = sel.text || '';
    diag.last.push(`seçim: ${t.length} karakter ${JSON.stringify(t.slice(0, 40))}`);
    // MathType nesneleri çoğu zaman bir EMBED alanının içindedir; seçim metni alan kodunu içerebilir
    const looksLikeObject = t.length <= 3 || /EMBED|Equation/i.test(t);
    if (!looksLikeObject) return null;

    // 1) Bu editörün formül resmi
    try {
      const pics = sel.inlinePictures;
      pics.load('items/altTextTitle,items/altTextDescription,items/height');
      await ctx.sync();
      const ours = pics.items.find((p) => (p.altTextTitle || '').startsWith(TITLE));
      if (ours && pics.items.length === 1) {
        const fontPt = parseFloat((ours.altTextTitle.split('|')[1] || '').trim()) || null;
        ctx.trackedObjects.add(sel);
        await ctx.sync();
        return { kind: 'ours', latex: ours.altTextDescription || '', fontPt, heightPt: ours.height || null, range: sel };
      }
    } catch (e) { note('resim', e); }

    // 2) MathType nesnesi: önce Word API, olmazsa ortak API, olmazsa paragrafın tamamı
    const tries = [
      ['getOoxml', async () => { const o = sel.getOoxml(); await ctx.sync(); return o.value; }],
      ['getSelectedDataAsync', () => Promise.race([selectedOoxmlCommon(), new Promise((_, rej) => setTimeout(() => rej(new Error('zaman aşımı')), 2500))])],
      ['paragraf', async () => {
        const o = sel.paragraphs.getFirst().getOoxml(); await ctx.sync();
        const n = (o.value.match(/ProgID="Equation\.DSMT/g) || []).length;
        return n === 1 ? o.value : null; // birden fazla formül varsa hangisi olduğunu bilemeyiz
      }],
    ];
    for (const [name, fn] of tries) {
      let ox = null;
      try { ox = await fn(); } catch (e) { note(name, e); continue; }
      diag.last.push(`${name}: ${ox ? ox.length + ' bayt' : 'boş'}${ox && /Equation\.DSMT/.test(ox) ? ', MathType bulundu' : ''}${ox && /binaryData/.test(ox) ? ', ikili veri var' : ''}`);
      if (ox && /Equation\.DSMT|Equation\.3/.test(ox)) {
        const mt = mathTypeLatexFromOoxml(ox);
        if (mt != null) {
          const { latex, heightPt } = mt;
          // Formülün yerini hatırla: seçim sonradan değişse de Güncelle aynı formülü değiştirir
          ctx.trackedObjects.add(sel);
          await ctx.sync();
          return { kind: 'mathtype', latex, heightPt, range: sel };
        }
      }
    }
    return null;
  });
}
