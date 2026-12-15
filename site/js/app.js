/* global Office, Word */
import { MathfieldElement, convertLatexToMarkup } from '../vendor/mathlive/mathlive.min.mjs';
import { PALETTE } from './palette.js';
import { renderLatex, normalizeLatex } from './render.js';
import { buildPicturePackage, detectSelection, diag } from './wordio.js';

const $ = (id) => document.getElementById(id);
const mf = $('mf');

// ---------- Ayarlar ----------
const prefs = (() => {
  try { return JSON.parse(localStorage.getItem('wfe-prefs') || '{}'); } catch { return {}; }
})();
const savePrefs = () => { try { localStorage.setItem('wfe-prefs', JSON.stringify(prefs)); } catch { /* yok */ } };

MathfieldElement.fontsDirectory = new URL('../vendor/mathlive/fonts/', import.meta.url).href;
MathfieldElement.soundsDirectory = null;
MathfieldElement.decimalSeparator = prefs.decimal || ',';
mf.mathVirtualKeyboardPolicy = 'manual';
mf.smartFence = true;
mf.smartSuperscript = true;

$('decimalSel').value = MathfieldElement.decimalSeparator;
$('decimalSel').addEventListener('change', (e) => {
  MathfieldElement.decimalSeparator = e.target.value;
  prefs.decimal = e.target.value;
  savePrefs();
});
$('settingsBtn').addEventListener('click', () => { $('settings').hidden = !$('settings').hidden; });

// ---------- Satır içi / ayrı satır ----------
let display = !!prefs.display;
function setDisplay(v) {
  display = v;
  document.querySelectorAll('.seg').forEach((b) => {
    const on = (b.dataset.display === '1') === v;
    b.classList.toggle('is-on', on);
    b.setAttribute('aria-checked', String(on));
  });
}
document.querySelectorAll('.seg').forEach((b) => b.addEventListener('click', () => {
  setDisplay(b.dataset.display === '1');
  if (!editing) { prefs.display = display; savePrefs(); }
}));
setDisplay(display);

// ---------- Palet ----------
let activeTab = 0;
function renderTabs() {
  $('tabs').innerHTML = '';
  PALETTE.forEach((g, i) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'tab' + (i === activeTab ? ' is-on' : '');
    b.textContent = g.name;
    b.setAttribute('role', 'tab');
    b.addEventListener('click', () => { activeTab = i; renderTabs(); renderPalette(); });
    $('tabs').appendChild(b);
  });
}
function renderPalette() {
  const box = $('palette');
  box.innerHTML = '';
  for (const [label, insert, tip] of PALETTE[activeTab].items) {
    const b = document.createElement('button');
    b.type = 'button';
    b.title = tip;
    b.setAttribute('aria-label', tip);
    if (label.length > 26 || /matrix|cases/.test(label)) b.classList.add('wide');
    try { b.innerHTML = convertLatexToMarkup(label); } catch { b.textContent = tip; }
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => {
      mf.focus();
      mf.executeCommand(['insert', insert, { selectionMode: 'placeholder', format: 'latex' }]);
    });
    box.appendChild(b);
  }
}
renderTabs();
renderPalette();

// ---------- LaTeX kutusu ----------
const latexBox = $('latexBox');
mf.addEventListener('input', () => { latexBox.value = mf.value; });
latexBox.addEventListener('input', () => { mf.setValue(latexBox.value, { silenceNotifications: true }); });

// ---------- Durum ----------
function status(msg, kind = '') {
  const s = $('status');
  s.textContent = msg;
  s.className = 'status ' + kind;
}

// ---------- Düzenleme durumu ----------
let editing = null; // { kind: 'ours'|'mathtype', latex }
function enterEdit(found) {
  editing = found;
  mf.setValue(found.latex, { silenceNotifications: true });
  latexBox.value = found.latex;
  $('editBadge').textContent = found.kind === 'mathtype' ? 'MathType formülü düzenleniyor' : 'Seçili formül düzenleniyor';
  $('editBadge').hidden = false;
  $('newBtn').hidden = false;
  $('insertBtn').textContent = 'Güncelle';
  status('');
}
function leaveEdit({ clear = false } = {}) {
  if (!editing) return;
  const untouched = mf.value === editing.latex;
  editing = null;
  $('editBadge').hidden = true;
  $('newBtn').hidden = true;
  $('insertBtn').textContent = 'Ekle';
  if (clear || untouched) { mf.setValue(''); latexBox.value = ''; }
}

$('newBtn').addEventListener('click', () => { leaveEdit({ clear: true }); mf.focus(); });
$('clearBtn').addEventListener('click', () => { mf.setValue(''); latexBox.value = ''; status(''); mf.focus(); });

// ---------- Word'e ekleme ----------
async function commit() {
  let latex = mf.getValue('latex-unstyled').trim();
  if (!latex) { status('Önce bir formül yazın.', 'err'); return; }
  if (/\\placeholder/.test(latex)) { status('Formülde boş kutu kaldı; doldurun ya da silin.', 'err'); return; }
  latex = normalizeLatex(latex);

  $('insertBtn').disabled = true;
  const wasEditing = !!editing;
  try {
    await Word.run(async (ctx) => {
      const sel = ctx.document.getSelection();
      sel.font.load('size');
      await ctx.sync();
      const fontPt = sel.font.size || 12;
      let img;
      try {
        img = await renderLatex(latex, { fontPt });
      } catch (e) {
        throw new Error('Formül çizilemedi: ' + e.message);
      }

      let target = sel;
      if (wasEditing) {
        // Düzenlenen formül hâlâ seçili mi?
        const again = await detectSelection();
        if (!again) throw new Error('Güncellenecek formül artık seçili değil. Formülü bir kez tıklayıp tekrar deneyin.');
      } else if (display) {
        const p = sel.paragraphs.getFirst();
        p.load('text');
        await ctx.sync();
        target = p.text.trim() ? p.insertParagraph('', 'After').getRange('Start') : sel;
      }
      const range = target.insertOoxml(buildPicturePackage(img, latex, { display: display && !wasEditing }), 'Replace');
      range.getRange('End').select();
      await ctx.sync();
    });
    leaveEdit({ clear: true });
    mf.setValue('');
    latexBox.value = '';
    status(wasEditing ? 'Formül güncellendi.' : 'Formül eklendi.', 'ok');
  } catch (err) {
    console.error(err);
    status(err.message || String(err), 'err');
  } finally {
    $('insertBtn').disabled = false;
  }
}

$('insertBtn').addEventListener('click', commit);
mf.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) { e.preventDefault(); commit(); }
}, { capture: true });

// ---------- Belgede formül seçilince düzenlemeye aç ----------
let selTimer = null;
let busy = false;
async function onSelectionChanged() {
  clearTimeout(selTimer);
  selTimer = setTimeout(async () => {
    if (busy) return;
    busy = true;
    try {
      const found = await detectSelection();
      if (found) {
        if (!editing || editing.latex !== found.latex) enterEdit(found);
      } else if (editing) {
        leaveEdit();
      }
      $('diag').textContent = diag.last.join('\n');
    } catch (err) {
      console.error(err);
      status('Bu formül okunamadı: ' + (err.message || err), 'err');
      $('diag').textContent = [...diag.last, 'genel: ' + (err.code || '') + ' ' + (err.message || err)].join('\n');
    } finally {
      busy = false;
    }
  }, 200);
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) {
    status('Bu eklenti Word içinde çalışır.', 'err');
    return;
  }
  if (!Office.context.requirements.isSetSupported('WordApi', '1.3')) {
    status('Word sürümünüz bu eklenti için eski görünüyor (WordApi 1.3 gerekli).', 'err');
  }
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onSelectionChanged);
  onSelectionChanged();
  mf.focus();
});
