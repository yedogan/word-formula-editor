/* global Office, Word */
import { MathfieldElement, convertLatexToMarkup } from '../vendor/mathlive/mathlive.min.mjs';
import katex from '../vendor/katex/katex.mjs';
import { latexToOmml, buildPackage, UnsupportedError } from './omml.js';
import { PALETTE } from './palette.js';
import { store } from './store.js';

const TAG = 'fx:';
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
let editing = null; // { tag, id, latex }
function enterEdit(tag, data) {
  editing = { tag, id: tag.slice(TAG.length), latex: data.latex };
  mf.setValue(data.latex, { silenceNotifications: true });
  latexBox.value = data.latex;
  setDisplay(data.display);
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
  setDisplay(!!prefs.display);
  if (clear || untouched) { mf.setValue(''); latexBox.value = ''; }
}

$('newBtn').addEventListener('click', () => { leaveEdit({ clear: true }); mf.focus(); });
$('clearBtn').addEventListener('click', () => { mf.setValue(''); latexBox.value = ''; status(''); mf.focus(); });

// ---------- Word'e ekleme ----------
const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);

async function commit() {
  const latex = mf.getValue('latex-unstyled').trim();
  if (!latex) { status('Önce bir formül yazın.', 'err'); return; }
  if (/\\placeholder/.test(latex)) { status('Formülde boş kutu kaldı; doldurun ya da silin.', 'err'); return; }

  let mathXml;
  try {
    mathXml = latexToOmml(katex, latex, { display });
  } catch (err) {
    const what = err instanceof UnsupportedError ? `“${err.message}” yapısı Word denklemine çevrilemiyor.` : 'Formül okunamadı.';
    status(what, 'err');
    console.error(err);
    return;
  }

  const id = newId();
  const tag = TAG + id;
  const old = editing;
  $('insertBtn').disabled = true;
  try {
    await store.set(id, { latex, display });
    await Word.run(async (ctx) => {
      let target;
      if (old) {
        const cc = ctx.document.contentControls.getByTag(old.tag).getFirstOrNullObject();
        await ctx.sync();
        // Yenisini eskisinin hemen arkasına koy, sonra eskisini sil (iç içe geçmesin)
        target = cc.isNullObject ? ctx.document.getSelection() : cc.getRange('After');
      } else {
        target = ctx.document.getSelection();
        if (display) {
          const p = target.paragraphs.getFirst();
          p.load('text');
          await ctx.sync();
          if (p.text.trim()) target = p.insertParagraph('', 'After').getRange('Start');
        }
      }
      target.insertOoxml(buildPackage(mathXml, { tag }), 'Replace');
      await ctx.sync();

      if (old) {
        const stale = ctx.document.contentControls.getByTag(old.tag);
        stale.load('items');
        await ctx.sync();
        stale.items.forEach((c) => c.delete(false));
      }
      const cc = ctx.document.contentControls.getByTag(tag).getFirstOrNullObject();
      await ctx.sync();
      if (!cc.isNullObject) {
        cc.appearance = 'Hidden';
        cc.title = 'Formül';
        cc.getRange('After').select('End');
      }
      await ctx.sync();
    });
    if (old) await store.remove(old.id).catch(() => {});
    leaveEdit({ clear: true });
    mf.setValue('');
    latexBox.value = '';
    status(old ? 'Formül güncellendi.' : 'Formül eklendi.', 'ok');
  } catch (err) {
    console.error(err);
    await store.remove(id).catch(() => {});
    status('Word formülü ekleyemedi: ' + (err.message || err), 'err');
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
async function onSelectionChanged() {
  clearTimeout(selTimer);
  selTimer = setTimeout(async () => {
    try {
      let tag = null;
      await Word.run(async (ctx) => {
        const cc = ctx.document.getSelection().parentContentControlOrNullObject;
        cc.load('tag');
        await ctx.sync();
        if (!cc.isNullObject && cc.tag && cc.tag.startsWith(TAG)) tag = cc.tag;
      });
      if (tag) {
        if (editing && editing.tag === tag) return;
        const data = await store.get(tag.slice(TAG.length));
        if (data) enterEdit(tag, data);
        else status('Bu formülün kaynağı belgede bulunamadı (başka belgeden kopyalanmış olabilir). Word’ün kendi denklem araçlarıyla düzenleyebilirsiniz.', 'err');
      } else if (editing) {
        leaveEdit();
      }
    } catch (err) {
      console.error(err);
    }
  }, 150);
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
