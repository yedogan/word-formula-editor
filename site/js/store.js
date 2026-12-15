// Formüllerin LaTeX kaynağını belgenin içinde (Custom XML Part) saklar.
// Böylece belge kaydedilip başka bilgisayarda açılsa da formül yeniden düzenlenebilir.
/* global Office */
const NS = 'urn:word-formula-editor:v1';

const call = (fn) => new Promise((resolve, reject) => fn((r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error))));

let queue = Promise.resolve();
const serial = (job) => (queue = queue.then(job, job));

async function getPart() {
  const parts = await call((cb) => Office.context.document.customXmlParts.getByNamespaceAsync(NS, cb));
  return parts.length ? parts : [];
}

async function readMap() {
  const parts = await getPart();
  const map = {};
  for (const p of parts) {
    const xml = await call((cb) => p.getXmlAsync(cb));
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    for (const f of doc.getElementsByTagNameNS(NS, 'f')) {
      map[f.getAttribute('id')] = { latex: f.textContent, display: f.getAttribute('display') === '1' };
    }
  }
  return { map, parts };
}

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

async function writeMap(map, oldParts) {
  const body = Object.entries(map)
    .map(([id, v]) => `<f id="${esc(id)}" display="${v.display ? 1 : 0}">${esc(v.latex)}</f>`)
    .join('');
  await call((cb) => Office.context.document.customXmlParts.addAsync(`<formulas xmlns="${NS}">${body}</formulas>`, cb));
  for (const p of oldParts) await call((cb) => p.deleteAsync(cb));
}

export const store = {
  get: (id) => serial(async () => (await readMap()).map[id] || null),
  set: (id, value) => serial(async () => {
    const { map, parts } = await readMap();
    map[id] = value;
    await writeMap(map, parts);
  }),
  remove: (id) => serial(async () => {
    const { map, parts } = await readMap();
    if (!(id in map)) return;
    delete map[id];
    await writeMap(map, parts);
  }),
};
