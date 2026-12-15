import fs from 'node:fs';
import { readOleStream, parseMtef, mtefToLatex } from '../site/js/mtef.js';
for (const f of process.argv.slice(2)) {
  const b = new Uint8Array(fs.readFileSync(f));
  const n = readOleStream(b); const hdr = n[0] | (n[1] << 8);
  const t = parseMtef(n.subarray(hdr));
  if (process.env.TREE) console.log(JSON.stringify(t.body, (k, v) => v, 0).slice(0, 3000));
  console.log(f.split('/').pop(), '=>', mtefToLatex(t));
}
