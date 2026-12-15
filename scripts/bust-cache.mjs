// Word'ün eklenti panelini önbellekten açmaması için tüm yerel JS/CSS adreslerine ?v=SÜRÜM ekler.
import fs from 'node:fs';
const V = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url))).version;
const tag = (s) => s.replace(/((?:\.\.?\/|js\/|css\/)[\w./-]+?\.(?:js|css))(\?v=[\w.]+)?(['"])/g, `$1?v=${V}$3`);
const files = ['site/taskpane.html', ...fs.readdirSync('site/js').map((f) => 'site/js/' + f)];
for (const f of files) {
  const s = fs.readFileSync(f, 'utf8');
  const out = tag(s).replace(/Sürüm [\w.]+</, `Sürüm ${V}<`);
  if (out !== s) fs.writeFileSync(f, out);
}
console.log('önbellek etiketi', V);
