import katex from '../node_modules/katex/dist/katex.mjs';
import { latexToOmml, W_NS, M_NS } from '../site/js/omml.js';
import fs from 'node:fs';
const T = String.raw;
const cases = [
 [T`\frac{x^2-1}{\sqrt{x+3}}`,0],[T`\int_{0}^{\pi}\sin^2x\,\mathrm{d}x=\frac{\pi}{2}`,1],[T`\lim_{x\to0}\frac{\sin x}{x}=1`,1],
 [T`f(g(x))=\left|2x-3\right|`,0],[T`\sum_{n=1}^{\infty}\frac{(-1)^n}{n}`,1],[T`A=\begin{pmatrix}1&2\\3&4\end{pmatrix}`,1],
 [T`\sqrt[3]{x}+3{,}5-0{,}25`,0],[T`\overrightarrow{AB}+\vec{v}=\overline{CD}`,0],[T`f(x)=\begin{cases}x^2, & x\ge0\\-x, & x<0\end{cases}`,1],
 [T`\text{Alan}=\pi r^2`,0],[T`\log_2 8=3,\ \ln e=1`,0],[T`f'(x)=\dfrac{\mathrm{d}y}{\mathrm{d}x}`,0],[T`m(\widehat{ABC})=60^{\circ}`,0],
 [T`\left(\frac{1}{2}\right)^{-2}`,0],[T`x_{1,2}=\frac{-b\pm\sqrt{b^2-4ac}}{2a}`,1],[T`\int x e^{x}\,dx`,0],[T`\mathbb{R}\setminus\{0\}`,0],
 [T`\binom{5}{2}=10`,0],[T`\lim_{n\to\infty}\left(1+\frac{1}{n}\right)^n=e`,1],[T`\vec{r}(t)=\langle\cos t,\sin t\rangle`,0],
 [T`\begin{aligned}2x+3&=7\\x&=2\end{aligned}`,1],[T`\tan^{-1}x+\arcsin x`,0],[T`\triangle ABC\sim\triangle DEF,\ AB\parallel CD,\ AB\perp BC`,0],[T`\boxed{x=5}`,0],
];
let body='';
for (const [t,d] of cases){
  const xml = latexToOmml(katex,t,{display:!!d});
  body += `<w:p><w:r><w:t xml:space="preserve">${t.replace(/&/g,'&amp;').replace(/</g,'&lt;')} → </w:t></w:r>${d?'</w:p><w:p>':''}${xml}</w:p>`;
}
const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}"><w:body>${body}</w:body></w:document>`;
fs.mkdirSync('test/out/docx/word/_rels',{recursive:true}); fs.mkdirSync('test/out/docx/_rels',{recursive:true});
fs.writeFileSync('test/out/docx/word/document.xml',doc);
fs.writeFileSync('test/out/docx/[Content_Types].xml',`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
fs.writeFileSync('test/out/docx/_rels/.rels',`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
console.log('ok', cases.length);
