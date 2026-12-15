# Formül Editörü (Word eklentisi)

Word için görsel formül editörü. Formül MathLive ile yazılır, KaTeX ayrıştırıcısıyla okunur ve
`site/js/omml.js` içindeki dönüştürücüyle **Word'ün yerel denklemine (OMML)** çevrilerek eklenir.
Her formül gizli bir içerik denetimi içine konur; LaTeX kaynağı belgenin içinde (Custom XML Part)
saklanır, böylece formül tıklanınca editörde yeniden açılıp güncellenebilir.

- Yayın: `site/` klasörü GitHub Pages'e otomatik yayınlanır → https://yedogan.github.io/word-formula-editor/
- Kurulum talimatları: yayınlanan sayfanın kendisinde.
- `npm run manifest [-- BASE_URL]` manifest'i yeniden üretir; `npm test` örnek formülleri dönüştürür.

Açık kaynak bileşenler: MathLive (MIT), KaTeX (MIT) — lisansları `site/vendor/` altında.
