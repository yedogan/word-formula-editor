# Formül Editörü (Word eklentisi)

Word için MathType tarzı formül editörü.

- Formül MathLive ile yazılır, MathJax (STIX Two — Times uyumlu yazı tipi) ile MathType görünümünde çizilir
  ve Word'e satır içi resim (SVG + PNG yedek) olarak girer; LaTeX kaynağı resmin alt metninde saklanır.
- Belgedeki bir formül tıklanınca panelde açılır: hem bu editörün formülleri hem de **eski masaüstü
  MathType (Equation.DSMT4) nesneleri**. MathType nesnesinin içindeki MTEF verisi `site/js/mtef.js`
  ile LaTeX'e çevrilir; güncellenen formül yeni biçimde (resim + LaTeX) yazılır.

- Yayın: `site/` klasörü GitHub Pages'e otomatik yayınlanır → https://yedogan.github.io/word-formula-editor/
- Kurulum talimatları: yayınlanan sayfanın kendisinde.
- `npm run manifest [-- BASE_URL]` manifest'i yeniden üretir; `npm run vendor` kütüphaneleri `site/vendor`'a kopyalar; `npm test` MathType örneklerini (test/samples, depoda yok) çevirir.

Açık kaynak bileşenler: MathLive (MIT), MathJax ve STIX Two yazı tipi (Apache 2.0 / OFL), KaTeX sembol tablosu (MIT) — lisansları `site/vendor/` altında.
