# Bibliotecas de terceiros

- `xlsx.bundle.js` e `cpexcel.js`: [xlsx-js-style](https://github.com/gitbrent/xlsx-js-style), licença Apache 2.0 (`LICENSE-xlsx-js-style`).

**Ajuste local em `xlsx.bundle.js`:** quando a aba tem `ws["!freeze"] = N`, o arquivo gerado congela as N primeiras linhas, o que no Excel corresponde a "Congelar painéis". Na biblioteca original, o trecho era `Yt("sheetViews",Yt("sheetView",null,o),{})`. Se a biblioteca for atualizada, reaplique esse ajuste.

Ajuste complementar (Auditoria XML): `ws["!freeze"]` também aceita `{ xSplit: C, ySplit: L }` para congelar as C primeiras colunas e as L primeiras linhas.

- `jszip.min.js`: [JSZip](https://stuk.github.io/jszip/) 3.10.2, licença MIT (`LICENSE-jszip.md`). Usada na aba Auditoria XML para ler o zip do Relatório GD.
