import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const expected = {
  en: ["Single", "1.5 lines", "Double"],
  ja: ["1 行", "1.5 行", "2 行"],
  fr: ["Simple", "1,5 ligne", "Double"],
  de: ["Einfach", "1,5 Zeilen", "Doppelt"],
  es: ["Sencillo", "1,5 líneas", "Doble"],
  it: ["Singola", "1,5 righe", "Doppia"],
  "pt-pt": ["Simples", "1,5 linhas", "Duplo"],
  pt: ["Simples", "1,5 linhas", "Duplo"],
  nl: ["Enkel", "1,5 regel", "Dubbel"],
  pl: ["Pojedyncze", "1,5 wiersza", "Podwójne"],
  ru: ["Одинарный", "1,5 строки", "Двойной"],
  zh: ["单倍行距", "1.5 倍行距", "2 倍行距"],
};

for (const [locale, values] of Object.entries(expected)) {
  test(`${locale}: Word line spacing labels`, () => {
    const data = JSON.parse(readFileSync(`apps/documenteditor/main/locale/${locale}.json`, "utf8"));
    for (const view of ["ParagraphSettings", "ParagraphSettingsAdvanced"]) {
      assert.deepEqual(
        ["textSingle", "textOneHalf", "textDouble"].map((key) => data[`DE.Views.${view}.${key}`]),
        values
      );
    }
  });
}
