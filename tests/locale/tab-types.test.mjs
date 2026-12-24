import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const expected = {
  en: ["Decimal", "Bar"],
  ja: ["小数点揃え", "縦線"],
  fr: ["Décimale", "Barre"],
  de: ["Dezimal", "Vertikale Linie"],
  es: ["Decimal", "Barra"],
  it: ["Decimale", "Barra"],
  pt: ["Decimal", "Barra"],
  "pt-pt": ["Decimal", "Barra"],
  nl: ["Decimaal", "Staaf"],
  pl: ["Dziesiętny", "Kreska"],
  ru: ["По разделителю", "С чертой"],
  zh: ["小数点对齐", "竖线对齐"],
};

for (const [locale, [decimal, bar]] of Object.entries(expected)) {
  test(`${locale}: decimal and bar tab labels`, () => {
    const data = JSON.parse(readFileSync(`apps/documenteditor/main/locale/${locale}.json`, "utf8"));
    assert.equal(data["DE.Views.ParagraphSettingsAdvanced.textTabDecimal"], decimal);
    assert.equal(data["DE.Views.ParagraphSettingsAdvanced.textTabBar"], bar);
  });
}
