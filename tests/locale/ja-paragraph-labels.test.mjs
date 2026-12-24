import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

// Word (ja-JP) Paragraph dialog: the first-line indent option is 字下げ,
// and the "At least" line spacing rule is 最小値 (issue #203).
const expected = {
  "apps/documenteditor/main/locale/ja.json": {
    "DE.Views.ParagraphSettings.textFirstLine": "字下げ",
    "DE.Views.ParagraphSettingsAdvanced.textFirstLine": "字下げ",
    "DE.Views.ParagraphSettings.textHanging": "ぶら下げ",
    "DE.Views.ParagraphSettingsAdvanced.textHanging": "ぶら下げ",
    "DE.Views.ParagraphSettings.textAtLeast": "最小値",
    "DE.Views.ParagraphSettingsAdvanced.textAtLeast": "最小値",
    "DE.Views.WordParagraphDialog.txtSpecial": "最初の行:",
    // Tabs dialog like Word (#204)
    "DE.Views.ParagraphSettingsAdvanced.textDefault": "既定値",
    "DE.Views.ParagraphSettingsAdvanced.textTabPosition": "タブ位置",
    "DE.Views.ParagraphSettingsAdvanced.textTabLeft": "左揃え",
    "DE.Views.ParagraphSettingsAdvanced.textTabRight": "右揃え",
    "DE.Views.ParagraphSettingsAdvanced.textLeader": "リーダー",
    "DE.Views.ParagraphSettingsAdvanced.textSet": "設定",
    "DE.Views.ParagraphSettingsAdvanced.textRemove": "クリア",
    "DE.Views.ParagraphSettingsAdvanced.textRemoveAll": "すべてクリア",
  },
  "apps/presentationeditor/main/locale/ja.json": {
    "PE.Views.ParagraphSettingsAdvanced.textFirstLine": "字下げ",
  },
  "apps/spreadsheeteditor/main/locale/ja.json": {
    "SSE.Views.ParagraphSettingsAdvanced.textFirstLine": "字下げ",
  },
  "apps/pdfeditor/main/locale/ja.json": {
    "PDFE.Views.ParagraphSettingsAdvanced.textFirstLine": "字下げ",
  },
};

for (const [file, keys] of Object.entries(expected)) {
  test(`${file}: Word paragraph dialog labels`, () => {
    const data = JSON.parse(readFileSync(file, "utf8"));
    for (const [key, value] of Object.entries(keys)) {
      assert.equal(data[key], value, `${key} should be ${value}`);
    }
  });
}
