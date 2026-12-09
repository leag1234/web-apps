import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const expected = {
  "apps/documenteditor/main/locale/ja.json": [
    "DE.Views.DropcapSettingsAdvanced.textTop",
    "DE.Views.ImageSettingsAdvanced.textTop",
    "DE.Views.PageMarginsDialog.textTop",
    "DE.Views.ParagraphSettingsAdvanced.textTop",
    "DE.Views.TableSettingsAdvanced.textTop",
  ],
  "apps/presentationeditor/main/locale/ja.json": [
    "PE.Views.ShapeSettingsAdvanced.textTop",
    "PE.Views.TableSettingsAdvanced.textTop",
  ],
  "apps/spreadsheeteditor/main/locale/ja.json": [
    "SSE.Views.ChartSettingsDlg.textLegendTop",
    "SSE.Views.MainSettingsPrint.strTop",
    "SSE.Views.PrintSettings.strTop",
    "SSE.Views.PrintWithPreview.txtTop",
    "SSE.Views.ShapeSettingsAdvanced.textTop",
  ],
};

for (const [file, keys] of Object.entries(expected)) {
  test(`${file} is valid JSON and margin "Top" keys are 上`, () => {
    const data = JSON.parse(readFileSync(file, "utf8"));
    for (const key of keys) {
      assert.equal(data[key], "上", `${key} should be 上`);
    }
  });
}

test("Top 10 AutoFilter uses the Excel labels 上位 / 下位", () => {
  const data = JSON.parse(readFileSync("apps/spreadsheeteditor/main/locale/ja.json", "utf8"));
  assert.equal(data["SSE.Views.Top10FilterDialog.txtTop"], "上位");
  assert.equal(data["SSE.Views.Top10FilterDialog.txtBottom"], "下位");
});
