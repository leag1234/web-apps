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

test("spreadsheet Margins dialog: Center on page reads ページ中央 / 水平 / 垂直 as in Excel (#149, #202)", () => {
  const data = JSON.parse(readFileSync("apps/spreadsheeteditor/main/locale/ja.json", "utf8"));
  assert.equal(data["SSE.Views.PageMarginsDialog.textCenter"], "ページ中央");
  assert.equal(data["SSE.Views.PageMarginsDialog.textHor"], "水平");
  assert.equal(data["SSE.Views.PageMarginsDialog.textVert"], "垂直");
});

test("print panel: the Pages and Copies labels never wrap (CJK labels wrapped one character per line, #135, #202)", () => {
  for (const app of ["documenteditor", "pdfeditor", "presentationeditor", "visioeditor"]) {
    const src = readFileSync(`apps/${app}/main/app/view/FileMenuPanels.js`, "utf8");
    for (const key of ["txtPages", "txtCopies"]) {
      const cell = src.match(new RegExp(`<td[^>]*><%= scope\\.${key} %>:</td>`));
      assert.ok(cell, `${app}: ${key} label cell found`);
      assert.match(cell[0], /white-space: nowrap/, `${app}: ${key} label cell must not wrap`);
    }
  }
});
