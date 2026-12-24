import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("../apps/documenteditor/main/app/controller/DocumentHolderExt.js", import.meta.url), "utf8");

test("context menu Paragraph... opens the Word Paragraph dialog for text (issue 205)", () => {
  const start = src.indexOf("dh.advancedParagraphClick = function");
  assert.ok(start > 0);
  const body = src.slice(start, src.indexOf("new DE.Views.ParagraphSettingsAdvanced", start));
  assert.match(body, /getController\('WordFormatting'\)/);
  assert.match(body, /openParagraphDialog\(\)/);
  assert.match(body, /isChart === true \|\| item\.isSmartArtInternal === true/);
});
