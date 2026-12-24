import { test } from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const utils = require("../apps/documenteditor/main/app/utils/LineSpacing.js");
const LEAST = 0, AUTO = 1, EXACT = 2;
const rules = {LINERULE_AUTO: AUTO, LINERULE_LEAST: LEAST, LINERULE_EXACT: EXACT};

test("line spacing maps loaded paragraph values to Word options", () => {
  assert.equal(utils.getId(AUTO, 1, rules), utils.SINGLE);
  assert.equal(utils.getId(AUTO, 1.5, rules), utils.ONE_HALF);
  assert.equal(utils.getId(AUTO, 2, rules), utils.DOUBLE);
  assert.equal(utils.getId(AUTO, 1.08, rules), utils.MULTIPLE);
  assert.equal(utils.getId(LEAST, 5, rules), utils.LEAST);
  assert.equal(utils.getId(EXACT, 5, rules), utils.EXACT);
  assert.equal(utils.getId(null, null, rules), null);
});

test("line spacing options preserve the sdkjs API values", () => {
  const items = utils.createItems({}, rules);
  assert.deepEqual(items.map((item) => item.lineRule), [AUTO, AUTO, AUTO, LEAST, EXACT, AUTO]);
  assert.deepEqual(items.map((item) => item.line), [1, 1.5, 2, 5, 5, 3]);
});

test("metric updates target only At least and Exactly", () => {
  const items = utils.createItems({}, rules);
  utils.applyMetric(items, "cm", 0.03, 0.01);
  assert.deepEqual(items.map((item) => item.minValue), [0.5, 0.5, 0.5, 0.03, 0.03, 0.5]);
  assert.deepEqual(items.map((item) => item.step), [0.01, 0.01, 0.01, 0.01, 0.01, 0.01]);
  assert.deepEqual(items.map((item) => item.defaultUnit), ["", "", "", "cm", "cm", ""]);
});

test("line rule changes use Word's field value transitions", () => {
  const items = utils.createItems({}, rules);
  const byId = (id) => utils.getItem(items, id);
  assert.equal(utils.fieldValueOnRuleChange(byId(utils.SINGLE), byId(utils.ONE_HALF), 1, (v) => v / 10, rules), 1.5);
  assert.equal(utils.fieldValueOnRuleChange(byId(utils.SINGLE), byId(utils.MULTIPLE), 1, (v) => v / 10, rules), 3);
  assert.equal(utils.fieldValueOnRuleChange(byId(utils.SINGLE), byId(utils.LEAST), 1, (v) => v / 10, rules), 0.5);
  assert.equal(utils.fieldValueOnRuleChange(byId(utils.SINGLE), byId(utils.EXACT), 1, (v) => v / 10, rules), 0.5);
  assert.equal(utils.fieldValueOnRuleChange(byId(utils.LEAST), byId(utils.EXACT), 0.7, (v) => v / 10, rules), 0.7);
  assert.equal(utils.fieldValueOnRuleChange(byId(utils.LEAST), byId(utils.MULTIPLE), 0.7, (v) => v / 10, rules), 3);
});

test("line spacing items carry no id: ComboBox gives each option its own DOM id", () => {
  // ComboBox finds the clicked option by its (string) DOM id; numeric ids 0..5 never matched,
  // so choosing a line spacing did nothing.
  const items = utils.createItems({}, rules);
  assert.ok(items.every((item) => !("id" in item)));
  assert.equal(utils.getItem(items, utils.EXACT).lineRule, EXACT);
});
