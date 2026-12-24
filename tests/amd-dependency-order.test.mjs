import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { join } from "node:path";

// A define([deps], function (a, b, ...)) maps parameters to dependencies by position. A helper module
// added at the end of a long dependency list while its parameter sits earlier receives another module
// (the Word editor did not load: "LineSpacingUtils.createItems is not a function").
const root = new URL("../apps/documenteditor/main/app/", import.meta.url).pathname;
const helpers = { "documenteditor/main/app/utils/LineSpacing": "LineSpacingUtils" };

function files(dir) {
  return readdirSync(dir).flatMap((name) => {
    const path = join(dir, name);
    return statSync(path).isDirectory() ? files(path) : name.endsWith(".js") ? [path] : [];
  });
}

test("helper modules are bound to their own define() parameter", () => {
  let checked = 0;
  for (const file of files(root)) {
    const src = readFileSync(file, "utf8");
    const m = src.match(/define\(\s*\[([\s\S]*?)\]\s*,\s*function\s*\(([^)]*)\)/);
    if (!m) continue;
    const deps = [...m[1].matchAll(/['"]([^'"]+)['"]/g)].map((x) => x[1]);
    const params = m[2].split(",").map((x) => x.trim()).filter(Boolean);
    for (const [dep, name] of Object.entries(helpers)) {
      const di = deps.indexOf(dep);
      const pi = params.indexOf(name);
      if (di < 0 && pi < 0) continue;
      checked++;
      assert.equal(di, pi, `${file}: ${dep} is dependency ${di} but ${name} is parameter ${pi}`);
    }
  }
  assert.ok(checked >= 2);
});
