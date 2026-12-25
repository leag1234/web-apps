// SPDX-License-Identifier: AGPL-3.0-only
'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = fs.readFileSync(path.resolve(__dirname,
	'../../apps/documenteditor/main/app/utils/ParagraphCharacterUnits.js'), 'utf8');

function loadHelper() {
	const ctx = vm.createContext({define: (deps, factory) => {
		ctx.exports = factory();
	}});
	vm.runInContext(source, ctx);
	return ctx.exports;
}

test('East Asian locales are identified without changing other locales', () => {
	const units = loadHelper();
	assert.equal(units.isEastAsianLocale('ja'), true);
	assert.equal(units.isEastAsianLocale('ja-JP'), true);
	assert.equal(units.isEastAsianLocale('zh-CN'), true);
	assert.equal(units.isEastAsianLocale('fr'), false);
	assert.equal(units.isEastAsianLocale('de'), false);
});

test('character and line values format with at most one decimal', () => {
	const units = loadHelper();
	assert.equal(units.format(1, '字'), '1 字');
	assert.equal(units.format(2.5, '字'), '2.5 字');
	assert.equal(units.format(0.5, '行'), '0.5 行');
	assert.equal(units.format(1.25, '字'), '1.3 字');
});

test('typed character and line units are parsed separately from metric values', () => {
	const units = loadHelper();
	assert.equal(units.parse('2 字', 'cm').value, 2);
	assert.equal(units.parse('2 字', 'cm').unit, '字');
	assert.equal(units.parse('1 行', 'cm').value, 1);
	assert.equal(units.parse('1 行', 'cm').unit, '行');
	assert.equal(units.parse('10 mm', 'cm').value, 10);
	assert.equal(units.parse('10 mm', 'cm').unit, 'cm');
	assert.equal(units.parse('2,5 字', 'cm').value, 2.5);
	assert.equal(units.parse('2,5 字', 'cm').unit, '字');
});

test('unit sizes convert to and from millimetres', () => {
	const units = loadHelper();
	assert.equal(units.fromMM(7, 3.5), 2);
	assert.equal(units.toMM(2, 3.5), 7);
});

test('tab stops use the paragraph character width without rounding drift', () => {
	const units = loadHelper();
	const charUnitSize = 10.5 * 25.4 / 72;
	const defaultTabMM = 840 * 25.4 / 1440;
	const chars = units.fromMM(defaultTabMM, charUnitSize);

	assert.equal(units.format(chars, '字'), '4 字');
	assert.ok(Math.abs(units.toMM(chars, charUnitSize) - defaultTabMM) < 1e-12);
});
