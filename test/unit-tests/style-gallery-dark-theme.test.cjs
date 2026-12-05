'use strict';

const assert = require('node:assert');
const test = require('node:test');
const fs = require('node:fs');
const path = require('node:path');

const root = path.resolve(__dirname, '../..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8');

// #145: in dark themes the Styles gallery name labels must use the theme's
// normal text colour (light on dark), and the white-background preview
// images must be inverted without touching the label.
const less = read('apps/documenteditor/main/resources/less/word-formatting.less');

test('style label colour comes from @text-normal (theme variable)', () => {
    const block = less.slice(less.indexOf('#slot-field-styles .combo-styles'));
    const label = block.slice(0, block.indexOf('.dropdown-menu'));
    assert.match(label, /color:\s*@text-normal-ie;\s*\n\s*color:\s*@text-normal;/);
});

test('dark theme inverts only the preview div, not the label', () => {
    assert.match(less, /\.theme-type-dark #slot-field-styles \.combo-styles \.style > div:first-child/);
    assert.match(less, /\.theme-type-dark \.menu-picker \.style > div:first-child/);
    assert.doesNotMatch(less, /\.theme-type-dark[^\n]*\.style > div\s*,/);
});

test('@text-normal is light in dark themes and dark in the classic light theme', () => {
    const dark = read('apps/common/main/resources/less/colors-table-dark.less');
    const night = read('apps/common/main/resources/less/colors-table-night.less');
    const classic = read('apps/common/main/resources/less/colors-table-classic.less');
    assert.match(dark, /--text-normal:\s*fade\(#fff,\s*80%\)/);
    assert.match(night, /--text-normal:\s*#f3f3f3/);
    assert.match(classic, /--text-normal:\s*#444/);
});
