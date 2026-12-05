// SPDX-License-Identifier: AGPL-3.0-only
'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.resolve(__dirname, '../..');

function load(lang) {
    const context = {
        console,
        window: {},
        Common: {Locale: {getCurrentLanguage: () => lang}},
        define(_dependencies, factory) { context.WordShortcutMap = factory(); }
    };
    vm.runInNewContext(fs.readFileSync(path.join(root,
        'apps/documenteditor/main/app/util/WordShortcutMap.js'), 'utf8'), context);
    return context.WordShortcutMap;
}

test('English keeps the English Word shortcuts', () => {
    const map = load('en');
    assert.equal(map.isSpanish(), false);
    assert.equal(map.keys('open'), 'ctrl+o,ctrl+f12,ctrl+alt+f2');
    assert.equal(map.keys('new'), 'ctrl+n');
    assert.equal(map.keys('find'), 'ctrl+f');
    assert.equal(map.keys('replace'), 'ctrl+h');
    assert.equal(map.keys('goTo'), 'ctrl+g,f5');
    assert.equal(map.keys('fontDialog'), 'ctrl+d,ctrl+shift+f');
    assert.equal(map.keys('closeDoc'), 'ctrl+w,ctrl+f4');
    assert.deepEqual([...map.hint('hintFont')], ['Ctrl+D', '⌘D']);
    assert.deepEqual([...map.hint('hintHyperlink')], ['Ctrl+K', '⌘K']);
    assert.deepEqual([...map.hint('hintPrint')], ['Ctrl+P', '⌘P']);
});

test('other languages keep the English Word shortcuts', () => {
    for (const lang of ['fr', 'de', 'pt-br']) {
        const map = load(lang);
        assert.equal(map.isSpanish(), false);
        assert.equal(map.keys('find'), 'ctrl+f');
        assert.equal(map.keys('new'), 'ctrl+n');
    }
});

test('Spanish uses the Spanish Word shortcuts', () => {
    const map = load('es');
    assert.equal(map.isSpanish(), true);
    assert.equal(map.keys('open'), 'ctrl+a,ctrl+f12,ctrl+alt+f2');
    assert.equal(map.keys('new'), 'ctrl+u');
    assert.equal(map.keys('find'), 'ctrl+b');
    assert.equal(map.keys('replace'), 'ctrl+l');
    assert.equal(map.keys('goTo'), 'ctrl+i,f5');
    assert.equal(map.keys('closeDoc'), 'ctrl+r,ctrl+w,ctrl+f4');
    assert.equal(map.keys('print'), 'ctrl+p,ctrl+f2,ctrl+shift+f12');
    // font dialog has no shortcut in Spanish
    assert.equal(map.keys('fontDialog'), '');
    assert.deepEqual([...map.hint('hintFont')], ['', '⌘D']);
    assert.deepEqual([...map.hint('hintHyperlink')], ['Ctrl+Alt+K', '⌘K']);
    assert.deepEqual([...map.hint('hintPrint')], ['Ctrl+P', '⌘P']);
});

test('Spanish bindings never contain the old English letters', () => {
    const map = load('es');
    const all = ['open', 'new', 'print', 'fontDialog', 'goTo', 'find', 'replace', 'closeDoc']
        .map(name => map.keys(name)).join(',');
    for (const old of ['ctrl+f', 'ctrl+h', 'ctrl+g', 'ctrl+o', 'ctrl+n', 'ctrl+d']) {
        assert.ok(!all.split(',').includes(old), old + ' must not fire in Spanish');
    }
});

test('macOS keeps the English Cmd shortcuts in Spanish, like the desktop app', () => {
    const es = load('es'), en = load('en');
    for (const name of ['open', 'new', 'print', 'fontDialog', 'goTo', 'find', 'replace', 'closeDoc'])
        assert.equal(es.keys(name, true), en.keys(name, true), name);
});

test('regional Spanish variants use the Spanish table', () => {
    for (const lang of ['es-ES', 'es_MX', 'ES']) assert.equal(load(lang).isSpanish(), true, lang);
    for (const lang of ['est', 'en', 'fr']) assert.equal(load(lang).isSpanish(), false, lang);
});

test('every module that reads WordShortcutMap gets the map, not another dependency', () => {
    // AMD passes dependencies to the factory by position: a parameter named
    // WordShortcutMap must sit at the map's index, otherwise it receives
    // another module (0.9.7 RC: it received 'core' and the editor never loaded).
    const dir = path.join(root, 'apps/documenteditor/main/app');
    const files = [];
    (function walk(d) {
        for (const e of fs.readdirSync(d, {withFileTypes: true})) {
            const f = path.join(d, e.name);
            if (e.isDirectory()) walk(f); else if (f.endsWith('.js')) files.push(f);
        }
    })(dir);
    let users = 0;
    for (const file of files) {
        const src = fs.readFileSync(file, 'utf8');
        if (!/WordShortcutMap\./.test(src) || file.endsWith('WordShortcutMap.js')) continue;
        users++;
        const m = /define\(\s*\[([\s\S]*?)\]\s*,\s*function\s*\(([^)]*)\)/.exec(src);
        assert.ok(m, path.relative(root, file) + ': no AMD define');
        const deps = m[1].split(',').map(x => x.trim().replace(/^['"]|['"]$/g, '')).filter(Boolean);
        const params = m[2].split(',').map(x => x.trim()).filter(Boolean);
        assert.ok(deps.includes('documenteditor/main/app/util/WordShortcutMap'),
            path.relative(root, file) + ': WordShortcutMap is not a dependency');
        const i = params.indexOf('WordShortcutMap');
        if (i >= 0) assert.equal(deps[i], 'documenteditor/main/app/util/WordShortcutMap',
            path.relative(root, file) + ': parameter WordShortcutMap receives ' + deps[i]);
    }
    assert.ok(users >= 5);
    const map = fs.readFileSync(path.join(dir, 'util/WordShortcutMap.js'), 'utf8');
    assert.match(map, /window\.WordShortcutMap = api;/);
});
