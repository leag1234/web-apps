'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.resolve(__dirname, '../..');

function loadSideMenu() {
    const context = {
        console,
        define(_dependencies, factory) {
            factory(
                {bind: (fn, ctx) => fn.bind(ctx)},
                {View: {extend: spec => spec}}
            );
        },
        Common: {UI: {}}
    };

    vm.runInNewContext(
        fs.readFileSync(path.join(root, 'apps/common/main/lib/component/SideMenu.js'), 'utf8'),
        context,
        {filename: 'apps/common/main/lib/component/SideMenu.js'}
    );

    return context.Common.UI.SideMenu;
}

function fakeButton(type) {
    return {
        options: {type},
        cmpEl: {is: () => true}
    };
}

test('setButtons keeps plugin buttons from the previous list', () => {
    const SideMenu = loadSideMenu();
    const menu = Object.create(SideMenu);

    const pluginButton = fakeButton('plugin');
    const firstEditor = fakeButton('editor');
    menu.setButtons([firstEditor, pluginButton]);
    assert.equal(menu.buttons.length, 2);
    assert.equal(menu.buttons[0], firstEditor);
    assert.equal(menu.buttons[1], pluginButton);

    const editorButton = fakeButton('editor');
    menu.setButtons([editorButton]);

    assert.equal(menu.buttons.length, 2);
    assert.equal(menu.buttons[0], editorButton);
    assert.equal(menu.buttons[1], pluginButton);
});

test('setButtons drops hidden editor buttons but keeps plugin buttons', () => {
    const SideMenu = loadSideMenu();
    const menu = Object.create(SideMenu);

    const pluginButton = fakeButton('plugin');
    menu.setButtons([pluginButton]);

    const hiddenButton = {options: {type: 'editor'}, cmpEl: {is: () => false}};
    menu.setButtons([hiddenButton]);

    assert.equal(menu.buttons.length, 1);
    assert.equal(menu.buttons[0], pluginButton);
});
