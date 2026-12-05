'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.resolve(__dirname, '../..');

function loadRightMenuController() {
    const context = {
        console,
        define(_dependencies, factory) {
            factory();
        },
        Backbone: {
            Controller: {
                extend: spec => spec
            }
        },
        Common: {
            NotificationCenter: {
                on() {}
            },
            UI: {
                LayoutManager: {
                    isElementVisible: () => true
                }
            },
            Utils: {
                InternalSettings: {
                    set() {}
                }
            }
        },
        DE: {
            Controllers: {}
        }
    };

    vm.runInNewContext(
        fs.readFileSync(path.join(root, 'apps/documenteditor/main/app/controller/RightMenu.js'), 'utf8'),
        context,
        {filename: 'apps/documenteditor/main/app/controller/RightMenu.js'}
    );

    return context.DE.Controllers.RightMenu;
}

test('opening a right-panel plugin shows the right menu before opening the plugin', () => {
    const controller = loadRightMenuController();
    const calls = [];
    controller.rightmenu = {
        mode: {},
        openPlugin(guid) {
            calls.push(['openPlugin', guid]);
        }
    };
    controller.onRightMenuHide = (source, visible) => {
        calls.push(['onRightMenuHide', source, visible]);
    };

    controller.openPlugin('plugin-guid');

    assert.deepEqual(calls, [
        ['onRightMenuHide', null, true],
        ['openPlugin', 'plugin-guid']
    ]);
});
