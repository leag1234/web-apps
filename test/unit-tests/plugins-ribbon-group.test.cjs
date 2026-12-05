'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.resolve(__dirname, '../..');

function loadMixtbar(query) {
    const context = {
        $: query,
        console,
        setTimeout(callback) {
            callback();
        },
        clearTimeout() {},
        define(_dependencies, factory) {
            factory({}, {});
        },
        Backbone: {
            View: function() {}
        },
        _: {
            extend: Object.assign
        },
        Common: {
            UI: {
                LayoutManager: {
                    isElementVisible: () => true
                },
                BaseView: {
                    extend(spec) {
                        return function MixtbarView() {
                            Object.assign(this, spec);
                        };
                    }
                },
                isRTL: () => false
            },
            Utils: {
                String: {
                    htmlEncode: value => value
                }
            },
            component: {
                isElementVisible: () => true
            }
        }
    };

    vm.runInNewContext(
        fs.readFileSync(path.join(root, 'apps/common/main/lib/component/Mixtbar.js'), 'utf8'),
        context,
        {filename: 'apps/common/main/lib/component/Mixtbar.js'}
    );

    return context.Common.UI.Mixtbar;
}

function createElement(className) {
    return {
        className,
        children: [],
        parentNode: null,
        attributes: {},
        setAttribute(name, value) {
            this.attributes[name] = String(value);
        },
        getAttribute(name) {
            return this.attributes[name] ?? null;
        },
        appendChild(child) {
            child.parentNode = this;
            this.children.push(child);
            return child;
        },
        insertBefore(child, reference) {
            child.parentNode = this;
            const index = this.children.indexOf(reference);
            if (index < 0) this.children.push(child);
            else this.children.splice(index, 0, child);
            return child;
        },
        remove() {
            if (!this.parentNode) return;
            const index = this.parentNode.children.indexOf(this);
            if (index >= 0) this.parentNode.children.splice(index, 1);
            this.parentNode = null;
        }
    };
}

function matches(node, selector) {
    if (!node) return false;
    if (selector === '*') return true;
    return selector
        .split('.')
        .filter(Boolean)
        .every(className => node.className.split(/\s+/).includes(className));
}

function wrap(nodes) {
    const selection = [...nodes];
    const wrapped = {
        length: selection.length,
        [Symbol.iterator]() {
            return selection[Symbol.iterator]();
        },
        appendTo(target) {
            const node = target[0] ?? target;
            node.appendChild(selection[0]);
            return wrapped;
        },
        before(node) {
            const incoming = Array.isArray(node) ? node : [node];
            incoming.forEach(item => selection[0].parentNode.insertBefore(item, selection[0]));
            return wrapped;
        },
        find(selector) {
            const found = [];
            const visit = node => {
                node.children.forEach(child => {
                    if (matches(child, selector)) found.push(child);
                    visit(child);
                });
            };
            selection.forEach(visit);
            return wrap(found);
        },
        children() {
            return wrap(selection.flatMap(node => node.children));
        },
        filter(selector) {
            return wrap(selection.filter(node => matches(node, selector)));
        },
        last() {
            return wrap(selection.slice(-1));
        },
        prev(selector) {
            const node = selection[0];
            if (!node?.parentNode) return wrap([]);
            const index = node.parentNode.children.indexOf(node);
            const previous = index > 0 ? [node.parentNode.children[index - 1]] : [];
            return selector ? wrap(previous.filter(node => matches(node, selector))) : wrap(previous);
        },
        next(selector) {
            const node = selection[0];
            if (!node?.parentNode) return wrap([]);
            const index = node.parentNode.children.indexOf(node);
            const next = index >= 0 && index + 1 < node.parentNode.children.length
                ? [node.parentNode.children[index + 1]]
                : [];
            return selector ? wrap(next.filter(node => matches(node, selector))) : wrap(next);
        },
        closest(selector) {
            let node = selection[0];
            while (node && !matches(node, selector)) node = node.parentNode;
            return wrap(node ? [node] : []);
        },
        attr(name, value) {
            if (value === undefined) return selection[0]?.getAttribute(name) ?? undefined;
            selection.forEach(node => node.setAttribute(name, value));
            return wrapped;
        },
        hasClass(className) {
            return selection.some(node => node.className.split(/\s+/).includes(className));
        },
        remove() {
            selection.forEach(node => node.remove());
            return wrapped;
        }
    };
    selection.forEach((node, index) => { wrapped[index] = node; });
    return wrapped;
}

function createQuery() {
    const query = value => {
        if (typeof value !== 'string') return wrap([value]);
        const className = value.startsWith('<')
            ? (value.match(/class=["']([^"']*)["']/)?.[1] ?? '')
            : (value.match(/\.[-\w]+/g) ?? []).map(item => item.slice(1)).join(' ');
        return wrap([createElement(className)]);
    };
    query.fn = {};
    return query;
}

function createMixtbar(query) {
    const panel = createElement('panel');
    const builtInGroup = createElement('group');
    panel.appendChild(builtInGroup);

    const mixtbar = new (loadMixtbar(query))();
    mixtbar.getTab = () => wrap([panel]);
    mixtbar.createTab = () => null;
    mixtbar.getMorePanel = () => null;
    mixtbar.clearActiveData = () => {};
    mixtbar.processPanelVisible = () => {};
    mixtbar.isTabActive = () => false;
    mixtbar.isTabEmpty = () => false;
    mixtbar.setVisible = () => {};
    mixtbar.isExpanded = () => false;
    return {mixtbar, panel};
}

function createButton(caption, separator = false) {
    return {
        cmpEl: null,
        options: {caption, separator},
        render(slot) {
            this.setElement(slot);
        },
        setElement(slot) {
            this.cmpEl = wrap([slot[0] ?? slot]);
        }
    };
}

test('a plugin button starts a named group separated from the built-in ribbon group', () => {
    const query = createQuery();
    const {mixtbar, panel} = createMixtbar(query);
    const button = createButton('  Contracts  ');

    mixtbar.addCustomControls({action: 'plugins'}, [button], null, query);

    const pluginGroup = panel.children.at(-1);
    assert.equal(pluginGroup.className, 'group');
    assert.equal(pluginGroup.getAttribute('data-group'), 'Contracts');
    assert.equal(panel.children.at(-2).className, 'separator long');
    assert.equal(button.cmpEl[0].parentNode, pluginGroup);
});

test('a plugin button does not add a second separator after an explicit separator', () => {
    const query = createQuery();
    const {mixtbar, panel} = createMixtbar(query);
    const button = createButton('Contracts', true);

    mixtbar.addCustomControls({action: 'plugins'}, [button], null, query);

    const separators = panel.children.filter(node => node.className === 'separator long');
    assert.equal(separators.length, 1);
    assert.equal(panel.children[panel.children.indexOf(separators[0]) + 1].className, 'group');
});

test('following buttons for the same plugin stay in the named group', () => {
    const query = createQuery();
    const {mixtbar, panel} = createMixtbar(query);
    const buttons = [createButton('Contracts'), createButton('Reports')];

    mixtbar.addCustomControls({action: 'plugins'}, buttons, null, query);

    const pluginGroup = panel.children.at(-1);
    assert.equal(panel.children.filter(node => node.className === 'group').length, 2);
    assert.equal(pluginGroup.children.length, 2);
    assert.equal(pluginGroup.getAttribute('data-group'), 'Contracts');
});

test('removing the last plugin button removes its named group and separator', () => {
    const query = createQuery();
    const {mixtbar, panel} = createMixtbar(query);
    const button = createButton('Contracts');
    mixtbar.addCustomControls({action: 'plugins'}, [button], null, query);

    mixtbar.addCustomControls({action: 'plugins'}, null, [button], query);

    assert.deepEqual(panel.children.map(node => node.className), ['group']);
});
