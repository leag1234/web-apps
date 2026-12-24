/*
 * SPDX-FileCopyrightText: 2026 ElixirOffice contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

(function (root, factory) {
    if (typeof module === 'object' && module.exports) {
        module.exports = factory();
    } else if (typeof define === 'function' && define.amd) {
        define([], factory);
    } else {
        root.LineSpacingUtils = factory();
    }
})(typeof self !== 'undefined' ? self : this, function () {
    'use strict';

    var SINGLE = 0, ONE_HALF = 1, DOUBLE = 2, LEAST = 3, EXACT = 4, MULTIPLE = 5;

    function createItems(labels, c_paragraphLinerule) {
        return [
            {value: SINGLE, displayValue: labels.single, lineRule: c_paragraphLinerule.LINERULE_AUTO, line: 1, defaultValue: 1, minValue: 0.5, step: 0.01, defaultUnit: ''},
            {value: ONE_HALF, displayValue: labels.oneHalf, lineRule: c_paragraphLinerule.LINERULE_AUTO, line: 1.5, defaultValue: 1.5, minValue: 0.5, step: 0.01, defaultUnit: ''},
            {value: DOUBLE, displayValue: labels.double, lineRule: c_paragraphLinerule.LINERULE_AUTO, line: 2, defaultValue: 2, minValue: 0.5, step: 0.01, defaultUnit: ''},
            {value: LEAST, displayValue: labels.atLeast, lineRule: c_paragraphLinerule.LINERULE_LEAST, line: 5, defaultValue: 5, minValue: 0.03, step: 0.01, defaultUnit: 'cm'},
            {value: EXACT, displayValue: labels.exactly, lineRule: c_paragraphLinerule.LINERULE_EXACT, line: 5, defaultValue: 5, minValue: 0.03, step: 0.01, defaultUnit: 'cm'},
            {value: MULTIPLE, displayValue: labels.multiple, lineRule: c_paragraphLinerule.LINERULE_AUTO, line: 3, defaultValue: 3, minValue: 0.5, step: 0.01, defaultUnit: ''}
        ];
    }

    function getItem(items, id) {
        return items.find(function (item) {
            return item.value === id;
        });
    }

    function getItemByRule(items, lineRule) {
        return items.find(function (item) {
            return item.lineRule === lineRule;
        });
    }

    function getId(lineRule, line, c_paragraphLinerule) {
        if (lineRule === undefined || lineRule === null) {
            return null;
        }
        if (lineRule === c_paragraphLinerule.LINERULE_AUTO) {
            if (line === 1) return SINGLE;
            if (line === 1.5) return ONE_HALF;
            if (line === 2) return DOUBLE;
            return MULTIPLE;
        }
        if (lineRule === c_paragraphLinerule.LINERULE_LEAST) return LEAST;
        if (lineRule === c_paragraphLinerule.LINERULE_EXACT) return EXACT;
        return MULTIPLE;
    }

    function isPresetLine(id, line) {
        return (id === SINGLE && line === 1) ||
               (id === ONE_HALF && line === 1.5) ||
               (id === DOUBLE && line === 2);
    }

    function applyMetric(items, unitName, minValue, step) {
        [LEAST, EXACT].forEach(function (id) {
            var item = getItem(items, id);
            if (item) {
                item.defaultUnit = unitName;
                item.minValue = minValue;
                item.step = step;
            }
        });
    }

    function fieldValueOnRuleChange(prevItem, newItem, currentValue, fromMM, c_paragraphLinerule) {
        if (!newItem)
            return currentValue;
        if (newItem.lineRule === c_paragraphLinerule.LINERULE_AUTO)
            return newItem.defaultValue;
        if ((newItem.lineRule === c_paragraphLinerule.LINERULE_LEAST || newItem.lineRule === c_paragraphLinerule.LINERULE_EXACT) &&
            prevItem && prevItem.lineRule === c_paragraphLinerule.LINERULE_AUTO)
            return fromMM(newItem.defaultValue);
        return currentValue;
    }

    return {
        SINGLE: SINGLE,
        ONE_HALF: ONE_HALF,
        DOUBLE: DOUBLE,
        LEAST: LEAST,
        EXACT: EXACT,
        MULTIPLE: MULTIPLE,
        createItems: createItems,
        getItem: getItem,
        getItemByRule: getItemByRule,
        getId: getId,
        isPresetLine: isPresetLine,
        applyMetric: applyMetric,
        fieldValueOnRuleChange: fieldValueOnRuleChange
    };
});
