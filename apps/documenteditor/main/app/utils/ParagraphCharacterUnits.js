/*
 * SPDX-License-Identifier: AGPL-3.0-only
 */
'use strict';

define([], function () {
    var characterRegExp = /^\s*(-?\d+(?:[.,]\d+)?)\s*字\s*$/;
    var lineRegExp = /^\s*(-?\d+(?:[.,]\d+)?)\s*行\s*$/;

    function isEastAsianLocale(locale) {
        return /^(ja|zh)(?:[-_]|$)/i.test(locale || '');
    }

    function format(value, unit) {
        var rounded = Math.round(value * 10) / 10;
        return (String(rounded).replace(/\.0$/, '') + ' ' + unit).trim();
    }

    function parse(value, defaultUnit) {
        var match = characterRegExp.exec(value);
        if (match)
            return {value: parseFloat(match[1].replace(',', '.')), unit: '字'};

        match = lineRegExp.exec(value);
        if (match)
            return {value: parseFloat(match[1].replace(',', '.')), unit: '行'};

        return {value: parseFloat(value), unit: defaultUnit};
    }

    function fromMM(value, unitSize) {
        return value / unitSize;
    }

    function toMM(value, unitSize) {
        return value * unitSize;
    }

    return {
        isEastAsianLocale: isEastAsianLocale,
        format: format,
        parse: parse,
        fromMM: fromMM,
        toMM: toMM
    };
});
