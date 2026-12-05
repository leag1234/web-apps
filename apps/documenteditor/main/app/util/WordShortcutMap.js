/*
 * SPDX-License-Identifier: AGPL-3.0-only
 * Copyright (C) ElixirOffice contributors
 */

/**
 *  WordShortcutMap.js
 *
 *  One table of the Word shortcuts that web-apps binds or displays itself
 *  (the editing shortcuts live in sdkjs). With a Spanish interface Word uses
 *  the Spanish shortcuts of Microsoft Word for Windows, so the letters follow
 *  the Spanish table instead of the English one; every other language keeps
 *  the English shortcuts.
 */

define([
    'common/locale'
], function () {
    'use strict';

    // English (default) bindings; keymaster syntax on Windows/Linux, macOS in parentheses
    var EN = {
        open:        {win: 'ctrl+o,ctrl+f12,ctrl+alt+f2', mac: 'command+o'},
        new:         {win: 'ctrl+n',                   mac: 'command+n'},
        print:       {win: 'ctrl+alt+i,ctrl+f2,ctrl+shift+f12', mac: 'ctrl+alt+i,ctrl+f2,ctrl+shift+f12'},
        fontDialog:  {win: 'ctrl+d,ctrl+shift+f',        mac: 'command+d'},
        goTo:        {win: 'ctrl+g,f5',                  mac: 'command+alt+g,f5'},
        find:        {win: 'ctrl+f',                     mac: 'command+f'},
        replace:     {win: 'ctrl+h',                     mac: 'command+h'},
        closeDoc:    {win: 'ctrl+w,ctrl+f4',             mac: 'command+w,command+f4'},
        // display hints (Windows/Linux, macOS)
        hintFont:        ['Ctrl+D', '⌘D'],
        hintHyperlink:   ['Ctrl+K', '⌘K'],
        hintPrint:       ['Ctrl+P', '⌘P']
    };

    // Microsoft Word for Windows, Spanish interface
    var ES = {
        open:        {win: 'ctrl+a,ctrl+f12,ctrl+alt+f2', mac: 'command+o'},
        new:         {win: 'ctrl+u', mac: 'command+n'},
        print:       {win: 'ctrl+p,ctrl+f2,ctrl+shift+f12', mac: 'ctrl+alt+i,ctrl+f2,ctrl+shift+f12'},
        fontDialog:  {win: '', mac: 'command+d'},   // no shortcut in Spanish
        goTo:        {win: 'ctrl+i,f5', mac: 'command+alt+g,f5'},
        find:        {win: 'ctrl+b', mac: 'command+f'},
        replace:     {win: 'ctrl+l', mac: 'command+h'},
        closeDoc:    {win: 'ctrl+r,ctrl+w,ctrl+f4', mac: 'command+w,command+f4'},
        hintFont:        ['', '⌘D'],
        hintHyperlink:   ['Ctrl+Alt+K', '⌘K'],
        hintPrint:       ['Ctrl+P', '⌘P']
    };

    var isSpanish = function () {
        return /^es(?:[-_]|$)/i.test(String(Common.Locale.getCurrentLanguage() || ''));
    };

    var table = function () {
        return isSpanish() ? ES : EN;
    };

    var api = {
        isSpanish: isSpanish,
        table: table,
        // keymaster binding for a command, '' when the command has no shortcut
        keys: function (name, mac) {
            var entry = table()[name];
            return entry ? (mac ? entry.mac : entry.win) : '';
        },
        // display hint [Windows/Linux, macOS] for a command
        hint: function (name) {
            return table()[name] || ['', ''];
        }
    };

    // Also global: several modules list this file among other dependencies and
    // read it as WordShortcutMap, like the other DE.* helpers.
    window.WordShortcutMap = api;
    return api;
});
