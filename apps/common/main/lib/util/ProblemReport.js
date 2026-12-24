define([], function () {
    'use strict';

    var MAX_MESSAGE_LENGTH = 500;
    var MAX_STACK_FRAMES = 8;
    var MAX_ISSUE_URL_LENGTH = 7000;
    var ISSUE_URL = 'https://github.com/leag1234/elixiroffice/issues/new';
    var ISSUE_TITLE = 'ElixirOffice editing problem';

    function clean(value) {
        if (value === undefined || value === null) {
            return '';
        }

        return String(value).replace(/[\u0000-\u001f\u007f]/g, ' ').trim();
    }

    function redactText(value) {
        if (typeof value !== 'string') {
            return '';
        }

        return value
            .replace(/\b(?:https?|file):\/\/\S+/gi, '[redacted]')
            .replace(/(?:^|\s)(?:[A-Za-z]:)?(?:[\/\\])[^\s"'<>]+/g, '$1[redacted]')
            .replace(/(?:^|\s)~\/[^\s"'<>]+/g, '$1[redacted]')
            .replace(/[\w.+-]+@[\w.-]+/g, '[redacted]')
            .replace(/["'`][^"'`\n]{1,500}["'`]/g, '[redacted]')
            .replace(/[\u0000-\u001f\u007f]/g, ' ')
            .trim();
    }

    function frameLocation(frame) {
        var match = frame.match(/(?:\(|@)?([^()@]+):(\d+):(\d+)\)?$/);
        if (!match) {
            return '[redacted]';
        }

        var location = match[1].split(/[?#]/)[0];
        var name = location.split(/[\\/]/).pop();
        if (!/^(?:[\w.-]+\.(?:js|mjs|cjs|html?|wasm)|<anonymous>|eval|VM\d+)$/i.test(name)) {
            return '[redacted]';
        }

        return name + ':' + match[2] + ':' + match[3];
    }

    function normalizeStack(stack) {
        var lines = String(stack || '').split(/\r?\n/);
        var frames = [];

        for (var i = 0; i < lines.length && frames.length < MAX_STACK_FRAMES; i++) {
            var line = lines[i].trim();
            if (/^(?:at\s|.*@)/.test(line)) {
                frames.push(frameLocation(line));
            }
        }

        return frames;
    }

    function os(userAgent) {
        var ua = String(userAgent || navigator.userAgent || '');
        var match;

        if ((match = ua.match(/Windows NT ([\d.]+)/))) {
            return 'Windows ' + match[1];
        }
        if ((match = ua.match(/Mac OS X ([\d_]+)/))) {
            return 'macOS ' + match[1].replace(/_/g, '.');
        }
        if ((match = ua.match(/Android ([\d.]+)/))) {
            return 'Android ' + match[1];
        }
        if (/Linux/.test(ua)) {
            return 'Linux';
        }

        return 'Unknown';
    }

    // Electron's user agent carries "<app name>/<app version>"; a browser has none
    function app(userAgent) {
        var ua = String(userAgent || (typeof navigator !== 'undefined' && navigator.userAgent) || '');
        var match = ua.match(/elixir-?office\/(\d[\w.-]*)/i);
        return match ? 'ElixirOffice ' + match[1] + ' desktop' : 'ElixirOffice web';
    }

    function build(options) {
        options = options || {};
        var message = redactText(String(options.message || 'Unknown error')).slice(0, MAX_MESSAGE_LENGTH);
        var frames = normalizeStack(options.stack);
        var lines = [
            'ElixirOffice problem report',
            'App: ' + clean(options.app || app()),
            'Editor engine: ' + clean(options.version) + ' (build ' + clean(options.build) + ')',
            'OS: ' + clean(options.os),
            'Editor: ' + clean(options.editor),
            'Error ID: ' + clean(options.errorId),
            'Error level: ' + clean(options.errorLevel),
            'Message: ' + message,
            'Stack:'
        ];

        if (frames.length) {
            for (var i = 0; i < frames.length; i++) {
                lines.push((i + 1) + '. ' + frames[i]);
            }
        } else {
            lines.push('[redacted]');
        }

        return lines.join('\n');
    }

    function issueUrl(report) {
        var body = String(report || '');
        var url = ISSUE_URL + '?title=' + encodeURIComponent(ISSUE_TITLE) +
            '&body=' + encodeURIComponent(body);

        while (url.length > MAX_ISSUE_URL_LENGTH && body.length > 0) {
            body = body.slice(0, Math.max(0, body.length - (url.length - MAX_ISSUE_URL_LENGTH) - 1));
            url = ISSUE_URL + '?title=' + encodeURIComponent(ISSUE_TITLE) +
                '&body=' + encodeURIComponent(body);
        }

        return url.slice(0, MAX_ISSUE_URL_LENGTH);
    }

    return {
        app: app,
        build: build,
        issueUrl: issueUrl,
        normalizeStack: normalizeStack,
        os: os,
        redactText: redactText
    };
});
