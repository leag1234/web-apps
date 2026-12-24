'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

function loadProblemReport() {
    const source = fs.readFileSync(
        path.join(__dirname, '../../apps/common/main/lib/util/ProblemReport.js'),
        'utf8'
    );
    let exports;
    const define = (dependencies, factory) => {
        exports = factory();
    };
    new Function('define', source)(define);
    return exports;
}

test('builds a fixed English problem report', () => {
    const api = loadProblemReport();
    const report = api.build({
        version: '1.2.3',
        build: '456',
        os: 'Windows 10',
        editor: 'word',
        errorId: 1234,
        errorLevel: 1,
        message: 'Unexpected token',
        stack: 'Error: x\n    at foo (/app/word.js:12:34)'
    });

    assert.match(report, /Editor engine: 1\.2\.3 \(build 456\)/);
    assert.match(report, /OS: Windows 10/);
    assert.match(report, /Editor: word/);
    assert.match(report, /Error ID: 1234/);
    assert.match(report, /Error level: 1/);
    assert.match(report, /Message: Unexpected token/);
    assert.match(report, /1\. word\.js:12:34/);
});

test('redacts paths, file URLs, tokens, and document-like names', () => {
    const api = loadProblemReport();
    const report = api.build({
        version: '1.2.3',
        build: '456',
        os: 'Linux',
        editor: 'cell',
        errorId: 1,
        errorLevel: 1,
        message: 'Cannot open /home/alice/Documents/secret.docx and file:///home/alice/Documents/secret.docx?token=abc',
        stack: [
            'Error: x',
            '    at foo (/home/alice/Documents/secret.docx:12:34)',
            '    at bar (file:///home/alice/Documents/secret.docx?token=abc:56:78)',
            '    at baz (https://example.com/app.js?token=abc:1:2)'
        ].join('\n')
    });

    assert.ok(!report.includes('/home/alice'));
    assert.ok(!report.includes('secret.docx'));
    assert.ok(!report.includes('file://'));
    assert.ok(!report.includes('token='));
    assert.match(report, /app\.js:1:2/);
});

test('keeps only the first eight stack frames', () => {
    const api = loadProblemReport();
    const stack = Array.from({length: 10}, (_, index) =>
        `    at f${index} (/tmp/file${index}.js:${index}:${index})`
    ).join('\n');
    const report = api.build({stack});

    assert.match(report, /8\. file7\.js:7:7/);
    assert.ok(!report.includes('file8.js'));
    assert.ok(!report.includes('file9.js'));
});

test('builds a safe prefilled GitHub issue URL', () => {
    const api = loadProblemReport();
    const report = 'x'.repeat(10000);
    const url = api.issueUrl(report);

    assert.ok(url.startsWith('https://github.com/leag1234/elixiroffice/issues/new?'));
    assert.ok(url.length <= 7000);
});

test('app line names the desktop version from the Electron user agent', () => {
    assert.equal(loadProblemReport().app('Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 ElixirOffice/0.9.9 Chrome/140 Electron/38'), 'ElixirOffice 0.9.9 desktop');
    assert.equal(loadProblemReport().app('Mozilla/5.0 (X11; Linux x86_64) Chrome/140 Safari/537.36'), 'ElixirOffice web');
});
