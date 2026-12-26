const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function loadPlatform(overrides) {
    const sandbox = createSandbox(Object.assign({}, overrides || {}))
    loadScript(sandbox, 'js/platform.js')
    return sandbox.GwPlatform
}

test('平台：识别 Linux / Windows 并按平台归一化路径', () => {
    const linux = loadPlatform({ navigator: { platform: 'Linux x86_64', userAgent: 'Mozilla/5.0 (X11; Linux x86_64) WPS' } })
    assert.equal(linux.detect().linux, true)
    assert.equal(linux.normalizePath('C:\\Docs/Test.DOCX'), 'C:/Docs/Test.DOCX', 'Linux 保留大小写，只统一分隔符')
    assert.equal(linux.normalizePath('/home//user/a.docx'), '/home/user/a.docx')

    const windows = loadPlatform({ navigator: { platform: 'Win32', userAgent: 'Windows' } })
    assert.equal(windows.detect().windows, true)
    assert.equal(windows.normalizePath('C:/Docs/Test.DOCX'), 'c:\\docs\\test.docx', 'Windows 做大小写归一')
})

test('平台：外部链接失败时降级为复制链接', () => {
    const copied = []
    const sandbox = createSandbox({
        navigator: {
            platform: 'Linux',
            clipboard: { writeText(text) { copied.push(text) } }
        },
        open() { throw new Error('blocked') }
    })
    loadScript(sandbox, 'js/platform.js')
    const platform = sandbox.GwPlatform
    const result = platform.openUrl('https://erma0.github.io/gw/')
    assert.equal(result.ok, false, 'open 抛错时返回失败，由 api.openUrl 降级为复制链接')

    const failing = createSandbox({
        navigator: { platform: 'Linux', clipboard: { writeText(text) { copied.push(text) } } }
    })
    loadScript(failing, 'js/platform.js')
    const blocked = failing.GwPlatform.openUrl('https://example.com/a')
    assert.equal(blocked.ok, false)
    assert.equal(failing.GwPlatform.copyText('https://example.com/a'), true)
    assert.ok(copied.indexOf('https://example.com/a') >= 0)
    assert.equal(failing.GwPlatform.openUrl('file:///etc/passwd').ok, false, '拒绝非 http(s)')
})

test('平台：能力诊断覆盖版本、后端、FileSystem、撤销、导出、字体与链接', () => {
    const doc = {
        Content: { WordOpenXML: '<w:document/>' },
        Paragraphs: { Count: 12 },
        ExportAsFixedFormat() { },
        Undo() { }
    }
    const sandbox = createSandbox({
        navigator: { platform: 'Linux x86_64' },
        Application: {
            Version: '12.1.0.16910',
            ActiveDocument: doc,
            FontNames: { Count: 3 },
            UndoRecord: {},
            ShowDialog() { },
            OAAssist: { ShellExecute() { } },
            FileSystem: { readFileString() { }, writeFileString() { } }
        },
        wps: { CreateTaskPane() { } }
    })
    loadScript(sandbox, 'js/platform.js')
    const report = sandbox.GwPlatform.diagnostics()
    assert.equal(report.os, 'linux')
    assert.equal(report.wpsVersion, '12.1.0.16910')
    assert.equal(report.backend.backend, 'xml')
    const byKey = {}
    report.capabilities.forEach(function (item) { byKey[item.key] = item })
    assert.equal(byKey.platform.status, 'supported')
    assert.equal(byKey.wordOpenXML.status, 'supported')
    assert.equal(byKey.paragraphs.detail, '段落 12 个')
    assert.equal(byKey.fileSystem.status, 'supported')
    assert.equal(byKey.undo.status, 'supported')
    assert.equal(byKey.taskPane.status, 'supported')
    assert.equal(byKey.export.status, 'supported')
    assert.equal(byKey.fonts.status, 'supported')
    assert.equal(byKey.links.status, 'supported')

    sandbox.GwPlatform.recordFailure('xml', 'XML 排版回退 risky-markup')
    sandbox.GwPlatform.recordFailure('settings', 'QuotaExceeded')
    const failures = sandbox.GwPlatform.getFailures()
    assert.equal(failures.length, 2)
    assert.equal(failures[0].scope, 'xml')
    sandbox.GwPlatform.clearFailures()
    assert.equal(sandbox.GwPlatform.getFailures().length, 0)
})

test('平台：WordOpenXML 不可用或超过 20MB 时后端回退 COM', () => {
    const sandbox = createSandbox({
        Application: {
            ActiveDocument: { Content: { WordOpenXML: '' } }
        }
    })
    loadScript(sandbox, 'js/platform.js')
    assert.equal(sandbox.GwPlatform.documentBackend().backend, 'com')

    const huge = 'x'.repeat(21 * 1024 * 1024)
    const big = createSandbox({
        Application: { ActiveDocument: { Content: { WordOpenXML: huge } } }
    })
    loadScript(big, 'js/platform.js')
    assert.equal(big.GwPlatform.documentBackend().backend, 'com')
    assert.match(big.GwPlatform.documentBackend().reason, /20MB/)
})