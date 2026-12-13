const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

test('日志：按自然日写入独立目录，临时文件清理不再删除日志', () => {
    const files = new Map()
    const removed = []
    const fs = {
        tmpdir() { return 'C:/tmp' },
        Exists(path) { return path === 'C:/tmp/gw-addon-logs' || files.has(path) },
        Mkdir() { },
        AppendFile(path, data) {
            files.set(path, (files.get(path) || '') + data)
            return true
        },
        readFileString(path) { return files.get(path) || '' },
        stat(path) { return { size: (files.get(path) || '').length } },
        readdirSync(dir) {
            return Array.from(files.keys())
                .filter(function (path) { return path.indexOf(dir + '/') === 0 })
                .map(function (path) { return path.slice(dir.length + 1) })
        },
        Remove(path) {
            files.delete(path)
            removed.push(path)
        }
    }
    const sandbox = createSandbox({
        Application: { FileSystem: fs },
        wps: {
            PluginStorage: {
                setItem() { },
                getItem() { return '' },
                removeItem() { }
            }
        }
    })
    loadScript(sandbox, 'js/api.js')

    sandbox.GwApi.perfLog('测试操作', 123, '2段')
    const status = sandbox.GwApi.getPerfLogStatus()
    assert.match(status.file, /gw-addon-logs[\\/]perf-\d{4}-\d{2}-\d{2}\.log$/)
    assert.equal(status.error, '')
    assert.ok(status.lines.some(function (line) { return /测试操作 123ms 2段$/.test(line) }))

    files.set('C:/tmp/gw-pdf-old.pdf', 'x')
    files.set('C:/tmp/gw-perf.log', 'old')
    sandbox.GwApi.cleanupTempFiles(1000)

    assert.equal(files.has('C:/tmp/gw-pdf-old.pdf'), false)
    assert.equal(files.has('C:/tmp/gw-perf.log'), true)
    assert.ok(removed.includes('C:/tmp/gw-pdf-old.pdf'))
    assert.equal(removed.includes('C:/tmp/gw-perf.log'), false)
})

test('日志：全量点击埋点写到独立 usage 文件，按 JSON 行可汇总', () => {
    const files = new Map()
    const fs = {
        tmpdir() { return 'C:/tmp' },
        Exists(path) { return path === 'C:/tmp/gw-addon-logs' || files.has(path) },
        Mkdir() { },
        AppendFile(path, data) {
            files.set(path, (files.get(path) || '') + data)
            return true
        },
        readFileString(path) { return files.get(path) || '' },
        stat(path) { return { size: (files.get(path) || '').length } },
        readdirSync() { return [] },
        Remove() { }
    }
    const sandbox = createSandbox({
        Application: { FileSystem: fs },
        wps: { PluginStorage: { setItem() { }, getItem() { return '' }, removeItem() { } } }
    })
    loadScript(sandbox, 'js/api.js')

    sandbox.GwApi.usageLog('btnFullFormat', 812, 'ok', 'paras=2101')
    sandbox.GwApi.usageLog('btnCleanGuide', 35, 'ok', 'paras=84')
    const status = sandbox.GwApi.getUsageLogStatus()
    assert.match(status.file, /gw-addon-logs[\\/]usage-\d{4}-\d{2}-\d{2}\.log$/)
    assert.equal(status.error, '')

    const lines = (files.get(status.file) || '').trim().split(/\r?\n/)
    assert.equal(lines.length, 2)
    const first = JSON.parse(lines[0])
    assert.equal(first.id, 'btnFullFormat')
    assert.equal(first.ms, 812)
    assert.equal(first.s, 'ok')
    assert.equal(first.x, 'paras=2101')
    assert.equal(JSON.parse(lines[1]).id, 'btnCleanGuide')

    const perfKeys = Array.from(files.keys()).filter(function (path) { return /perf-\d{4}-\d{2}-\d{2}\.log$/.test(path) })
    perfKeys.forEach(function (path) {
        assert.equal((files.get(path) || '').indexOf('btnFullFormat'), -1, '点击埋点不混进 perf 日志')
    })
})
