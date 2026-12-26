const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

test('实测记录：命令与功能断言必须同时通过，各轮耗时独立保留', () => {
    const { inspect } = require('../scripts/check-perf-results')
    const rows = inspect({ results: [{ id: 'btnFullFormat', rounds: [
        { ok: true, verify: { ok: true }, ms: 0, wall: 31 },
        { ok: true, verify: { ok: false } }, { ok: true }, { ok: false, verify: { ok: true } }
    ] }] })
    assert.deepEqual(rows.map(row => row.ok), [true, false, false, false])
    assert.equal(rows[0].ms, 0)
    assert.equal(rows[0].wall, 31)
    assert.equal(rows[1].ms, null)
    assert.throws(() => inspect({ results: [] }))
})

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

test('字体列表缓存：存 localStorage，设置变更不失效，字体目录变了才重枚举', () => {
    const store = new Map()
    let dir = ['simsun.ttf', 'simhei.ttf']
    let enumerated = 0
    const sandbox = createSandbox({
        Application: {
            Version: '12.0',
            FileSystem: { tmpdir() { return 'C:/tmp' }, readdirSync() { return dir.slice() } },
            FontNames: {
                Count: 2,
                Item(index) { enumerated++; return index === 1 ? '宋体' : '黑体' }
            }
        },
        localStorage: {
            getItem(key) { return store.has(key) ? store.get(key) : null },
            setItem(key, value) { store.set(key, String(value)) },
            removeItem(key) { store.delete(key) }
        }
    })
    loadScript(sandbox, 'js/api.js')

    assert.equal(sandbox.GwApi.getInstalledFonts().length, 2)
    assert.equal(enumerated, 2, '首次逐项枚举')
    assert.equal(sandbox.GwApi.getInstalledFonts().length, 2)
    assert.equal(enumerated, 2, '同会话直接命中内存缓存')

    store.set('xkl-gw-settings-v1:rev', 'changed-revision')
    assert.equal(sandbox.GwApi.getInstalledFonts().length, 2)
    assert.equal(enumerated, 2, '保存设置（revision 变化）不应重枚举字体')

    const cached = JSON.parse(store.get('gwInstalledFonts:v2'))
    assert.equal(cached.names.length, 2)
    assert.ok(cached.sig, '缓存在 localStorage 里带字体目录指纹')

    dir = dir.concat(['newfont.ttf'])
    assert.equal(sandbox.GwApi.getInstalledFonts().length, 2)
    assert.equal(enumerated, 4, '字体目录变化后重新枚举')
})

test('字体缓存：用户目录、跨窗口刷新与有无指纹时的七天上限', () => {
    let now = 1000000000
    let names = ['宋体']
    let files = []
    let reads = 0
    const store = new Map()
    const localStorage = { getItem(key) { return store.get(key) }, setItem(key, value) { store.set(key, value) } }
    const app = {
        Version: '12.0',
        FileSystem: {
            tmpdir() { return 'D:/Users/U/AppData/Local/Temp/' },
            readdirSync(path) {
                if (path === 'D:\\Users\\U\\AppData\\Local\\Microsoft\\Windows\\Fonts') return files
                return ['simsun.ttf']
            }
        },
        FontNames: { get Count() { reads++; return names.length }, Item(i) { return names[i - 1] } }
    }
    function boot(windows, storage) {
        const s = createSandbox({
            Application: app, localStorage: storage, Date: { now: () => now },
            GwPlatform: { detect: () => ({ windows }) },
            addEventListener() {}, document: { addEventListener() {} }
        })
        loadScript(s, 'js/api.js')
        loadScript(s, 'ui/font-combo.js')
        return s
    }
    const host = boot(true, localStorage)
    assert.equal(host.GwApi.getInstalledFonts().length, 1)
    const dialog = boot(true, localStorage)
    assert.equal(dialog.GwApi.getInstalledFonts().length, 1)
    assert.equal(reads, 1)
    names.push('用户字体')
    files.push('new.ttf')
    assert.equal(host.GwApi.getInstalledFonts().length, 2)
    names.push('私有字体')
    assert.equal(dialog.GwFontCombo.refresh(), 3)
    assert.equal(host.GwApi.getInstalledFonts().length, 3)
    assert.equal(reads, 3, '手动刷新后宿主复用新缓存')
    const week = 7 * 86400000
    names = ['黑体']
    now += week
    assert.deepEqual(Array.from(host.GwApi.getInstalledFonts()), names)
    now += week
    boot(true, localStorage).GwApi.getInstalledFonts()
    assert.equal(reads, 5, '内存和跨会话缓存均有最长有效期')
    const linux = boot(false, null)
    linux.GwApi.getInstalledFonts()
    linux.GwApi.getInstalledFonts()
    assert.equal(reads, 6)
    now += week
    linux.GwApi.getInstalledFonts()
    assert.equal(reads, 7, '无指纹和持久化存储时也会重新读取')
})
