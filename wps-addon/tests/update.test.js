const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const { ROOT, createSandbox, loadScript } = require('./helpers/load-addon')
const { extractChangelog, buildReleaseBody } = require('../scripts/release-body.js')

function createStorage() {
    const data = {}
    return {
        getItem(key) {
            return Object.prototype.hasOwnProperty.call(data, key) ? data[key] : null
        },
        setItem(key, value) {
            data[key] = String(value)
        },
        removeItem(key) {
            delete data[key]
        }
    }
}

function createXhr(response, status) {
    return function XMLHttpRequest() {
        this.readyState = 0
        this.status = 0
        this.responseText = ''
        this.open = function () { }
        this.abort = function () { }
        this.send = function () {
            this.readyState = 4
            this.status = status === undefined ? 200 : status
            this.responseText = JSON.stringify(response)
            if (this.onreadystatechange) this.onreadystatechange()
        }
    }
}

function createUpdateSandbox(options) {
    const opts = options || {}
    const storage = opts.storage || createStorage()
    const alerts = []
    const confirms = []
    const opened = []
    const sandbox = createSandbox({
        wps: { PluginStorage: storage },
        localStorage: opts.localStorage,
        XMLHttpRequest: createXhr(opts.release, opts.status),
        GwApi: {
            openUrl(url) { opened.push(url) }
        },
        alert(message) { alerts.push(String(message)) },
        confirm(message) {
            confirms.push(String(message))
            return opts.confirm !== false
        },
        setTimeout: opts.setTimeout || setTimeout,
        clearTimeout: opts.clearTimeout || clearTimeout,
        GwSettings: opts.settings,
        GW_MAIN_PAGE: true
    })
    loadScript(sandbox, 'js/update.js')
    return { sandbox, storage, alerts, confirms, opened }
}

test('检查更新：内置版本与 package.json 一致', () => {
    const { sandbox } = createUpdateSandbox()
    const pkg = JSON.parse(fs.readFileSync(path.join(ROOT, 'package.json'), 'utf8'))
    assert.equal(sandbox.GwUpdate.version, pkg.version)
    assert.equal(sandbox.GwUpdate.repo, 'erma0/gw')
    assert.equal(sandbox.GwUpdate.pageUrl, 'https://erma0.github.io/gw/')
})

test('检查更新：版本比较支持 v 前缀、缺位和预发布版本', () => {
    const { sandbox } = createUpdateSandbox()
    const compare = sandbox.GwUpdate.compareVersions

    assert.equal(compare('v2.1.0', '2.0.9'), 1)
    assert.equal(compare('2.0', '2.0.0'), 0)
    assert.equal(compare('2.0.0', '2.0.1'), -1)
    assert.equal(compare('2.0.0-beta.1', '2.0.0'), -1)
    assert.equal(compare('2.0.0', '2.0.0-beta.1'), 1)
    assert.equal(compare('2.0.0-beta.2', '2.0.0-beta.10'), -1)
})

test('检查更新：启动后默认安排一次延迟检查', () => {
    const timers = []
    const { sandbox } = createUpdateSandbox({
        setTimeout(fn, ms) {
            timers.push(ms)
            return 1
        },
        clearTimeout() { }
    })

    sandbox.GwUpdate.schedule()

    assert.deepEqual(timers, [8000])
})

test('检查更新：常规设置关闭后不安排自动检查', () => {
    const timers = []
    const { sandbox } = createUpdateSandbox({
        settings: {
            get() { return { general: { autoCheckUpdate: false } } }
        },
        setTimeout(fn, ms) {
            timers.push(ms)
            return 1
        },
        clearTimeout() { }
    })

    sandbox.GwUpdate.schedule()

    assert.deepEqual(timers, [])
})

test('检查更新：Linux 同样打开网页安装页并提示备用离线包', async () => {
    const { sandbox, confirms, opened } = createUpdateSandbox({ release: { tag_name: 'v2.0.1' } })
    sandbox.GwPlatform = { detect: () => ({ linux: true }) }
    await sandbox.GwUpdate.check({ manual: true })
    assert.match(confirms[0], /实验支持.*Linux 离线包/)
    assert.deepEqual(opened, [sandbox.GwUpdate.pageUrl])
})

test('检查更新：发现新版后提示并打开网页安装页', async () => {
    const { sandbox, storage, confirms, opened } = createUpdateSandbox({
        release: {
            tag_name: 'v2.0.1',
            name: '小恐龙公文排版助手 WPS 专版 2.0.1',
            html_url: 'https://github.com/erma0/gw/releases/tag/v2.0.1'
        }
    })

    const result = await sandbox.GwUpdate.check({ manual: true })

    assert.equal(result.state, 'update')
    assert.equal(result.latest, '2.0.1')
    assert.equal(confirms.length, 1)
    assert.match(confirms[0], /发现新版本 2\.0\.1/)
    assert.match(confirms[0], /是否打开网页安装页/)
    assert.deepEqual(opened, ['https://erma0.github.io/gw/'])
    assert.match(storage.getItem('gwUpdateSkip:v1'), /2\.0\.1/)
    assert.match(storage.getItem('gwUpdateCheck:v1'), /2\.0\.1/)
})

test('检查更新：发现新版时在提示中展示更新内容', async () => {
    const releaseBody = [
        '## 小恐龙公文排版助手 · WPS 专版 v2.0.1',
        '',
        '### 更新内容',
        '',
        '#### 新增',
        '',
        '- 支持网页离线安装',
        '',
        '#### 修复',
        '',
        '- 修复 **模型下拉空白**',
        '',
        '<!-- changelog-end -->',
        '',
        '### 推荐方式：网页离线安装',
        '',
        '这是安装说明。'
    ].join('\n')
    const { sandbox, confirms } = createUpdateSandbox({
        release: {
            tag_name: 'v2.0.1',
            html_url: 'https://github.com/erma0/gw/releases/tag/v2.0.1',
            body: releaseBody
        }
    })

    const result = await sandbox.GwUpdate.check({ manual: true })

    assert.equal(result.state, 'update')
    assert.equal(result.notes, '【新增】\n· 支持网页离线安装\n【修复】\n· 修复 模型下拉空白')
    assert.match(confirms[0], /更新内容：/)
    assert.match(confirms[0], /支持网页离线安装/)
    assert.doesNotMatch(confirms[0], /这是安装说明/)
})

test('检查更新：用户取消后不再为同一版本自动弹窗', async () => {
    const storage = createStorage()
    storage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: Date.now() - 25 * 60 * 60 * 1000 }))
    storage.setItem('gwUpdateSkip:v1', JSON.stringify({ version: '2.0.1', time: Date.now() }))
    const { sandbox, confirms, opened } = createUpdateSandbox({
        storage,
        release: { tag_name: 'v2.0.1', html_url: 'https://github.com/erma0/gw/releases/tag/v2.0.1' }
    })

    const result = await sandbox.GwUpdate.check({ manual: false })

    assert.equal(result.state, 'update')
    assert.equal(confirms.length, 0)
    assert.deepEqual(opened, [])
})

test('检查更新：手动检查不受跳过记录和频率限制', async () => {
    const storage = createStorage()
    storage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: Date.now() }))
    storage.setItem('gwUpdateSkip:v1', JSON.stringify({ version: '2.0.1', time: Date.now() }))
    const { sandbox, confirms, opened } = createUpdateSandbox({
        storage,
        release: { tag_name: 'v2.0.1', html_url: 'https://github.com/erma0/gw/releases/tag/v2.0.1' }
    })

    const result = await sandbox.GwUpdate.check({ manual: true })

    assert.equal(result.state, 'update')
    assert.equal(confirms.length, 1)
    assert.equal(opened.length, 1)
})

test('检查更新：自动检查在 24 小时内只发一次请求', async () => {
    const storage = createStorage()
    storage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: Date.now() - 1000 }))
    const { sandbox, confirms } = createUpdateSandbox({ storage })

    const result = await sandbox.GwUpdate.check({ manual: false })

    assert.equal(result.state, 'throttled')
    assert.equal(confirms.length, 0)
})

test('检查更新：手动检查已是最新版本时给出提示', async () => {
    const current = require(path.join(ROOT, 'package.json')).version
    const { sandbox, alerts, opened } = createUpdateSandbox({
        release: { tag_name: 'v' + current, html_url: 'https://github.com/erma0/gw/releases/tag/v' + current }
    })

    const result = await sandbox.GwUpdate.check({ manual: true })

    assert.equal(result.state, 'latest')
    assert.equal(alerts.length, 1)
    assert.match(alerts[0], new RegExp('当前已是最新版本（' + current.replace(/\./g, '\\.') + '）'))
    assert.deepEqual(opened, [])
})

test('检查更新：手动检查已是最新版本时展示本次更新内容', async () => {
    const current = require(path.join(ROOT, 'package.json')).version
    const body = '### 更新内容\n\n#### 新增\n\n- 新增更新日志\n\n<!-- changelog-end -->\n\n### 推荐方式：网页离线安装'
    const { sandbox, alerts } = createUpdateSandbox({
        release: { tag_name: 'v' + current, html_url: 'https://github.com/erma0/gw/releases/tag/v' + current, body }
    })

    const result = await sandbox.GwUpdate.check({ manual: true })

    assert.equal(result.state, 'latest')
    assert.match(alerts[0], /当前已是最新版本/)
    assert.match(alerts[0], /更新内容：/)
    assert.match(alerts[0], /新增更新日志/)
    assert.doesNotMatch(alerts[0], /推荐方式/)
})

test('检查更新：没有 Release 时给出可理解的提示', async () => {
    const current = require(path.join(ROOT, 'package.json')).version
    const { sandbox, alerts } = createUpdateSandbox({ status: 404 })

    const result = await sandbox.GwUpdate.check({ manual: true })

    assert.equal(result.state, 'error')
    assert.equal(alerts.length, 1)
    assert.match(alerts[0], /还没有可用的 Release/)
    assert.match(alerts[0], new RegExp('当前 ' + current.replace(/\./g, '\\.')))
})

test('检查更新：重启后 localStorage 里的上次检查记录仍然生效', async () => {
    const localStorage = createStorage()
    const first = createUpdateSandbox({
        localStorage: localStorage,
        release: { tag_name: 'v1.1.0', html_url: 'https://github.com/erma0/gw/releases/tag/v1.1.0' }
    })
    await first.sandbox.GwUpdate.check({ manual: true })
    assert.ok(localStorage.getItem('gwUpdateCheck:v1'))

    // 新进程里 PluginStorage 为空，只有 localStorage 保留上次记录
    const second = createUpdateSandbox({
        localStorage: localStorage,
        release: { tag_name: 'v2.0.1', html_url: 'https://github.com/erma0/gw/releases/tag/v2.0.1' }
    })
    const result = await second.sandbox.GwUpdate.check({ manual: false })

    assert.equal(result.state, 'throttled')
    assert.equal(second.confirms.length, 0)
})

test('检查更新：重启后 localStorage 里的跳过记录仍然阻止同版本再次弹窗', async () => {
    const now = Date.now()
    const localStorage = createStorage()
    localStorage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: now - 25 * 60 * 60 * 1000 }))
    localStorage.setItem('gwUpdateSkip:v1', JSON.stringify({ version: '2.0.1', time: now }))
    const { sandbox, confirms } = createUpdateSandbox({
        localStorage: localStorage,
        release: { tag_name: 'v2.0.1', html_url: 'https://github.com/erma0/gw/releases/tag/v2.0.1' }
    })

    const result = await sandbox.GwUpdate.check({ manual: false })

    assert.equal(result.state, 'update')
    assert.equal(confirms.length, 0)
})

test('更新检查：localStorage 记录较新时优先于 PluginStorage', async () => {
    const now = Date.now()
    const localStorage = createStorage()
    const pluginStorage = createStorage()
    localStorage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: now - 1000 }))
    pluginStorage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: now - 25 * 60 * 60 * 1000 }))
    const { sandbox } = createUpdateSandbox({ localStorage: localStorage, storage: pluginStorage })

    const result = await sandbox.GwUpdate.check({ manual: false })

    assert.equal(result.state, 'throttled')
})

test('更新检查：PluginStorage 记录较新时同样优先采用', async () => {
    const now = Date.now()
    const localStorage = createStorage()
    const pluginStorage = createStorage()
    localStorage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: now - 25 * 60 * 60 * 1000 }))
    pluginStorage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: now - 1000 }))
    const { sandbox } = createUpdateSandbox({ localStorage: localStorage, storage: pluginStorage })

    const result = await sandbox.GwUpdate.check({ manual: false })

    assert.equal(result.state, 'throttled')
})

test('更新检查：写入同时落到 localStorage 与 PluginStorage', async () => {
    const localStorage = createStorage()
    const pluginStorage = createStorage()
    const { sandbox } = createUpdateSandbox({
        localStorage: localStorage,
        storage: pluginStorage,
        confirm: false,
        release: { tag_name: 'v2.0.1', html_url: 'https://github.com/erma0/gw/releases/tag/v2.0.1' }
    })

    await sandbox.GwUpdate.check({ manual: true })

    assert.ok(JSON.parse(localStorage.getItem('gwUpdateCheck:v1')).time)
    assert.ok(JSON.parse(pluginStorage.getItem('gwUpdateCheck:v1')).time)
    assert.match(localStorage.getItem('gwUpdateSkip:v1'), /2\.0\.1/)
    assert.match(pluginStorage.getItem('gwUpdateSkip:v1'), /2\.0\.1/)
})

test('更新日志：当前版本有记录并生成 Release 正文', () => {
    const pkg = JSON.parse(fs.readFileSync(path.join(ROOT, 'package.json'), 'utf8'))
    const changelog = fs.readFileSync(path.join(ROOT, '..', 'CHANGELOG.md'), 'utf8')
    const notes = extractChangelog(changelog, 'v' + pkg.version)

    assert.ok(notes.length > 0)
    assert.match(notes, /^#### /m)
    const body = buildReleaseBody({ tag: 'v' + pkg.version })
    assert.ok(body.includes(notes))
    assert.match(body, /### 更新内容/)
    assert.match(body, /网页离线安装/)
    assert.match(body, /<!-- changelog-end -->/)
    assert.doesNotMatch(body, /## \[未发布\]/)
})

test('更新日志：按版本截取内容，缺少版本时明确报错', () => {
    const markdown = [
        '# 更新日志',
        '',
        '## [1.2.0] - 2026-12-16',
        '',
        '### 新增',
        '',
        '- 新功能',
        '',
        '## [1.1.0] - 2026-12-15',
        '',
        '- 旧功能'
    ].join('\n')

    assert.equal(extractChangelog(markdown, '1.2.0'), '#### 新增\n\n- 新功能')
    assert.equal(extractChangelog(markdown, 'v1.1.0'), '- 旧功能')
    assert.throws(() => extractChangelog(markdown, '9.9.9'), /缺少版本 9\.9\.9/)
})
