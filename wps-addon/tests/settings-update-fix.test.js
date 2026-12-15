const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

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

function createXhr(release) {
    return function XMLHttpRequest() {
        this.readyState = 0
        this.status = 0
        this.responseText = ''
        this.open = function () { }
        this.abort = function () { }
        this.send = function () {
            this.readyState = 4
            this.status = 200
            this.responseText = JSON.stringify(release || {})
            if (this.onreadystatechange) this.onreadystatechange()
        }
    }
}

function loadUpdate(options) {
    const opts = options || {}
    const confirms = []
    const sandbox = createSandbox({
        wps: { PluginStorage: opts.pluginStorage || createStorage() },
        localStorage: opts.localStorage,
        XMLHttpRequest: createXhr({ tag_name: 'v2.0.1', html_url: 'https://github.com/erma0/gw/releases/tag/v2.0.1' }),
        GwApi: { openUrl() { } },
        alert() { },
        confirm(message) {
            confirms.push(String(message))
            return false
        },
        setTimeout: setTimeout,
        clearTimeout: clearTimeout,
        GwSettings: opts.settings,
        GW_MAIN_PAGE: true
    })
    loadScript(sandbox, 'js/update.js')
    return { sandbox, confirms }
}

function loadSettings(localStorage) {
    const sandbox = createSandbox({ localStorage: localStorage })
    loadScript(sandbox, 'js/settings.js')
    return sandbox.GwSettings
}

test('更新检查：重启后 PluginStorage 为空，仍从 localStorage 读取节流与跳过记录', async () => {
    const localStorage = createStorage()
    const first = loadUpdate({ localStorage: localStorage })

    const prompted = await first.sandbox.GwUpdate.check({ manual: false })
    assert.equal(prompted.state, 'update')
    assert.equal(first.confirms.length, 1)

    // 新进程：PluginStorage 重新创建为空，localStorage 保留上次检查结果
    const second = loadUpdate({ localStorage: localStorage })
    const throttled = await second.sandbox.GwUpdate.check({ manual: false })
    assert.equal(throttled.state, 'throttled')
    assert.equal(second.confirms.length, 0)

    // 24 小时节流窗口过去后再次检查，同版本仍只提醒一次
    const stale = JSON.parse(localStorage.getItem('gwUpdateCheck:v1'))
    stale.time = Date.now() - 25 * 60 * 60 * 1000
    localStorage.setItem('gwUpdateCheck:v1', JSON.stringify(stale))
    const third = loadUpdate({ localStorage: localStorage })
    const result = await third.sandbox.GwUpdate.check({ manual: false })
    assert.equal(result.state, 'update')
    assert.equal(third.confirms.length, 0)
})

test('更新检查：localStorage 记录较新时优先于 PluginStorage', async () => {
    const now = Date.now()
    const localStorage = createStorage()
    const pluginStorage = createStorage()
    localStorage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: now - 1000 }))
    pluginStorage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: now - 25 * 60 * 60 * 1000 }))
    const { sandbox } = loadUpdate({ localStorage: localStorage, pluginStorage: pluginStorage })

    const result = await sandbox.GwUpdate.check({ manual: false })

    assert.equal(result.state, 'throttled')
})

test('更新检查：PluginStorage 记录较新时同样优先采用', async () => {
    const now = Date.now()
    const localStorage = createStorage()
    const pluginStorage = createStorage()
    localStorage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: now - 25 * 60 * 60 * 1000 }))
    pluginStorage.setItem('gwUpdateCheck:v1', JSON.stringify({ time: now - 1000 }))
    const { sandbox } = loadUpdate({ localStorage: localStorage, pluginStorage: pluginStorage })

    const result = await sandbox.GwUpdate.check({ manual: false })

    assert.equal(result.state, 'throttled')
})

test('更新检查：写入同时落到 localStorage 与 PluginStorage', async () => {
    const localStorage = createStorage()
    const pluginStorage = createStorage()
    const { sandbox } = loadUpdate({ localStorage: localStorage, pluginStorage: pluginStorage })

    await sandbox.GwUpdate.check({ manual: true })

    assert.ok(JSON.parse(localStorage.getItem('gwUpdateCheck:v1')).time)
    assert.ok(JSON.parse(pluginStorage.getItem('gwUpdateCheck:v1')).time)
    assert.match(localStorage.getItem('gwUpdateSkip:v1'), /2\.0\.1/)
    assert.match(pluginStorage.getItem('gwUpdateSkip:v1'), /2\.0\.1/)
})

test('设置合并：设置页保存页面与字体，不覆盖并发写入的校对和模板', () => {
    const localStorage = createStorage()
    const windowA = loadSettings(localStorage)
    const windowB = loadSettings(localStorage)
    const stale = JSON.parse(JSON.stringify(windowA.get()))
    const activeTemplateId = windowA.getActiveTemplateId()

    windowB.createTemplate('方案')
    windowB.switchTemplate(activeTemplateId)
    const b = windowB.get()
    b.proofread.applyMode = 'comment'
    b.proofread.ai.providers = [{ id: 'local', name: '本地' }]
    b.general.speakRate = 1.6
    windowB.save(b)

    stale.page.top = 30
    stale.fonts.body.name = '方正仿宋'
    stale.general.latinFont = '仿宋'
    windowA.patch({
        page: stale.page,
        fonts: stale.fonts,
        general: { latinFont: stale.general.latinFont, numberFont: stale.general.numberFont }
    })

    const merged = windowA.get()
    assert.equal(merged.page.top, 30)
    assert.equal(merged.fonts.body.name, '方正仿宋')
    assert.equal(merged.general.latinFont, '仿宋')
    assert.equal(merged.proofread.applyMode, 'comment')
    assert.deepEqual(JSON.parse(JSON.stringify(merged.proofread.ai.providers)), [{ id: 'local', name: '本地' }])
    assert.equal(merged.general.speakRate, 1.6)
    assert.equal(merged.templates.length, 2)
    assert.equal(merged.activeTemplateId, activeTemplateId)
    assert.equal(merged.templates[0].page.top, 30)
    assert.equal(merged.templates[0].fonts.body.name, '方正仿宋')
    assert.equal(merged.templates[0].latinFont, '仿宋')
})

test('设置合并：常规页保存只写自身字段，保留并发字体与校对设置', () => {
    const localStorage = createStorage()
    const windowA = loadSettings(localStorage)
    const windowB = loadSettings(localStorage)

    windowB.patch({
        general: { latinFont: '楷体', numberFont: '楷体' },
        proofread: { applyMode: 'comment' }
    })
    windowA.patch({
        general: {
            speakRate: 1.5,
            speakVoice: 'Microsoft Huihui',
            imageScale: 0.5,
            imageFormat: 'jpg',
            redHeaderNumber: false,
            autoCheckUpdate: false
        },
        rulesIncludeTables: true
    })

    const merged = windowA.get()
    assert.equal(merged.general.speakRate, 1.5)
    assert.equal(merged.general.speakVoice, 'Microsoft Huihui')
    assert.equal(merged.general.imageScale, 0.5)
    assert.equal(merged.general.imageFormat, 'jpg')
    assert.equal(merged.general.redHeaderNumber, false)
    assert.equal(merged.general.autoCheckUpdate, false)
    assert.equal(merged.general.latinFont, '楷体')
    assert.equal(merged.general.numberFont, '楷体')
    assert.equal(merged.proofread.applyMode, 'comment')
    assert.equal(merged.rulesIncludeTables, true)
    assert.equal(merged.templates[0].latinFont, '楷体')
    assert.equal(merged.templates[0].rulesIncludeTables, true)
})

test('设置合并：替换规则页保存只写规则，保留并发校对设置与模板', () => {
    const localStorage = createStorage()
    const windowA = loadSettings(localStorage)
    const windowB = loadSettings(localStorage)

    windowB.patch({ proofread: { whitelist: ['保留项'] } })
    windowB.createTemplate('方案')
    const templatesBefore = windowB.getTemplates()

    windowA.patch({ replaceRules: ['甲 => 乙'], replaceRulesMigrated: true })

    const merged = windowA.get()
    assert.deepEqual(JSON.parse(JSON.stringify(merged.replaceRules)), ['甲 => 乙'])
    assert.equal(merged.replaceRulesMigrated, true)
    assert.deepEqual(JSON.parse(JSON.stringify(merged.proofread.whitelist)), ['保留项'])
    assert.equal(merged.templates.length, 2)
    assert.deepEqual(JSON.parse(JSON.stringify(windowA.getTemplates())), JSON.parse(JSON.stringify(templatesBefore)))
})

test('设置合并：patch 切换当前模板后按新模板回填顶层字段', () => {
    const localStorage = createStorage()
    const windowA = loadSettings(localStorage)
    const firstId = windowA.getActiveTemplateId()
    const created = windowA.createTemplate('方案')
    windowA.patch({ page: { top: 25 } })

    windowA.patch({ activeTemplateId: firstId })

    assert.equal(windowA.get().activeTemplateId, firstId)
    assert.equal(windowA.get().page.top, 37)
    assert.equal(windowA.getTemplates().length, 2)
    assert.equal(created.name, '方案')
    const templates = windowA.get().templates
    assert.equal(templates[1].page.top, 25)
})
