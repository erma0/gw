const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

const KEY = 'xkl-gw-settings-v1'

function loadSettings(initial) {
    const data = new Map()
    if (initial) data.set(KEY, JSON.stringify(initial))
    const localStorage = {
        getItem(key) { return data.has(key) ? data.get(key) : null },
        setItem(key, value) { data.set(key, String(value)) },
        removeItem(key) { data.delete(key) }
    }
    const sandbox = createSandbox({ localStorage: localStorage })
    loadScript(sandbox, 'js/settings.js')
    return sandbox.GwSettings
}

test('替换规则：新安装默认包含内置 4 条', () => {
    const settings = loadSettings(null)
    const rules = settings.get().replaceRules
    assert.equal(rules.length, 4)
    assert.deepEqual(rules, settings.BUILTIN_REPLACE_RULES)
})

test('替换规则迁移：旧内置开关打开时并入内置 4 条并保留自定义', () => {
    const settings = loadSettings({
        replaceRules: ['公司 => 单位'],
        replaceBuiltinEnabled: true
    })
    const rules = settings.get().replaceRules
    assert.equal(rules.length, 5)
    assert.deepEqual(rules.slice(0, 4), settings.BUILTIN_REPLACE_RULES)
    assert.equal(rules[4], '公司 => 单位')
    assert.equal(settings.get().replaceBuiltinEnabled, undefined)
})

test('替换规则迁移：旧内置开关关闭时只保留自定义', () => {
    const settings = loadSettings({
        replaceRules: ['公司 => 单位'],
        replaceBuiltinEnabled: false
    })
    const rules = settings.get().replaceRules
    assert.equal(rules.length, 1)
    assert.equal(rules[0], '公司 => 单位')
})

test('字体迁移：旧版 Arial 西文改回 Times New Roman', () => {
    const settings = loadSettings({
        version: 2,
        general: { latinFont: 'Arial', numberFont: 'Arial' }
    })
    assert.equal(settings.get().general.latinFont, 'Times New Roman')
    assert.equal(settings.get().general.numberFont, 'Times New Roman')
    assert.equal(settings.get().version, 3)
})

test('字体迁移：旧版空西文补默认值，自选字体保持不动', () => {
    const empty = loadSettings({ version: 2, general: { latinFont: '', numberFont: '' } })
    assert.equal(empty.get().general.latinFont, 'Times New Roman')
    assert.equal(empty.get().general.numberFont, 'Times New Roman')

    const custom = loadSettings({ version: 2, general: { latinFont: '仿宋', numberFont: '仿宋' } })
    assert.equal(custom.get().general.latinFont, '仿宋')
    assert.equal(custom.get().general.numberFont, '仿宋')
})

test('字体默认值：新安装西文和数字都是 Times New Roman', () => {
    const settings = loadSettings(null)
    assert.equal(settings.get().general.latinFont, 'Times New Roman')
    assert.equal(settings.get().general.numberFont, 'Times New Roman')
})

test('更新检查：默认开启，旧设置自动补默认值，显式关闭会保留', () => {
    assert.equal(loadSettings(null).get().general.autoCheckUpdate, true)
    assert.equal(loadSettings({ version: 3, general: { latinFont: '仿宋' } }).get().general.autoCheckUpdate, true)
    assert.equal(loadSettings({ version: 3, general: { autoCheckUpdate: false } }).get().general.autoCheckUpdate, false)
})

test('字体预设：按公文标准核对字体与字号', () => {
    const fonts = loadSettings(null).get().fonts
    const expected = {
        title: ['方正小标宋简体', 22],
        title1: ['黑体', 16],
        title2: ['楷体', 16],
        title3: ['仿宋', 16],
        title4: ['仿宋', 16],
        body: ['仿宋', 16],
        head: ['黑体', 16],
        name: ['楷体', 16],
        foot: ['仿宋', 14],
        pageNumber: ['宋体', 14]
    }
    Object.keys(expected).forEach(function (key) {
        assert.equal(fonts[key].name, expected[key][0], key + ' 字体')
        assert.equal(fonts[key].size, expected[key][1], key + ' 字号')
        assert.equal(fonts[key].bold, false, key + ' 不应默认加粗')
        assert.equal(fonts[key].italic, false, key + ' 不应默认斜体')
    })
})
