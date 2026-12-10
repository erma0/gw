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
