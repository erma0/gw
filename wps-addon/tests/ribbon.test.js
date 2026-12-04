const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const { ROOT, createSandbox, loadScript } = require('./helpers/load-addon')

const RIBBON_XML = path.join(ROOT, 'ribbon.xml')

function readControls() {
    const xml = fs.readFileSync(RIBBON_XML, 'utf8')
    const controls = []
    const re = /<(button|menu|checkBox)\b([^>]*)>/g
    let match
    while ((match = re.exec(xml))) {
        const attrs = match[2]
        const id = /\bid="([^"]+)"/.exec(attrs)
        if (id) controls.push({ tag: match[1], id: id[1], attrs: attrs })
    }
    return { xml: xml, controls: controls }
}

function readSplitButtons(xml) {
    const items = []
    const re = /<splitButton\b([^>]*)>([\s\S]*?)<\/splitButton>/g
    let match
    while ((match = re.exec(xml))) {
        const id = /\bid="([^"]+)"/.exec(match[1])
        items.push({ id: id ? id[1] : '', attrs: match[1], body: match[2] })
    }
    return items
}

function topLevelControls(groupXml) {
    const flat = groupXml
        .replace(/<dialogBoxLauncher>[\s\S]*?<\/dialogBoxLauncher>/g, '')
        .replace(/<splitButton\b[^>]*>[\s\S]*?<\/splitButton>/g, function (split) {
            return split.match(/<splitButton\b[^>]*>/)[0]
        })
        .replace(/<menu\b[^>]*>[\s\S]*?<\/menu>/g, function (menu) {
            return menu.match(/<menu\b[^>]*>/)[0]
        })
    const items = []
    const re = /<(button|menu|checkBox|splitButton)\b([^>]*)>/g
    let match
    while ((match = re.exec(flat))) {
        items.push({ tag: match[1], attrs: match[2] })
    }
    return items
}

function loadRibbon() {
    const warnings = []
    const errors = []
    const sandbox = createSandbox({
        GwApi: {
            showError(err) { errors.push(err) },
            ribbon: null
        },
        console: {
            log() {},
            error() {},
            warn(message) { warnings.push(String(message)) }
        }
    })
    loadScript(sandbox, 'js/ribbon.js')
    return { sandbox: sandbox, warnings: warnings, errors: errors }
}

test('功能区：9 个分组、控件 id 唯一且全部已注册', () => {
    const { xml, controls } = readControls()

    assert.equal((xml.match(/<group\b/g) || []).length, 9)
    assert.equal((xml.match(/<dialogBoxLauncher>/g) || []).length, 0)
    assert.ok(controls.length > 100)

    const ids = controls.map(function (item) { return item.id })
    assert.equal(new Set(ids).size, ids.length, '存在重复控件 id')

    const { sandbox, warnings } = loadRibbon()
    controls.forEach(function (item) {
        if (item.tag === 'menu') return
        assert.match(item.attrs, /onAction="OnAction"/, item.id + ' 缺少 onAction')
        sandbox.OnAction({ Id: item.id })
    })
    assert.deepEqual(warnings, [], '有按钮未注册到 ACTIONS')

    sandbox.OnAction({ Id: 'btnNotExist' })
    assert.equal(warnings.length, 1, '未注册控件应输出警告')
})

test('功能区：标题按钮归组、页码只保留三个常用入口', () => {
    const { xml } = readControls()
    const heading = xml.match(/<group id="grpHeading"[\s\S]*?<\/group>/)[0]
    const pages = xml.match(/<group id="grpPageNumber"[\s\S]*?<\/group>/)[0]

    assert.match(heading, /id="btnTitleFormat"/)
    assert.match(heading, /id="btnBodyFormat"/)
    assert.match(heading, /id="mnuNumberTools"/)
    assert.equal((pages.match(/<button\b/g) || []).length, 3)
    assert.ok(!xml.includes('mnuPageMore'))
    assert.ok(!xml.includes('btnPageStart'))
    assert.ok(!xml.includes('btnPageHere'))
})

test('功能区：所有分组最多两行小按钮', () => {
    const { xml } = readControls()
    ;['grpFormat', 'grpHeading', 'grpText', 'grpInsert', 'grpObjects',
        'grpPageNumber', 'grpClean', 'grpExport', 'grpHelp'].forEach(function (id) {
        const group = xml.match(new RegExp('<group id="' + id + '"[\\s\\S]*?<\\/group>'))[0]
        const small = topLevelControls(group).filter(function (item) {
            return !/size="large"/.test(item.attrs)
        })
        assert.ok(small.length <= 2, id + ' 的小按钮超过两行')
    })
})

test('功能区：大按钮使用 splitButton，默认命令在图标上，更多操作在菜单', () => {
    const { controls } = readControls()
    const { xml } = readControls()
    const splitButtons = readSplitButtons(xml)
    const ids = splitButtons.map(function (item) { return item.id })

    assert.ok(splitButtons.length >= 10, 'splitButton 数量偏少')
    assert.equal(new Set(ids).size, ids.length, 'splitButton id 重复')
    splitButtons.forEach(function (item) {
        const defaultPart = item.body.split(/<menu\b/)[0]
        const menuPart = item.body.slice(item.body.indexOf('<menu'))
        assert.match(item.attrs, /size="large"/, item.id + ' 不是大按钮')
        assert.match(defaultPart, /<button\b/, item.id + ' 缺少默认按钮')
        assert.match(defaultPart, /onAction="OnAction"/, item.id + ' 默认按钮缺 onAction')
        assert.match(defaultPart, /getImage="GetImage"/, item.id + ' 默认按钮缺图标')
        assert.match(defaultPart, /screentip="[^"]+"/, item.id + ' 默认按钮缺 screentip')
        assert.match(defaultPart, /supertip="[^"]+"/, item.id + ' 默认按钮缺 supertip')
        const label = /label="([^"]+)"/.exec(defaultPart)
        assert.equal(Array.from(label[1]).length, 4, item.id + ' 默认按钮应为 4 字标签')
        assert.match(menuPart, /<(button|checkBox)\b/, item.id + ' 下拉菜单为空')
    })

    const controlIds = controls.map(function (item) { return item.id })
    ids.forEach(function (id) {
        const defaultButton = readSplitButtons(xml).find(function (item) { return item.id === id }).body
            .split(/<menu\b/)[0]
        const buttonId = /\bid="([^"]+)"/.exec(defaultButton)
        assert.ok(buttonId, id + ' 默认按钮缺 id')
        assert.ok(controlIds.includes(buttonId[1]), id + ' 默认按钮未登记')
    })
})

test('功能区：菜单标签保持 4 字', () => {
    const { controls } = readControls()
    controls.filter(function (item) { return item.tag === 'menu' }).forEach(function (item) {
        const label = /label="([^"]+)"/.exec(item.attrs)
        assert.equal(Array.from(label[1]).length, 4, item.id + ' 菜单标签应为 4 字')
    })
})

test('功能区：标题低频项收进样式编号菜单', () => {
    const { xml } = readControls()
    const heading = xml.match(/<group id="grpHeading"[\s\S]*?<\/group>/)[0]
    assert.match(heading, /<menu id="mnuHeadingMore"[^>]*>[\s\S]*id="btnDocStyles"[\s\S]*id="btnNumToText"[\s\S]*<\/menu>/)
})

test('功能区：六角括号移入插入组，符号菜单改为勾选式', () => {
    const { xml } = readControls()
    const text = xml.match(/<group id="grpText"[\s\S]*?<\/group>/)[0]
    const insert = xml.match(/<group id="grpInsert"[\s\S]*?<\/group>/)[0]

    assert.ok(!text.includes('id="btnBracket"'))
    assert.match(insert, /id="btnBracket"/)
    assert.equal((insert.match(/<checkBox\b/g) || []).length, 10)
    assert.match(insert, /id="btnInsertSymbols"/)
    assert.ok(!insert.includes('sym.ellipsis'))
    assert.ok(!insert.includes('sym.dash'))
})

test('功能区：所有控件都有悬浮提示', () => {
    const { controls } = readControls()
    controls.forEach(function (item) {
        assert.match(item.attrs, /screentip="[^"]+"/, item.id + ' 缺少 screentip')
        assert.match(item.attrs, /supertip="[^"]+"/, item.id + ' 缺少 supertip')
    })
})

test('功能区：清理菜单动作都指向已导出的 GwClean 方法', () => {
    const { controls } = readControls()
    const ids = controls
        .map(function (item) { return item.id })
        .filter(function (id) { return id.indexOf('clean.') === 0 })
    const calls = []
    const errors = []
    const sandbox = createSandbox({
        GwApi: {
            showError(err) { errors.push(err) },
            ribbon: null
        },
        GwClean: new Proxy({}, {
            get() {
                return function () { calls.push(true) }
            }
        }),
        console: { log() {}, error() {}, warn() {} }
    })
    loadScript(sandbox, 'js/ribbon.js')

    ids.forEach(function (id) { sandbox.OnAction({ Id: id }) })
    assert.equal(ids.length, 19)
    assert.equal(calls.length, ids.length)
    assert.deepEqual(errors, [])
})

test('功能区：每个 getImage 控件都有对应图标文件', () => {
    const { controls } = readControls()
    const { sandbox } = loadRibbon()
    const withImage = controls.filter(function (item) {
        return /getImage="GetImage"/.test(item.attrs)
    })

    assert.ok(withImage.length >= 80)
    withImage.forEach(function (item) {
        const relative = sandbox.GetImage({ Id: item.id })
        assert.ok(relative.startsWith('images/icons/'), item.id + ' 未映射图标')
        assert.ok(fs.existsSync(path.join(ROOT, relative)), item.id + ' 图标缺失：' + relative)
    })

    assert.equal(sandbox.GetImage({ Id: 'btnNotExist' }), '')
})
