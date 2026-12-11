const test = require('node:test')
const assert = require('node:assert')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function loadInsert(options) {
    const opts = options || {}
    const selection = opts.selection || {
        text: '',
        moved: null,
        date: null,
        TypeText(value) { this.text += value },
        MoveLeft(unit, count) { this.moved = { unit: unit, count: count } },
        InsertDateTime(format, update) { this.date = { format: format, update: update } }
    }
    const app = opts.app === undefined ? {} : opts.app
    const fonts = []
    const sandbox = createSandbox({
        GwApi: {
            FONTS: { body: { name: '仿宋_GB2312', size: 16 } },
            getApp() { return app },
            getSelection() { return selection },
            withBulk(name, action) { return action() },
            setFont(font) { fonts.push(font) }
        }
    })
    loadScript(sandbox, 'js/commands/insert.js')
    return { sandbox: sandbox, selection: selection, fonts: fonts }
}

test('插入：六角括号插入后光标停在括号中间', () => {
    const loaded = loadInsert()
    loaded.sandbox.GwInsert.insertBracketPair()
    assert.equal(loaded.selection.text, '〔〕')
    assert.deepEqual(loaded.selection.moved, { unit: 1, count: 1 })
})

test('插入：选择框和特殊符号写入固定字符', () => {
    const loaded = loadInsert()
    loaded.sandbox.GwInsert.insertCheckbox()
    loaded.sandbox.GwInsert.insertNoteMark()
    assert.equal(loaded.selection.text, '□※')
})

test('插入：日期使用公文日期格式且不自动更新', () => {
    const loaded = loadInsert()
    loaded.sandbox.GwInsert.insertDate()
    assert.deepEqual(loaded.selection.date, { format: 'yyyy年M月d日', update: false })
    assert.equal(loaded.fonts.length, 1)
    assert.equal(loaded.fonts[0].name, '仿宋_GB2312')
})

test('插入：其他符号调用 WPS 原生 SymbolsDialog', () => {
    const calls = []
    const loaded = loadInsert({
        app: {
            CommandBars: {
                ExecuteMso(id) { calls.push(id) }
            }
        }
    })
    loaded.sandbox.GwInsert.openSymbolsDialog()
    assert.deepEqual(calls, ['SymbolsDialog'])
})

test('插入：不支持 CommandBars 时给出明确错误', () => {
    const loaded = loadInsert({ app: {} })
    assert.throws(
        function () { loaded.sandbox.GwInsert.openSymbolsDialog() },
        /当前 WPS 不支持打开符号对话框/
    )
})
