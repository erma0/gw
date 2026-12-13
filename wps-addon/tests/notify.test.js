const test = require('node:test')
const assert = require('node:assert')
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

function createNotifySandbox(options) {
    const opts = options || {}
    const storage = createStorage()
    const dialogs = []
    const app = {
        Caption: '原标题',
        ActiveDocument: { FullName: 'D:/docs/测试.docx', Name: '测试.docx' },
        ShowDialog(url, title, width, height, modal, hasCaption) {
            dialogs.push({ url, title, width, height, modal, hasCaption })
        }
    }
    const sandbox = createSandbox({
        Application: app,
        wps: { PluginStorage: storage },
        GW_MAIN_PAGE: opts.main !== false,
        opener: opts.opener,
        document: { location: { toString() { return 'http://local/ui/index.html' } } },
        devicePixelRatio: 1,
        screen: { availWidth: 1920, availHeight: 1080 }
    })
    loadScript(sandbox, 'js/api.js')
    return { sandbox, storage, dialogs, app }
}

test('notify：只更新标题栏，不打开提示窗', () => {
    const { sandbox, dialogs, app } = createNotifySandbox()

    sandbox.GwApi.notify('已生成 PDF：D:/out/a.pdf')

    assert.equal(dialogs.length, 0)
    assert.equal(app.Caption, '已生成 PDF：D:/out/a.pdf')
})

test('notify：连续提示只覆盖标题栏文字', () => {
    const { sandbox, dialogs, app } = createNotifySandbox()

    sandbox.GwApi.notify('第一条提示')
    sandbox.GwApi.notifyQuick('第二条提示')

    assert.equal(dialogs.length, 0)
    assert.equal(app.Caption, '第二条提示')
})

test('notify：对话框页面无法直达宿主时写入待处理提示', () => {
    const { sandbox, storage, dialogs, app } = createNotifySandbox({ main: false })
    const key = sandbox.GwApi.getDocKey()

    sandbox.GwApi.notify('已设置打开密码')

    assert.equal(dialogs.length, 0)
    assert.equal(app.Caption, '原标题')
    assert.match(JSON.parse(storage.getItem('gwPendingNotice:' + key)).text, /已设置打开密码/)
    assert.equal(JSON.parse(storage.getItem('gwPendingNotice:' + key)).duration, 2200)
})

test('notify：对话框页面优先直接调用宿主', () => {
    const calls = []
    const host = {
        GW_MAIN_PAGE: true,
        GwApi: { notify: function (text, ms) { calls.push({ text, ms }) } }
    }
    const { sandbox, storage } = createNotifySandbox({ main: false, opener: host })

    sandbox.GwApi.notify('已设置打开密码')

    assert.equal(calls.length, 1)
    assert.match(calls[0].text, /已设置打开密码/)
    assert.equal(storage.getItem('gwPendingNotice:' + sandbox.GwApi.getDocKey()), null)
})

test('notify：宿主在对话框关闭后把待处理提示补到标题栏', () => {
    const { sandbox, storage, dialogs, app } = createNotifySandbox()
    const key = sandbox.GwApi.getDocKey()
    storage.setItem('gwPendingNotice:' + key, JSON.stringify({
        text: '已设置打开密码，保存文档后生效',
        expire: Date.now() + 5000
    }))

    sandbox.GwApi.flushPendingNotices()

    assert.equal(dialogs.length, 0)
    assert.equal(storage.getItem('gwPendingNotice:' + key), null)
    assert.equal(app.Caption, '已设置打开密码，保存文档后生效')
})

test('notify：对话框仍活跃时暂不补发待处理提示', () => {
    const { sandbox, storage, app } = createNotifySandbox()
    const key = sandbox.GwApi.getDocKey()
    storage.setItem('gwDialogActive:' + key, String(Date.now()))
    storage.setItem('gwPendingNotice:' + key, JSON.stringify({
        text: '稍后显示',
        expire: Date.now() + 5000
    }))

    sandbox.GwApi.flushPendingNotices()

    assert.equal(app.Caption, '原标题')
    assert.ok(storage.getItem('gwPendingNotice:' + key))
})

test('选区判定：整行、整列和单元格选择也算有选区', () => {
    const { sandbox } = createNotifySandbox()

    ;[2, 4, 5, 6].forEach(function (type) {
        assert.equal(sandbox.GwApi.hasSelection({ Type: type, Characters: { Count: 1 } }), true,
            'Type=' + type + ' 应视为有选区')
    })
    assert.equal(sandbox.GwApi.hasSelection({ Type: 1, Characters: { Count: 2 } }), false)
    assert.equal(sandbox.GwApi.hasSelection({ Type: 0 }), false)
})

test('打开链接：只放行 http(s)，拒绝本地路径和脚本协议', () => {
    const launched = []
    const { sandbox } = createNotifySandbox()
    sandbox.GwApi.getApp().OAAssist = {
        ShellExecute(url) { launched.push(url) }
    }

    assert.equal(sandbox.GwApi.openUrl('https://github.com/erma0/gw'), true)
    assert.equal(sandbox.GwApi.openUrl('file:///C:/Windows/System32/calc.exe'), false)
    assert.equal(sandbox.GwApi.openUrl('javascript:alert(1)'), false)
    assert.deepEqual(launched, ['https://github.com/erma0/gw'])
})
