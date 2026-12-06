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

test('notify：首次提示打开无边框 toast 并写入当前文档 key', () => {
    const { sandbox, storage, dialogs, app } = createNotifySandbox()
    const key = sandbox.GwApi.getDocKey()

    sandbox.GwApi.notify('已生成 PDF：D:/out/a.pdf')

    assert.equal(dialogs.length, 1)
    assert.match(dialogs[0].url, /toast\.html\?key=/)
    assert.equal(dialogs[0].modal, false)
    assert.equal(dialogs[0].hasCaption, false)
    assert.match(JSON.parse(storage.getItem('gwToast:' + key)).text, /已生成 PDF/)
    assert.equal(app.StatusBar, undefined)
})

test('notify：toast 存活时只更新内容，不重复开窗', () => {
    const { sandbox, storage, dialogs } = createNotifySandbox()
    const key = sandbox.GwApi.getDocKey()
    storage.setItem('gwToastOpen:' + key, '1')
    storage.setItem('gwToastSeen:' + key, String(Date.now()))

    sandbox.GwApi.notify('第二条提示')

    assert.equal(dialogs.length, 0)
    assert.match(JSON.parse(storage.getItem('gwToast:' + key)).text, /第二条提示/)
})

test('notify：toast 心跳超时后重新开窗', () => {
    const { sandbox, storage, dialogs } = createNotifySandbox()
    const key = sandbox.GwApi.getDocKey()
    storage.setItem('gwToastOpen:' + key, '1')
    storage.setItem('gwToastSeen:' + key, String(Date.now() - 5000))

    sandbox.GwApi.notify('重新打开')

    assert.equal(dialogs.length, 1)
})

test('notify：对话框页面无法直达宿主时写入待处理提示', () => {
    const { sandbox, storage, dialogs } = createNotifySandbox({ main: false })
    const key = sandbox.GwApi.getDocKey()

    sandbox.GwApi.notify('已设置打开密码')

    assert.equal(dialogs.length, 0)
    assert.match(JSON.parse(storage.getItem('gwPendingNotice:' + key)).text, /已设置打开密码/)
    assert.equal(JSON.parse(storage.getItem('gwPendingNotice:' + key)).duration, 2200)
})

test('notify：对话框页面优先直接调用宿主', () => {
    const calls = []
    const host = {
        GW_MAIN_PAGE: true,
        GwApi: { notify: function (text, ms) { calls.push({ text, ms }) } }
    }
    const { sandbox, storage, dialogs } = createNotifySandbox({ main: false, opener: host })

    sandbox.GwApi.notify('已设置打开密码')

    assert.equal(dialogs.length, 0)
    assert.equal(calls.length, 1)
    assert.match(calls[0].text, /已设置打开密码/)
    assert.equal(storage.getItem('gwPendingNotice:' + sandbox.GwApi.getDocKey()), null)
})

test('notify：宿主在对话框关闭后补发待处理提示', () => {
    const { sandbox, storage, dialogs } = createNotifySandbox()
    const key = sandbox.GwApi.getDocKey()
    storage.setItem('gwPendingNotice:' + key, JSON.stringify({
        text: '已设置打开密码，保存文档后生效',
        expire: Date.now() + 5000
    }))

    sandbox.GwApi.flushPendingNotices()

    assert.equal(dialogs.length, 1)
    assert.match(dialogs[0].url, /toast\.html\?key=/)
    assert.equal(storage.getItem('gwPendingNotice:' + key), null)
    assert.match(JSON.parse(storage.getItem('gwToast:' + key)).text, /已设置打开密码/)
})

test('notify：对话框仍活跃时暂不补发待处理提示', () => {
    const { sandbox, storage, dialogs } = createNotifySandbox()
    const key = sandbox.GwApi.getDocKey()
    storage.setItem('gwDialogActive:' + key, String(Date.now()))
    storage.setItem('gwPendingNotice:' + key, JSON.stringify({
        text: '稍后显示',
        expire: Date.now() + 5000
    }))

    sandbox.GwApi.flushPendingNotices()

    assert.equal(dialogs.length, 0)
    assert.ok(storage.getItem('gwPendingNotice:' + key))
})
