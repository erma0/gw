const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function loadApi(storage) {
    const sandbox = createSandbox({
        Application: {
            ActiveDocument: { FullName: 'C:/tmp/task.docx' },
            Caption: '',
            ShowDialog() { }
        },
        document: { location: { toString() { return 'file:///tmp/index.html' } } },
        wps: { PluginStorage: storage },
        setTimeout(fn, ms) {
            const timer = setTimeout(fn, ms)
            if (timer && typeof timer.unref === 'function') timer.unref()
            return timer
        },
        clearTimeout: clearTimeout
    })
    loadScript(sandbox, 'js/api.js')
    return sandbox
}

function collectingStorage() {
    const writes = []
    return {
        writes: writes,
        getItem() { return null },
        setItem(key, value) { writes.push(JSON.parse(value)) },
        removeItem() { }
    }
}

test('批量任务：describe 把跳过映射成终态与文案', async () => {
    const storage = collectingStorage()
    const sandbox = loadApi(storage)

    await sandbox.GwApi.runTask({
        title: '一键排版',
        total: 9,
        delay: 60000,
        modal: false,
        work: async function () { return { skipped: true } },
        describe: function (result) {
            return result.skipped
                ? { state: 'skipped', text: '文档已是目标格式，未写回' }
                : { state: 'done' }
        }
    })

    const job = storage.writes[storage.writes.length - 1]
    assert.equal(job.state, 'skipped')
    assert.equal(job.text, '文档已是目标格式，未写回')
})

test('批量任务：describe 映射中止，未提供时默认完成', async () => {
    const storage = collectingStorage()
    const sandbox = loadApi(storage)

    await sandbox.GwApi.runTask({
        title: '一键排版',
        total: 3,
        delay: 60000,
        modal: false,
        work: async function () { return { aborted: true } },
        describe: function (result) {
            return result.aborted
                ? { state: 'aborted', text: '排版已中止：文档内容发生变化' }
                : { state: 'done' }
        }
    })
    let job = storage.writes[storage.writes.length - 1]
    assert.equal(job.state, 'aborted')
    assert.equal(job.text, '排版已中止：文档内容发生变化')

    await sandbox.GwApi.runTask({
        title: '一键排版',
        total: 3,
        delay: 60000,
        modal: false,
        work: async function () { return { summary: '标题 1' } }
    })
    job = storage.writes[storage.writes.length - 1]
    assert.equal(job.state, 'done')
    assert.equal(job.summary, '标题 1')

    await sandbox.GwApi.runTask({
        title: '一键排版',
        total: 3,
        delay: 60000,
        modal: false,
        work: async function () {
            return {
                summary: '正文 3',
                warning: '自动编号可能未按篇重启',
                details: { total: 3, groups: [{ label: '正文', count: 3 }] }
            }
        }
    })
    job = storage.writes[storage.writes.length - 1]
    assert.equal(job.state, 'done')
    assert.equal(job.warning, '自动编号可能未按篇重启')
    assert.equal(job.details.total, 3)
    assert.equal(job.details.groups[0].label, '正文')
})

test('批量任务：用户取消时写入 cancelText 并返回 null', async () => {
    const writes = []
    const storage = {
        getItem(key) {
            return String(key).indexOf('gwFormatCancel') >= 0 ? '1' : null
        },
        setItem(key, value) { writes.push(JSON.parse(value)) },
        removeItem() { }
    }
    const sandbox = loadApi(storage)

    const result = await sandbox.GwApi.runTask({
        title: '一键排版',
        delay: 60000,
        modal: false,
        cancelText: '排版已取消',
        work: async function () { return {} }
    })

    assert.equal(result, null)
    const job = writes[writes.length - 1]
    assert.equal(job.state, 'cancelled')
    assert.equal(job.cancelText, '排版已取消')
})

test('批量任务：延迟进度窗改由独立定时器打开，完成或提前结束都不弹窗', async () => {
    let dialogs = 0
    let screenDuringDialog = null
    const app = {
        ActiveDocument: { FullName: 'C:/tmp/task.docx' },
        Caption: '',
        ScreenUpdating: false,
        ShowDialog() {
            dialogs += 1
            screenDuringDialog = app.ScreenUpdating
        }
    }
    const sandbox = createSandbox({
        Application: app,
        document: { location: { toString() { return 'file:///tmp/index.html' } } },
        wps: { PluginStorage: collectingStorage() },
        setTimeout(fn, ms) {
            const timer = setTimeout(fn, ms)
            if (timer && typeof timer.unref === 'function') timer.unref()
            return timer
        },
        clearTimeout: clearTimeout
    })
    loadScript(sandbox, 'js/api.js')

    const result = await sandbox.GwApi.runTask({
        title: '一键排版',
        delay: 25,
        modal: false,
        work: async function (ctx) {
            ctx.update(1, 2, '处理中')
            await new Promise(function (resolve) { setTimeout(resolve, 70) })
            return { summary: '完成' }
        }
    })
    assert.deepEqual(result, { summary: '完成' })
    assert.equal(dialogs, 1)
    assert.equal(screenDuringDialog, true, '打开进度窗时应临时恢复屏幕更新')
    assert.equal(app.ScreenUpdating, false, '打开进度窗后恢复调用方设置')
    const afterFinish = dialogs
    await new Promise(function (resolve) { setTimeout(resolve, 50) })
    assert.equal(dialogs, afterFinish, '任务完成后不能再补弹进度窗')

    app.ScreenUpdating = true
    await sandbox.GwApi.runTask({
        title: '一键排版',
        delay: 120,
        modal: false,
        work: async function () { return { summary: '很快完成' } }
    })
    await new Promise(function (resolve) { setTimeout(resolve, 160) })
    assert.equal(dialogs, 1, '延迟时间内完成的任务不应开窗')
})

test('批量任务：工作已返回结果时取消标记不再丢弃结果', async () => {
    const writes = []
    const storage = {
        getItem(key) {
            return String(key).indexOf('gwFormatCancel') >= 0 ? '1' : null
        },
        setItem(key, value) { writes.push(JSON.parse(value)) },
        removeItem() { }
    }
    const sandbox = loadApi(storage)

    const result = await sandbox.GwApi.runTask({
        title: '一键排版',
        delay: 60000,
        modal: false,
        cancelText: '排版已取消',
        work: async function () { return { summary: '正文 2' } },
        describe: function (value) {
            return value.aborted
                ? { state: 'aborted', text: '排版已中止：文档内容发生变化' }
                : { state: 'done' }
        }
    })

    assert.deepEqual(result, { summary: '正文 2' })
    const job = writes[writes.length - 1]
    assert.equal(job.state, 'done')
    assert.equal(job.summary, '正文 2')
})
