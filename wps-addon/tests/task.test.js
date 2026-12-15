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
