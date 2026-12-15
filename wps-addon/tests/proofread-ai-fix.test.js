const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function loadProof() {
    const sandbox = createSandbox()
    loadScript(sandbox, 'js/data/proof-words.js')
    loadScript(sandbox, 'js/proofread.js')
    return sandbox.GwProof
}

function loadAi() {
    const sandbox = createSandbox({
        fetch() { throw new Error('测试必须注入 transport') },
        AbortController: global.AbortController,
        setTimeout: setTimeout,
        clearTimeout: clearTimeout,
        setInterval: setInterval,
        clearInterval: clearInterval
    })
    loadScript(sandbox, 'js/ai.js')
    return sandbox.GwAi
}

function chatProvider(ai) {
    return ai.normalizeProvider({
        id: 'deepseek',
        protocol: 'openai-chat',
        baseUrl: 'https://api.deepseek.com/v1/',
        model: 'deepseek-chat',
        apiKey: 'key-1'
    })
}

function paragraphBounds(text, para) {
    let index = 0
    let start = 0
    for (let i = 0; i < text.length; i++) {
        if (text.charAt(i) === '\r') {
            index++
            if (index === para) return { start: start, end: i + 1 }
            start = i + 1
        }
    }
    return null
}

// 用 \r 作为段落标记模拟整篇文档；Range.Text 读写都落在同一份文本上，偏移随增删自动移动
function createFakeDoc(paragraphs) {
    const doc = {
        text: paragraphs.join('\r') + '\r',
        ProtectionType: -1,
        ReadOnly: false,
        TrackRevisions: false,
        replace(start, end, value) {
            doc.text = doc.text.slice(0, start) + value + doc.text.slice(end)
        },
        Range(start, end) {
            const range = {
                _start: start == null ? 0 : start,
                _end: end == null ? doc.text.length : end,
                get Start() { return this._start },
                set Start(value) { this._start = value },
                get End() { return this._end },
                set End(value) { this._end = value },
                get Text() { return doc.text.slice(this._start, this._end) },
                set Text(value) {
                    const text = String(value)
                    doc.replace(this._start, this._end, text)
                    this._end = this._start + text.length
                },
                InlineShapes: { Count: 0 },
                Fields: { Count: 0 },
                Select() { }
            }
            range.Find = {
                ClearFormatting() { },
                Execute(searchText) {
                    const index = doc.text.indexOf(searchText, range._start)
                    if (index < 0 || index + searchText.length > range._end) return false
                    range._start = index
                    range._end = index + searchText.length
                    return true
                }
            }
            return range
        }
    }
    doc.Paragraphs = {
        get Count() {
            let count = 0
            for (let i = 0; i < doc.text.length; i++) if (doc.text.charAt(i) === '\r') count++
            return count
        },
        Item(value) {
            const bounds = paragraphBounds(doc.text, value)
            if (!bounds) return null
            return { Range: doc.Range(bounds.start, bounds.end) }
        }
    }
    doc.Comments = {
        items: [],
        get Count() { return this.items.length },
        Add(range, body) {
            const item = {
                Index: this.items.length + 1,
                Range: { Text: body },
                Scope: { Start: range.Start },
                Delete() { }
            }
            this.items.push(item)
            return item
        },
        Item(index) { return this.items[index - 1] || null }
    }
    return doc
}

function loadCommands(doc) {
    const sandbox = createSandbox({
        GwApi: {
            getDocument() { return doc },
            withBulk(name, fn) { fn() },
            withUndo(name, fn) { fn() },
            notify() { }
        },
        AbortController: global.AbortController,
        setTimeout: setTimeout,
        clearTimeout: clearTimeout
    })
    loadScript(sandbox, 'js/data/proof-words.js')
    loadScript(sandbox, 'js/proofread.js')
    loadScript(sandbox, 'js/ai.js')
    loadScript(sandbox, 'js/commands/proofread.js')
    return { sandbox: sandbox, proof: sandbox.GwProof, ai: sandbox.GwAi, commands: sandbox.GwProofread }
}

function textParagraph(proof, para, text) {
    return { para: para, text: text, hash: proof.hashText(text), flags: {} }
}

function scan(proof, text, config) {
    return proof.scanParagraphText(text, textParagraph(proof, 1, text), config)
}

test('标点：中文破折号规则不误报英文，也不吞掉相邻破折号', () => {
    const proof = loadProof()
    const config = { typo: false, format: false, punct: true }

    assert.equal(scan(proof, 'A -- B', config).length, 0)
    assert.equal(scan(proof, 'A--B', config).length, 0)

    const single = scan(proof, '甲--乙', config).filter(i => i.ruleId === 'punct.dash')
    assert.equal(single.length, 1)
    assert.equal(single[0].start, 1)
    assert.equal(single[0].end, 3)
    assert.equal(single[0].original, '--')
    assert.equal(single[0].suggestion, '——')

    const triple = scan(proof, '甲--乙--丙', config).filter(i => i.ruleId === 'punct.dash')
    assert.equal(triple.length, 2)
    assert.equal(triple[0].start, 1)
    assert.equal(triple[1].start, 4)
    assert.ok(triple.every(i => i.suggestion === '——' && i.original === '--'))
})

test('格式：发文字号用真实匹配切片，并约束前缀边界', () => {
    const proof = loadProof()
    const config = { typo: false, punct: false, format: true }

    const normal = scan(proof, '国发[2024]1号', config).filter(i => i.ruleId === 'format.doc-number-bracket')
    assert.equal(normal.length, 1)
    assert.equal(normal[0].original, '[2024]')
    assert.equal(normal[0].suggestion, '〔2024〕')
    assert.equal(normal[0].start, 2)
    assert.equal(normal[0].end, 8)

    const mixed = scan(proof, '国发[2024】1号', config).filter(i => i.ruleId === 'format.doc-number-bracket')
    assert.equal(mixed.length, 1)
    assert.equal(mixed[0].original, '[2024】')
    assert.equal(mixed[0].suggestion, '〔2024〕')
    assert.equal(mixed[0].end - mixed[0].start, 6)

    assert.equal(scan(proof, 'Version[2024]1号', config).filter(i => i.ruleId === 'format.doc-number-bracket').length, 0)
    assert.equal(scan(proof, 'A国发[2024]1号', config).filter(i => i.ruleId === 'format.doc-number-bracket').length, 0)
})

test('AI 定位：整段建议（含 / 与换行）可应用并撤回，不破坏其他段落', () => {
    const doc = createFakeDoc(['测试', '下一段'])
    const loaded = loadCommands(doc)
    const proof = loaded.proof
    const commands = loaded.commands

    const built = proof.buildAiIssues([textParagraph(proof, 1, '测试')], JSON.stringify({
        items: [{ id: 'p1', fixed: '测/试', reason: '加斜杠' }]
    }), {})
    assert.equal(built.error, null)
    assert.equal(built.issues.length, 1)
    const slashIssue = built.issues[0]
    assert.equal(slashIssue.wholeParagraph, true)

    const located = commands.locateIssue(doc, slashIssue)
    assert.ok(located)
    assert.equal(located.whole, true)
    assert.equal(located.range.Text, '测试')

    const summary = commands.applyIssues([slashIssue], { mode: 'direct' })
    assert.equal(summary.applied.length, 1)
    assert.equal(summary.failed.length, 0)
    assert.equal(doc.text, '测/试\r下一段\r')
    assert.equal(slashIssue.status, 'applied')
    assert.equal(slashIssue.afterText, '测/试')
    assert.equal(slashIssue.afterStart, 0)
    assert.equal(slashIssue.afterEnd, 3)

    commands.undoIssue(slashIssue, [slashIssue])
    assert.equal(doc.text, '测试\r下一段\r')
    assert.equal(slashIssue.status, 'open')
    assert.equal(slashIssue.afterText, '')

    // 建议含换行：写回用段内换行 \v，段数不变，归一化后仍是 \n
    const newlineDoc = createFakeDoc(['甲乙', '下一段'])
    const newlineLoaded = loadCommands(newlineDoc)
    const newlineBuilt = newlineLoaded.proof.buildAiIssues([textParagraph(newlineLoaded.proof, 1, '甲乙')], JSON.stringify({
        items: [{ id: 'p1', fixed: '甲\n乙', reason: '换行' }]
    }), {})
    assert.equal(newlineBuilt.issues.length, 1)
    const newlineIssue = newlineBuilt.issues[0]
    assert.equal(newlineIssue.wholeParagraph, true)
    assert.equal(newlineIssue.suggestion, '甲\n乙')

    const newlineSummary = newlineLoaded.commands.applyIssues([newlineIssue], { mode: 'direct' })
    assert.equal(newlineSummary.applied.length, 1)
    assert.equal(newlineDoc.text, '甲\v乙\r下一段\r')
    assert.equal(newlineDoc.Paragraphs.Count, 2)
    assert.equal(newlineIssue.afterText, '甲\n乙')

    newlineLoaded.commands.undoIssue(newlineIssue, [newlineIssue])
    assert.equal(newlineDoc.text, '甲乙\r下一段\r')
    assert.equal(newlineDoc.Paragraphs.Count, 2)
})

test('AI 定位：纯插入建议按零长区间定位、应用并撤回', () => {
    const doc = createFakeDoc(['这是测试'])
    const loaded = loadCommands(doc)
    const proof = loaded.proof
    const commands = loaded.commands

    const built = proof.buildAiIssues([textParagraph(proof, 1, '这是测试')], JSON.stringify({
        items: [{ id: '1', fixed: '这是重要测试', reason: '补词' }]
    }), {})
    assert.equal(built.error, null)
    assert.equal(built.issues.length, 1)
    const issue = built.issues[0]
    assert.equal(issue.original, '')
    assert.equal(issue.suggestion, '重要')
    assert.equal(issue.start, 2)
    assert.equal(issue.end, 2)
    assert.equal(issue.ctxBefore, '这是')
    assert.equal(issue.ctxAfter, '测试')

    const located = commands.locateIssue(doc, issue)
    assert.ok(located)
    assert.equal(located.start, 2)
    assert.equal(located.end, 2)
    assert.equal(located.whole, false)

    const summary = commands.applyIssues([issue], { mode: 'direct' })
    assert.equal(summary.applied.length, 1)
    assert.equal(doc.text, '这是重要测试\r')
    assert.equal(issue.status, 'applied')
    assert.equal(issue.afterText, '这是重要测试')
    assert.equal(issue.afterStart, 2)
    assert.equal(issue.afterEnd, 4)

    commands.undoIssue(issue, [issue])
    assert.equal(doc.text, '这是测试\r')
    assert.equal(issue.status, 'open')
})

test('应用与撤回：只平移变更点之后的同段区间，落点按实际定位记录', () => {
    const doc = createFakeDoc(['前甲乙后'])
    const loaded = loadCommands(doc)
    const proof = loaded.proof
    const commands = loaded.commands

    const hash = proof.hashText('前甲乙后')
    const makeIssue = function (id, start, end, original, suggestion) {
        return {
            id: id,
            key: id,
            para: 1,
            paraHash: hash,
            start: start,
            end: end,
            original: original,
            suggestion: suggestion,
            ctxBefore: '',
            ctxAfter: '',
            occurrence: 0,
            status: 'open',
            source: 'base',
            ruleId: 'typo.test',
            type: 'typo'
        }
    }
    const main = Object.assign(makeIssue('main', 1, 3, '甲乙', '甲乙戊'), { ctxBefore: '前', ctxAfter: '后' })
    const before = makeIssue('before', 0, 1, '前', '前前')
    const after = makeIssue('after', 4, 5, '后', '后后')
    const issues = [main, before, after]

    commands.applySingle(main, { issues: issues, mode: 'direct' })
    assert.equal(doc.text, '前甲乙戊后\r')
    assert.equal(main.status, 'applied')
    assert.equal(main.afterStart, 1)
    assert.equal(main.afterEnd, 4)
    assert.equal(before.start, 0)
    assert.equal(before.end, 1)
    assert.equal(after.start, 5)
    assert.equal(after.end, 6)
    assert.equal(after.paraHash, proof.hashText('前甲乙戊后'))

    // 段落内容已变化、偏移失效时，落点按实际搜索位置记录，而不是旧 issue.start
    const doc2 = createFakeDoc(['XX甲乙'])
    const loaded2 = loadCommands(doc2)
    const stale = makeIssue('stale', 1, 3, '甲乙', '甲乙丙')
    stale.paraHash = loaded2.proof.hashText('旧文本')
    loaded2.commands.applySingle(stale, { issues: [stale], mode: 'direct' })
    assert.equal(doc2.text, 'XX甲乙丙\r')
    assert.equal(stale.afterStart, 2)
    assert.equal(stale.afterEnd, 5)
})

test('reconcile：applied 归档随段落增删重映射，找不到新段号时丢弃', () => {
    const proof = loadProof()
    const p1 = { para: 1, text: '甲', hash: proof.hashText('甲'), flags: {} }
    const p2 = { para: 2, text: '乙', hash: proof.hashText('乙'), flags: {} }
    const applied = {
        id: 'applied-2',
        key: 'applied-2',
        para: 2,
        paraHash: p2.hash,
        status: 'applied',
        source: 'base',
        ruleId: 'typo.test',
        original: '乙',
        suggestion: '乙乙',
        start: 0,
        end: 1,
        ctxBefore: '',
        ctxAfter: '',
        occurrence: 0
    }
    const moved = [
        { para: 1, text: '甲', hash: proof.hashText('甲'), flags: {} },
        { para: 2, text: '新', hash: proof.hashText('新'), flags: {} },
        { para: 3, text: '乙', hash: proof.hashText('乙'), flags: {} }
    ]
    const result = proof.reconcile({ paragraphs: [p1, p2], issues: [applied] }, moved, { typo: false, punct: false, format: false }, {})
    const found = result.issues.filter(i => i.id === 'applied-2')
    assert.equal(found.length, 1)
    assert.equal(found[0].para, 3)
    assert.equal(found[0].status, 'applied')

    const deleted = [
        { para: 1, text: '甲', hash: proof.hashText('甲'), flags: {} },
        { para: 2, text: '新', hash: proof.hashText('新'), flags: {} }
    ]
    const dropped = proof.reconcile({ paragraphs: [p1, p2], issues: [applied] }, deleted, { typo: false, punct: false, format: false }, {})
    assert.equal(dropped.issues.filter(i => i.id === 'applied-2').length, 0)
})

test('AI 截断：放大 max_tokens 重试后成功；id 兼容 p12 与 12', async () => {
    const doc = createFakeDoc(['这是测试'])
    const loaded = loadCommands(doc)
    const proof = loaded.proof
    const ai = loaded.ai

    const calls = []
    ai.chat = async function (provider, settings, options) {
        calls.push(options)
        if (calls.length === 1) return { text: '', finish: 'length', usage: { input: 0, output: 0 } }
        return {
            text: JSON.stringify({ items: [{ id: 'p1', fixed: '这是重要测试', reason: '补词' }] }),
            finish: 'stop',
            usage: { input: 0, output: 0 }
        }
    }
    const provider = chatProvider(ai)
    const result = await loaded.commands.runAi([textParagraph(proof, 1, '这是测试')], {
        mode: 'proofread',
        aiSettings: { batchChars: 1500, maxTokens: 2000 },
        provider: provider
    })
    assert.equal(calls.length, 2)
    assert.equal(calls[1].maxTokens, 4000)
    assert.ok(calls[0].messages[0].content.indexOf('p1: 这是测试') >= 0)
    assert.equal(result.errors.length, 0)
    assert.equal(result.batches.length, 1)
    assert.equal(result.batches[0].error, null)
    assert.equal(result.batches[0].issues.length, 1)
    assert.equal(result.batches[0].issues[0].original, '')
    assert.equal(result.batches[0].issues[0].suggestion, '重要')
    assert.equal(result.batches[0].fixed.p1, '这是重要测试')
    assert.equal(result.batches[0].fixed['1'], '这是重要测试')
})

test('AI 截断：无法再放大时拆批；单段仍截断给出明确错误', async () => {
    const doc = createFakeDoc(['甲', '乙'])
    const loaded = loadCommands(doc)
    const proof = loaded.proof
    const ai = loaded.ai

    const fixedById = { p1: '甲改', p2: '乙改' }
    const calls = []
    ai.chat = async function (provider, settings, options) {
        calls.push(options)
        if (calls.length === 1) return { text: '', finish: 'length', usage: { input: 0, output: 0 } }
        const content = options.messages[0].content
        const ids = []
        const lines = content.split('\n')
        for (let i = 0; i < lines.length; i++) {
            const match = /^(p\d+):/.exec(lines[i])
            if (match) ids.push(match[1])
        }
        const items = ids.map(id => ({ id: id, fixed: fixedById[id], reason: '改' }))
        return { text: JSON.stringify({ items: items }), finish: 'stop', usage: { input: 0, output: 0 } }
    }
    const provider = chatProvider(ai)
    const result = await loaded.commands.runAi([
        textParagraph(proof, 1, '甲'),
        textParagraph(proof, 2, '乙')
    ], {
        mode: 'proofread',
        aiSettings: { batchChars: 1500, maxTokens: 8192 },
        provider: provider
    })
    assert.equal(calls.length, 3)
    assert.equal(result.batches.length, 2)
    assert.equal(result.batches[0].paragraphs.length, 1)
    assert.equal(result.batches[1].paragraphs.length, 1)
    assert.ok(result.batches.every(b => b.error === null && b.issues.length === 1))
    assert.equal(result.batches[0].fixed.p1, '甲改')
    assert.equal(result.batches[0].fixed['1'], '甲改')
    assert.equal(result.batches[1].fixed.p2, '乙改')
    assert.equal(result.batches[1].fixed['2'], '乙改')

    const singleDoc = createFakeDoc(['甲'])
    const singleLoaded = loadCommands(singleDoc)
    const singleAi = singleLoaded.ai
    singleAi.chat = async function () {
        return { text: '', finish: 'max_output_tokens', usage: { input: 0, output: 0 } }
    }
    const singleResult = await singleLoaded.commands.runAi([textParagraph(singleLoaded.proof, 1, '甲')], {
        mode: 'proofread',
        aiSettings: { batchChars: 1500, maxTokens: 8192 },
        provider: chatProvider(singleAi)
    })
    assert.equal(singleResult.requestCount, 1)
    assert.equal(singleResult.errors.length, 1)
    assert.equal(singleResult.errors[0].kind, 'truncated')
    assert.equal(singleResult.batches.length, 1)
    assert.equal(singleResult.batches[0].error.kind, 'truncated')
})

test('AI 请求：body 读取期间超时归类为 timeout', async () => {
    const ai = loadAi()
    const provider = chatProvider(ai)
    ai.setTransport(function (url, init) {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return new Promise(function (resolve, reject) {
                    const fail = function () {
                        reject(Object.assign(new Error('aborted'), { name: 'AbortError' }))
                    }
                    if (init.signal.aborted) fail()
                    else init.signal.addEventListener('abort', fail)
                })
            }
        })
    })
    await assert.rejects(ai.chat(provider, { timeoutMs: 20, retries: 0 }, {
        messages: [{ role: 'user', content: 'ping' }]
    }), function (err) {
        assert.equal(err.kind, 'timeout')
        assert.match(err.message, /超时/)
        return true
    })
})

test('AI 请求：body 读取期间取消归类为 canceled，读取异常归类为 network', async () => {
    const ai = loadAi()
    const provider = chatProvider(ai)
    ai.setTransport(function (url, init) {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return new Promise(function (resolve, reject) {
                    const fail = function () {
                        reject(Object.assign(new Error('aborted'), { name: 'AbortError' }))
                    }
                    if (init.signal.aborted) fail()
                    else init.signal.addEventListener('abort', fail)
                })
            }
        })
    })
    const controller = new AbortController()
    setTimeout(function () { controller.abort() }, 10)
    await assert.rejects(ai.chat(provider, { timeoutMs: 5000, retries: 0 }, {
        messages: [{ role: 'user', content: 'ping' }],
        signal: controller.signal
    }), function (err) {
        assert.equal(err.kind, 'canceled')
        assert.equal(err.message, '已取消请求。')
        return true
    })

    const ai2 = loadAi()
    ai2.setTransport(function () {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() { return Promise.reject(new Error('socket hang up')) }
        })
    })
    await assert.rejects(ai2.chat(chatProvider(ai2), { timeoutMs: 1000, retries: 0 }, {
        messages: [{ role: 'user', content: 'ping' }]
    }), function (err) {
        assert.equal(err.kind, 'network')
        return true
    })
})

test('AI 请求：429 按 Retry-After 退避后重试', async () => {
    const ai = loadAi()
    const provider = chatProvider(ai)
    let count = 0
    const started = Date.now()
    ai.setTransport(function () {
        count++
        if (count === 1) {
            return Promise.resolve({
                status: 429,
                ok: false,
                headers: {
                    get(name) { return String(name).toLowerCase() === 'retry-after' ? '0.02' : null }
                },
                text() { return Promise.resolve(JSON.stringify({ error: { message: '慢点' } })) }
            })
        }
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return Promise.resolve(JSON.stringify({
                    choices: [{ message: { content: '好了' }, finish_reason: 'stop' }]
                }))
            }
        })
    })
    const result = await ai.chat(provider, { retries: 1, timeout: 1000, retryBaseMs: 1 }, {
        messages: [{ role: 'user', content: 'ping' }],
        expectText: true
    })
    assert.equal(count, 2)
    assert.equal(result.text, '好了')
    assert.ok(Date.now() - started >= 15)
})

test('AI 截断：finish 判定覆盖 chat length 与 Responses incomplete，默认 max_tokens 提高', async () => {
    const ai = loadAi()
    assert.equal(ai.isTruncatedFinish('length'), true)
    assert.equal(ai.isTruncatedFinish('max_tokens'), true)
    assert.equal(ai.isTruncatedFinish('max_output_tokens'), true)
    assert.equal(ai.isTruncatedFinish('incomplete'), true)
    assert.equal(ai.isTruncatedFinish('stop'), false)

    const provider = chatProvider(ai)
    ai.setTransport(function () {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return Promise.resolve(JSON.stringify({
                    choices: [{ message: { content: '' }, finish_reason: 'length' }]
                }))
            }
        })
    })
    const result = await ai.chat(provider, { timeoutMs: 1000 }, {
        messages: [{ role: 'user', content: 'ping' }],
        expectText: true
    })
    assert.equal(result.finish, 'length')
    assert.equal(result.text, '')

    const responsesProvider = ai.normalizeProvider({
        id: 'openai',
        protocol: 'openai-responses',
        baseUrl: 'https://api.openai.com/v1',
        model: 'gpt-5',
        apiKey: 'k'
    })
    ai.setTransport(function () {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return Promise.resolve(JSON.stringify({
                    status: 'incomplete',
                    incomplete_details: { reason: 'max_output_tokens' },
                    output: []
                }))
            }
        })
    })
    const incomplete = await ai.chat(responsesProvider, { timeoutMs: 1000 }, {
        messages: [{ role: 'user', content: 'ping' }],
        expectText: true
    })
    assert.equal(incomplete.finish, 'max_output_tokens')
    assert.equal(ai.isTruncatedFinish(incomplete.finish), true)

    const request = ai.buildRequest(provider, { batchChars: 1500 }, { messages: [{ role: 'user', content: 'ping' }] })
    assert.equal(request.body.max_tokens, 6000)
})
