const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function loadProof() {
    const sandbox = createSandbox()
    loadScript(sandbox, 'js/data/proof-words.js')
    loadScript(sandbox, 'js/proofread.js')
    return sandbox.GwProof
}

function textParagraph(para, text) {
    return { para: para, text: text, hash: loadProof().hashText(text), flags: {} }
}

function scan(proof, text, config) {
    return proof.scanParagraphText(text, textParagraph(1, text), config)
}

test('校对：错别字与重复标点按类型给出建议', () => {
    const proof = loadProof()
    const typo = scan(proof, '其它事项。', { base: { typo: true, punct: true, format: true, spacing: false } })
    assert.equal(typo.length, 1)
    assert.equal(typo[0].type, 'typo')
    assert.equal(typo[0].suggestion, '其他')

    const punct = scan(proof, '这是一句话。。', { base: { typo: true, punct: true, format: true, spacing: false } })
    assert.equal(punct.length, 1)
    assert.equal(punct[0].type, 'punct')
    assert.equal(punct[0].suggestion, '。')
})

test('校对：三连句号按省略号处理，不被重复标点抢走', () => {
    const proof = loadProof()
    const cfg = { base: { typo: true, punct: true, format: true, spacing: false } }
    const ell = scan(proof, '等等。。。', cfg)
    assert.equal(ell.length, 1)
    assert.equal(ell[0].ruleId, 'punct.ellipsis')
    assert.equal(ell[0].suggestion, '……')
    const dots = scan(proof, '等等。。', cfg)
    assert.equal(dots.length, 1)
    assert.equal(dots[0].ruleId, 'punct.repeat')
    assert.equal(dots[0].suggestion, '。')
})

test('校对：截止到/截止至 整体替换为 截至', () => {
    const proof = loadProof()
    const cfg = { base: { typo: true, punct: true, format: true, spacing: false } }
    const withDao = scan(proof, '截止到5月10日', cfg)
    assert.equal(withDao.length, 1)
    assert.equal(withDao[0].original, '截止到')
    assert.equal(withDao[0].suggestion, '截至')
    const withZhi = scan(proof, '截止至2024年', cfg)
    assert.equal(withZhi.length, 1)
    assert.equal(withZhi[0].original, '截止至')
    assert.equal(withZhi[0].suggestion, '截至')
    const plain = scan(proof, '截止2024年', cfg)
    assert.equal(plain.length, 1)
    assert.equal(plain[0].original, '截止')
    assert.equal(plain[0].suggestion, '截至')
})

test('校对：文字规范默认关闭，开启后才扫描', () => {
    const proof = loadProof()
    const off = scan(proof, '中文abc', { base: { typo: true, punct: true, format: true, spacing: false } })
    assert.equal(off.length, 0)
    const on = scan(proof, '中文abc', { base: { typo: true, punct: true, format: true, spacing: true } })
    assert.equal(on.length, 1)
    assert.equal(on[0].type, 'spacing')
})

test('校对：白名单与停用规则生效', () => {
    const proof = loadProof()
    const whitelist = scan(proof, '其它事项。', {
        base: { typo: true, punct: true, format: true, spacing: false },
        whitelist: ['其它']
    })
    assert.equal(whitelist.length, 0)
    const disabled = scan(proof, '其它事项。', {
        base: { typo: true, punct: true, format: true, spacing: false },
        disabledRules: ['typo.qita']
    })
    assert.equal(disabled.length, 0)
})

test('校对：AI 整段建议折叠同段基础项，取消后基础项恢复', () => {
    const proof = loadProof()
    const paragraph = textParagraph(1, '其它事项。')
    const base = scan(proof, paragraph.text, { base: { typo: true, punct: true, format: true, spacing: false } })
    const ai = {
        source: 'ai',
        type: 'ai',
        para: 1,
        paraHash: paragraph.hash,
        original: paragraph.text,
        suggestion: '其他事项。',
        status: 'open',
        wholeParagraph: true,
        id: 'ai:whole',
        key: 'ai:whole',
        folded: 0
    }
    const merged = proof.mergeIssues(base, [ai])
    const folded = merged.filter(function (issue) { return issue.foldedBy === 'ai:whole' })
    assert.equal(folded.length, base.length)
    assert.equal(merged.find(function (issue) { return issue.id === 'ai:whole' }).folded, base.length)

    const withoutAi = proof.mergeIssues(merged.filter(function (issue) { return issue.source !== 'ai' }), [])
    assert.equal(withoutAi.filter(function (issue) { return issue.foldedBy }).length, 0)
})

test('校对：解析 AI JSON 支持代码围栏并丢弃重复 id', () => {
    const proof = loadProof()
    const ok = proof.parseAiResponse('```json\n{"items":[{"id":"p1","fixed":"改好了","reason":"理由"},{"id":"p1","fixed":"重复"}]}\n```')
    assert.equal(ok.error, null)
    assert.equal(ok.items.length, 1)
    assert.equal(ok.items[0].fixed, '改好了')
    assert.equal(ok.dropped, 1)

    const bad = proof.parseAiResponse('不是 JSON')
    assert.ok(bad.error)
})

test('校对：AI 返回按段生成局部建议，改动过大时标记低置信', () => {
    const proof = loadProof()
    const paragraph = { para: 2, text: '本办法自发布之日起施行。', hash: proof.hashText('本办法自发布之日起施行。'), flags: {} }
    const built = proof.buildAiIssues([Object.assign({ batchId: 'p2' }, paragraph)], JSON.stringify({
        items: [{
            id: 'p2',
            fixed: '本办法自发布之日起施行。本办法由办公室负责解释，自发布之日起计算有效期，具体问题另行通知。',
            reason: '补充解释与有效期'
        }]
    }))
    assert.equal(built.error, null)
    assert.ok(built.issues.length > 0)
    assert.equal(built.issues[0].para, 2)
    assert.equal(built.issues[0].source, 'ai')
    assert.equal(built.issues[0].confidence, 'low')
})

test('校对：增量重算保留未变段落，dirty 段落的 AI 建议转失效', () => {
    const proof = loadProof()
    const config = { base: { typo: true, punct: true, format: true, spacing: false } }
    const before = [textParagraph(1, '其它事项。'), textParagraph(2, '保持原样。')]
    const prevIssues = proof.reconcile([], before, config, { full: true }).issues
    const ai = {
        source: 'ai',
        type: 'ai',
        para: 1,
        paraHash: before[0].hash,
        original: '其它事项。',
        suggestion: '其他事项。',
        status: 'open',
        wholeParagraph: true,
        id: 'ai:one',
        key: 'ai:one',
        folded: 0
    }
    prevIssues.push(ai)
    const applied = proof.scanParagraphText('保持原样。', config)[0] || {
        para: 2, status: 'applied', type: 'typo', id: 'applied:1', key: 'applied:1'
    }
    applied.status = 'applied'
    prevIssues.push(applied)

    const after = [textParagraph(1, '其它事项有所调整。'), textParagraph(2, '保持原样。')]
    const result = proof.reconcile({ paragraphs: before, issues: prevIssues }, after, config, {})
    assert.ok(result.issues.find(function (issue) { return issue.id === 'applied:1' }), 'applied 必须保留')
    assert.ok(result.issues.find(function (issue) { return issue.id === 'ai:one' && issue.status === 'stale' }), 'dirty 段 AI 应失效')
    assert.ok(result.issues.some(function (issue) { return issue.status === 'open' && issue.para === 1 }), 'dirty 段应重算基础项')
})

test('校对：全量重算保留文本未变段落的 AI 建议', () => {
    const proof = loadProof()
    const config = { base: { typo: true, punct: true, format: true, spacing: false } }
    const paragraphs = [textParagraph(1, '保持原样。')]
    const ai = {
        source: 'ai', type: 'ai', para: 1, paraHash: paragraphs[0].hash,
        original: '保持原样。', suggestion: '保持原样即可。', status: 'open',
        wholeParagraph: true, id: 'ai:keep', key: 'ai:keep', folded: 0
    }
    const result = proof.reconcile({ paragraphs: paragraphs, issues: [ai] }, paragraphs, config, { full: true })
    assert.ok(result.issues.find(function (issue) { return issue.id === 'ai:keep' && issue.status === 'open' }))
})

test('校对：同段按 start 倒序落笔，跨段按段落升序', () => {
    const proof = loadProof()
    const ordered = proof.applyOrder([
        { para: 2, start: 0, end: 1 },
        { para: 1, start: 2, end: 3 },
        { para: 1, start: 8, end: 9 }
    ])
    assert.deepEqual(ordered.map(function (issue) { return [issue.para, issue.start] }), [[1, 8], [1, 2], [2, 0]])
})

test('校对：分批按字符上限切分，统计忽略折叠项', () => {
    const proof = loadProof()
    const batches = proof.splitBatches([
        textParagraph(1, 'a'.repeat(600)),
        textParagraph(2, 'b'.repeat(600))
    ], 700)
    assert.equal(batches.length, 2)

    const counts = proof.countByType([
        { type: 'typo', status: 'open' },
        { type: 'typo', status: 'open', foldedBy: 'ai:1' },
        { type: 'ai', status: 'open' }
    ], 'open')
    assert.equal(counts.typo, 1)
    assert.equal(counts.ai, 1)
    assert.equal(counts.total, 2)
})
