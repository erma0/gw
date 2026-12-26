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

test('校对：扩展词库识别常见错别字、异形词与成语误写', () => {
    const proof = loadProof()
    const cfg = { base: { typo: true, punct: false, format: false, spacing: false } }
    const cases = [
        ['帐目不清，请核帐。', '帐目', '账目'],
        ['再接再励，按步就班。', '再接再励', '再接再厉'],
        ['按耐不住激动的心情。', '按耐', '按捺'],
        ['他们做出了重要贡献。', '做出', '作出'],
        ['必须做好安全防范。', null, null],
        ['必需做好安全防范。', '必需', '必须'],
        ['必须的物品要提前准备。', '必须', '必需'],
        ['群众反应问题较多。', '反应', '反映'],
        ['仪器反应灵敏。', null, null],
        ['观察化学反应情况并记录。', null, null],
        ['起用新的政务系统。', '起用', '启用'],
        ['启用年轻干部。', '启用', '起用'],
        ['管理员可启用人员账号和权限。', null, null],
        ['建立优秀干部起用机制。', null, null],
        ['法制政府建设。', '法制', '法治'],
        ['法制部门要加强审核。', null, null],
        ['推进管理制度化、法制化。', null, null],
        ['倍受关注。', '倍受', '备受'],
        ['近20余年来。', '近20余年', '近20年'],
        ['近3个多月完成。', '近3个多月', '近3个月'],
        ['大约100人左右。', '大约100人左右', '大约100人'],
        ['超过50%以上。', '超过50%以上', '超过50%'],
        ['至少3个以上。', '至少3个以上', '至少3个'],
        ['他做的很好。', '做的', '做得'],
        ['他做的工作很好。', null, null],
        ['这种工作的扎实作风值得学习。', null, null],
        ['特此函覆。', '函覆', '函复'],
        ['准备不足，以致于出现失误。', null, null]
    ]
    for (let i = 0; i < cases.length; i++) {
        const item = cases[i]
        const found = scan(proof, item[0], cfg)
        if (item[1] == null) {
            assert.equal(found.length, 0, item[0] + ' 不应误报，实际：' + JSON.stringify(found.map(function (x) { return x.suggestion })))
        } else {
            const target = found.find(function (x) { return x.suggestion === item[2] })
            assert.ok(target, item[0] + ' 应提示修改为 ' + item[2])
            assert.equal(target.original, item[1])
        }
    }
})

test('校对：截止、截至按前后时间语境区分', () => {
    const proof = loadProof()
    const cfg = { base: { typo: true, punct: false, format: false, spacing: false } }
    const cases = [
        ['截止目前，工作进展顺利。', '截至目前，工作进展顺利。'],
        ['截止到目前，工作进展顺利。', '截至目前，工作进展顺利。'],
        ['截止目前为止，工作进展顺利。', '截至目前，工作进展顺利。'],
        ['截止当前，已全部完成。', '截至当前，已全部完成。'],
        ['截止到现在，已全部完成。', '截至现在，已全部完成。'],
        ['截止今天，报名人数已满。', '截至今天，报名人数已满。'],
        ['截止到年底，完成年度任务。', '截至年底，完成年度任务。'],
        ['截至到2024年，项目已完工。', '截至2024年，项目已完工。'],
        ['报名截止日期为5月10日。', null],
        ['报名已经截止，不再受理。', null]
    ]
    for (let i = 0; i < cases.length; i++) {
        const text = cases[i][0]
        const found = scan(proof, text, cfg)
        if (cases[i][1] == null) {
            assert.equal(found.length, 0, text + ' 不应修改')
        } else {
            let replaced = text
            for (let j = found.length - 1; j >= 0; j--) {
                replaced = replaced.slice(0, found[j].start) + found[j].suggestion + replaced.slice(found[j].end)
            }
            assert.equal(replaced, cases[i][1], text)
        }
    }
})

test('校对：易撞车的短词按前后字保护，不误伤更长词语', () => {
    const proof = loadProof()
    const cfg = { base: { typo: true, punct: false, format: false, spacing: false } }
    const noReport = [
        '考察组已前往北京。',
        '队伍已后撤五公里。',
        '已后续安排人员跟进。',
        '基本份额已确定。',
        '超过份额的情形应调整。',
        '名单列举错误较多。',
        '两事物互相象征。',
        '该方案既将其纳入年度计划，又制定了配套措施。',
        '书中既刻画了人物性格，又展现了时代背景。',
        '公司一贯切实履行社会责任。',
        '会议表决对候选名单提出意见。',
        '策划拔河比赛。',
        '选拔打造高素质干部队伍。',
        '原来涵盖了三个方面。',
        '避免重复盖章。',
        '恢复盖章功能。',
        '违反覆盖范围规定。',
        '过渡日期另行通知。',
        '截至到期日仍未偿还。',
        '大约需要左右手同时操作。',
        '至少保证左右两侧通道畅通。',
        '启用干部培训系统。',
        '启用人才公寓。',
        '启用人员定位系统。',
        '起用系统内干部。',
        '思维围绕中心工作展开。',
        '检查院坝卫生整治。',
        '检查官兵训练。',
        '内涵告诉我们要坚持学习。'
    ]
    for (let i = 0; i < noReport.length; i++) {
        const found = scan(proof, noReport[i], cfg)
        assert.equal(found.length, 0, noReport[i] + ' 不应误报，实际：' + JSON.stringify(found.map(function (x) { return x.suggestion })))
    }
    const shouldFix = [
        ['该案由检查院提起公诉。', '检察院'],
        ['上级来涵要求报送材料。', '来函'],
        ['及时划拔资金。', '划拨'],
        ['请拔打值班电话。', '拨打'],
        ['反覆强调。', '反复'],
        ['虚渡时光，渡日如年。', '度日'],
        ['守好本份。', '本分'],
        ['做得太过份了。', '过分'],
        ['会议既将召开。', '即将'],
        ['既刻办理。', '即刻'],
        ['采取有力举错。', '举措'],
        ['贯切落实。', '贯彻'],
        ['决对不允许。', '绝对'],
        ['从今已后。', '以后'],
        ['已前的做法。', '以前']
    ]
    for (let i = 0; i < shouldFix.length; i++) {
        const found = scan(proof, shouldFix[i][0], cfg)
        assert.ok(found.some(function (x) { return x.suggestion === shouldFix[i][1] }), shouldFix[i][0] + ' 应提示修改为 ' + shouldFix[i][1])
    }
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

test('校对：应用后段落文本变化时 applied 按 afterText 保留并随段落位移', () => {
    const proof = loadProof()
    const config = { base: { typo: true, punct: true, format: true, spacing: false } }
    const before = [textParagraph(1, '其它事项。'), textParagraph(2, '保持原样。')]
    const issue = proof.reconcile([], before, config, { full: true }).issues
        .find(function (item) { return item.original === '其它' })
    assert.ok(issue, '应扫描出错别字')
    const appliedIssue = Object.assign({}, issue, {
        status: 'applied',
        appliedAt: 1000,
        applyMode: 'direct',
        afterText: '其他事项。',
        afterStart: 0,
        afterEnd: 2
    })
    const after = [textParagraph(1, '新增前言。'), textParagraph(2, '其他事项。'), textParagraph(3, '保持原样。')]
    const result = proof.reconcile({ paragraphs: before, issues: [appliedIssue] }, after, config, {})
    const kept = result.issues.find(function (item) { return item.id === issue.id })
    assert.ok(kept, '文本已变化的段落仍应保留 applied，供“已应用”页撤回')
    assert.equal(kept.status, 'applied')
    assert.equal(kept.para, 2, '段落位置变化后应指向新段号')
    assert.equal(kept.afterText, '其他事项。')
    assert.equal(result.issues.some(function (item) { return item.status === 'open' && item.original === '其它' }), false, '不应把已修正段落重新算成待处理')
})

test('校对：重复原文不抢占已修正段落，同一段不能归档两组修正', () => {
    const proof = loadProof()
    const before = [1, 2].map(n => textParagraph(n, '其它事项。'))
    const issues = [1, 2].map(para => ({
        id: 'fixed-' + para, para, status: 'applied', afterText: '其他事项。'
    }))
    const after = [textParagraph(1, '其它事项。'), textParagraph(2, '其他事项。')]
    const result = proof.reconcile({ paragraphs: before, issues }, after, {}, {})
    const kept = result.issues.filter(item => item.status === 'applied')
    assert.equal(kept.length, 1)
    assert.equal(kept[0].id, 'fixed-2')
    assert.equal(kept[0].para, 2)
})

test('校对：应用后段落又被修改时 applied 不再指向已变化的段落', () => {
    const proof = loadProof()
    const config = { base: { typo: true, punct: true, format: true, spacing: false } }
    const before = [textParagraph(1, '其它事项。')]
    const issue = proof.reconcile([], before, config, { full: true }).issues
        .find(function (item) { return item.original === '其它' })
    const appliedIssue = Object.assign({}, issue, {
        status: 'applied',
        appliedAt: 1000,
        afterText: '其他事项。',
        afterStart: 0,
        afterEnd: 2
    })
    const after = [textParagraph(1, '后来又改过一次。')]
    const result = proof.reconcile({ paragraphs: before, issues: [appliedIssue] }, after, config, {})
    assert.equal(result.issues.some(function (item) { return item.id === issue.id }), false)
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

function proofParagraph(proof, para, text) {
    return { para: para, text: text, hash: proof.hashText(text), flags: {} }
}

function aiChatProvider(ai) {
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

function loadCommands(doc, options) {
    const opts = options || {}
    const api = {
        getDocument() { return doc },
        withBulk(name, fn) { fn() },
        withUndo(name, fn) { fn() },
        notify() { }
    }
    if (typeof opts.getSelection === 'function') api.getSelection = opts.getSelection
    const sandbox = createSandbox({
        GwApi: api,
        GwDocXml: opts.GwDocXml,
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

test('校对读取：只切出 document 部件并跳过统计快照，记录耗时与 XML 大小', () => {
    const doc = createFakeDoc(['正文一段'])
    let openOptions = null
    const loaded = loadCommands(doc, {
        GwDocXml: {
            open(options) {
                openOptions = options
                return { raw: '<xml>', documentNode: {} }
            },
            paragraphStream() { return [] }
        }
    })
    const result = loaded.commands.readParagraphs({})
    assert.ok(openOptions)
    assert.equal(openOptions.documentOnly, true)
    assert.equal(openOptions.skipStats, true)
    assert.equal(Object.keys(openOptions).length, 2)
    assert.equal(result.meta.xmlBytes, 5)
    assert.equal(typeof result.meta.readMs, 'number')
    assert.equal(result.meta.source, 'xml')
})

test('校对选区：长文档选中连续段落时二分定位，与逐段扫描结果一致', () => {
    const items = []
    for (let i = 1; i <= 120; i++) items.push('第' + i + '段文字')
    const doc = createFakeDoc(items)
    const startRange = doc.Paragraphs.Item(10).Range
    const endRange = doc.Paragraphs.Item(13).Range
    let selection = { Start: startRange.Start + 1, End: endRange.End - 1 }
    const loaded = loadCommands(doc, {
        getSelection() { return selection }
    })
    const set = loaded.commands.getSelectionParaSet()
    assert.deepEqual(Object.keys(set).map(Number).sort(function (a, b) { return a - b }), [10, 11, 12, 13])

    selection = { Start: 0, End: doc.text.length }
    const all = loaded.commands.getSelectionParaSet()
    assert.equal(Object.keys(all).length, 120)

    selection = { Start: endRange.End, End: endRange.End }
    assert.equal(loaded.commands.getSelectionParaSet(), null)
})

test('AI 定位：整段建议（含 / 与换行）可应用并撤回，不破坏其他段落', () => {
    const doc = createFakeDoc(['测试', '下一段'])
    const loaded = loadCommands(doc)
    const proof = loaded.proof
    const commands = loaded.commands

    const built = proof.buildAiIssues([proofParagraph(proof, 1, '测试')], JSON.stringify({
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
    const newlineBuilt = newlineLoaded.proof.buildAiIssues([proofParagraph(newlineLoaded.proof, 1, '甲乙')], JSON.stringify({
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

    const built = proof.buildAiIssues([proofParagraph(proof, 1, '这是测试')], JSON.stringify({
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

test('对话：上下文窗口按 64K/128K/256K/1M 提供并用于 token 预算', () => {
    const loaded = loadCommands(createFakeDoc(['正文']))
    const commands = loaded.commands
    assert.equal(commands.getChatContextLimits('64k').tokens, 65536)
    assert.equal(commands.getChatContextLimits('128k').tokens, 131072)
    assert.equal(commands.getChatContextLimits('256k').tokens, 262144)
    assert.equal(commands.getChatContextLimits('1m').tokens, 1048576)
    assert.equal(commands.getChatContextLimits('unknown').label, '128K')
    assert.equal(commands.getChatContextLimits('standard').value, '128k')
    assert.equal(commands.estimateTokens('汉字abc'), 3)

    const history = [
        { role: 'user', content: 'a'.repeat(40) },
        { role: 'assistant', content: 'a'.repeat(40) },
        { role: 'user', content: '当前问题' }
    ]
    const tight = commands.trimChatHistory(history, { maxTokens: 18 })
    assert.equal(tight.length, 1)
    assert.equal(tight[0].content, '当前问题')
    const fitted = commands.trimChatHistory(history, { maxTokens: 24 })
    assert.equal(fitted.length, 3)
    assert.equal(fitted[0].role, 'user')
})

test('对话：按上下文窗口计算历史 token 预算', () => {
    const loaded = loadCommands(createFakeDoc(['正文']))
    const commands = loaded.commands
    const limits = commands.getChatContextLimits('128k')
    const systemTokens = commands.estimateTokens('系统提示')
    const outputBudget = 6000
    const historyBudget = Math.max(1024, limits.tokens - outputBudget - systemTokens - 512)
    assert.ok(historyBudget > 120000 && historyBudget < limits.tokens)
    const history = [
        { role: 'user', content: 'x'.repeat(4 * 70000) },
        { role: 'assistant', content: 'x'.repeat(4 * 70000) },
        { role: 'user', content: '新问题' }
    ]
    const trimmed = commands.trimChatHistory(history, { maxTokens: historyBudget })
    assert.equal(trimmed.length, 1)
    assert.equal(trimmed[0].content, '新问题')
})

test('AI：runAi 透传思考强度给模型请求', async () => {
    const doc = createFakeDoc(['这是测试'])
    const loaded = loadCommands(doc)
    const proof = loaded.proof
    const ai = loaded.ai
    let captured = null
    ai.chat = async function (provider, settings, options) {
        captured = options
        return {
            text: JSON.stringify({ items: [{ id: 'p1', fixed: '这是重要测试', reason: '补词' }] }),
            finish: 'stop',
            usage: { input: 0, output: 0 }
        }
    }
    await loaded.commands.runAi([proofParagraph(proof, 1, '这是测试')], {
        mode: 'proofread',
        aiSettings: { batchChars: 1500, maxTokens: 2000 },
        provider: aiChatProvider(ai),
        reasoningEffort: 'high'
    })
    assert.equal(captured.reasoningEffort, 'high')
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
    const provider = aiChatProvider(ai)
    const result = await loaded.commands.runAi([proofParagraph(proof, 1, '这是测试')], {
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
    const provider = aiChatProvider(ai)
    const result = await loaded.commands.runAi([
        proofParagraph(proof, 1, '甲'),
        proofParagraph(proof, 2, '乙')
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
    const singleResult = await singleLoaded.commands.runAi([proofParagraph(singleLoaded.proof, 1, '甲')], {
        mode: 'proofread',
        aiSettings: { batchChars: 1500, maxTokens: 8192 },
        provider: aiChatProvider(singleAi)
    })
    assert.equal(singleResult.requestCount, 1)
    assert.equal(singleResult.errors.length, 1)
    assert.equal(singleResult.errors[0].kind, 'truncated')
    assert.equal(singleResult.batches.length, 1)
    assert.equal(singleResult.batches[0].error.kind, 'truncated')
})

test('校对缓存指纹：全段内容参与哈希，中间段落变化也会失效', () => {
    const loaded = loadCommands(createFakeDoc(['正文']))
    const proof = loaded.proof
    const commands = loaded.commands
    const make = function (texts) {
        return texts.map(function (text, index) {
            return { para: index + 1, text: text, hash: proof.hashText(text) }
        })
    }
    const base = commands.fingerprintOf(make(['第一段', '第二段', '第三段']), 'all')
    const same = commands.fingerprintOf(make(['第一段', '第二段', '第三段']), 'all')
    const changed = commands.fingerprintOf(make(['第一段', '第二段改', '第三段']), 'all')
    const scope = commands.fingerprintOf(make(['第一段', '第二段', '第三段']), 'selection')
    assert.equal(base, same)
    assert.notEqual(base, changed, '只改中间段也会改变指纹')
    assert.notEqual(base, scope, '范围参与指纹')
})

test('AI 发送确认：未确认不发送，确认文案显示服务商、范围、段落数和字符数', () => {
    const loaded = loadCommands(createFakeDoc(['正文']))
    const commands = loaded.commands
    const messages = []
    loaded.sandbox.confirm = function (message) {
        messages.push(message)
        return true
    }
    const provider = { name: '深度求索', model: 'deepseek-chat' }
    assert.equal(commands.confirmAiSend({
        provider: provider,
        scope: '当前校对范围',
        paragraphs: 3,
        chars: 120,
        mode: 'proofread'
    }), true)
    const text = messages[0]
    assert.match(text, /深度求索/)
    assert.match(text, /当前校对范围/)
    assert.match(text, /3 段/)
    assert.match(text, /120 字符/)

    loaded.sandbox.confirm = function () { return false }
    assert.equal(commands.confirmAiSend({ provider: provider, scope: '对话', paragraphs: 1, chars: 10 }), false,
        '未确认时不发送')
})
