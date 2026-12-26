const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function load() {
    const sandbox = createSandbox({})
    loadScript(sandbox, 'js/orgprofile.js')
    loadScript(sandbox, 'js/recognizer.js')
    return sandbox.GwRecognizer
}

function arr(list) {
    return Array.prototype.slice.call(list || [])
}

function models(lines) {
    return lines.map(function (line, index) {
        if (typeof line === 'string') return { index: index, text: line }
        return Object.assign({ index: index }, line)
    })
}

const RULES = [
    { id: 'title', name: '文件标题', enabled: true, matchType: 'firstParagraph', paragraph: { outlineLevel: 1 } },
    { id: 'subTitle', name: '副标题', enabled: true, matchType: 'recognizer', paragraph: { outlineLevel: 10 } },
    { id: 'title1', name: '一级标题', enabled: true, matchType: 'regex', paragraph: { outlineLevel: 2 } },
    { id: 'body', name: '正文', enabled: true, matchType: 'fallback', paragraph: { outlineLevel: 10 } }
]

test('识别：单行标题与多行标题，续行不占大纲一级', () => {
    const rec = load()
    const single = rec.recognize(models(['关于印发安全生产责任清单的通知', '正文内容。']), { rules: RULES })
    assert.equal(single.hasMainTitle, true)
    assert.deepEqual(arr(single.titleLines), [0])
    assert.equal(single.overrides[0].outlineLevel, 1)
    assert.deepEqual(arr(single.subTitleLines), [])

    const multi = rec.recognize(models([
        '关于进一步做好',
        '安全生产责任清单',
        '的通知',
        '正文内容。'
    ]), { rules: RULES })
    assert.equal(multi.hasMainTitle, true)
    assert.deepEqual(arr(multi.titleLines), [0, 1, 2])
    assert.equal(multi.overrides[0].outlineLevel, 1, '只有首行保留大纲 1')
    assert.equal(multi.overrides[1].outlineLevel, 10)
    assert.equal(multi.overrides[2].outlineLevel, 10)
    assert.equal(multi.headingBlockEnd, 2)
})

test('识别：文号与机关抬头属于前导行，不被套成标题', () => {
    const rec = load()
    const result = rec.recognize(models([
        '×应急〔2026〕5号',
        'XX市应急管理局',
        '关于做好2026年安全生产工作的通知',
        '正文内容。'
    ]), { rules: RULES })
    assert.equal(result.hasMainTitle, true)
    assert.deepEqual(arr(result.leadingHeaderLines), [0, 1])
    assert.deepEqual(arr(result.titleLines), [2])
    assert.equal(result.overrides[0], undefined)
    assert.equal(result.overrides[1], undefined)
})

test('识别：三类副标题与括号日期排除', () => {
    const rec = load()
    const dash = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '——在全区安全生产工作会议上的讲话',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(dash.subTitleLines), [1])
    assert.equal(dash.overrides[1].ruleId, 'subTitle')
    assert.equal(dash.headingBlockEnd, 1)

    const bracket = rec.recognize(models([
        '关于表彰先进集体的决定',
        '（讨论稿）',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(bracket.subTitleLines), [1])

    const position = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '区财政局张某某局长',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(position.subTitleLines), [1])

    const dated = rec.recognize(models([
        '关于表彰先进集体的决定',
        '（2026年10月31日）',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(dated.subTitleLines), [], '括号日期不能当副标题')
    assert.deepEqual(arr(dated.barriers), [1])
    assert.equal(dated.headingBlockEnd, 0)
    assert.equal(dated.overrides[1], undefined)
})

test('识别：单位全等匹配与自定义词只在标题区生效', () => {
    const rec = load()
    const org = { name: 'XX市应急管理局', words: { subTitle: '征求意见稿' } }
    const unit = rec.recognize(models([
        '关于做好安全生产工作的通知',
        'XX市应急管理局',
        '正文内容。'
    ]), { rules: RULES, org: org })
    assert.deepEqual(arr(unit.subTitleLines), [1])

    const custom = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '征求意见稿',
        '正文内容。'
    ]), { rules: RULES, org: org })
    assert.deepEqual(arr(custom.subTitleLines), [1])

    const loose = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '区财政局要抓好落实',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(loose.subTitleLines), [], '正文短句不能靠包含组织字命中')
})

test('识别：无主标题、称呼、正文短句、附件、图片与表格都是屏障', () => {
    const rec = load()
    const noTitle = rec.recognize(models(['同志们：', '当前形势', '正文内容。']), { rules: RULES })
    assert.equal(noTitle.hasMainTitle, false)

    const addressee = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '同志们：',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(addressee.subTitleLines), [])
    assert.deepEqual(arr(addressee.barriers), [1])

    const shortAfter = rec.recognize(models([
        '关于做好2026年安全生产工作的通知',
        '各单位',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(shortAfter.titleLines), [0], '各单位不能并入标题块')
    assert.deepEqual(arr(shortAfter.subTitleLines), [])

    const commaAfter = rec.recognize(models([
        '关于做好2026年安全生产工作的通知',
        '各区县，',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(commaAfter.titleLines), [0])

    const attachment = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '附件：1.第一份材料'
    ]), { rules: RULES })
    assert.deepEqual(arr(attachment.titleLines), [0])
    assert.deepEqual(arr(attachment.barriers), [1])

    const image = rec.recognize(models([
        '关于做好安全生产工作的通知',
        { text: '/', image: true }
    ]), { rules: RULES })
    assert.deepEqual(arr(image.titleLines), [0])
    assert.deepEqual(arr(image.barriers), [1])

    const table = rec.recognize(models([
        '关于做好安全生产工作的通知',
        { text: '表格内文字', inTable: true }
    ]), { rules: RULES })
    assert.deepEqual(arr(table.titleLines), [0])
})

test('识别：标题规则禁用时不做自动识别；汇编显式边界强制识别并重置状态', () => {
    const rec = load()
    const disabled = RULES.map(function (rule) {
        return rule.id === 'title' ? Object.assign({}, rule, { enabled: false }) : rule
    })
    const off = rec.recognize(models(['关于做好安全生产工作的通知', '正文内容。']), { rules: disabled })
    assert.equal(off.hasMainTitle, false)
    assert.deepEqual(Object.keys(off.overrides).length, 0)

    const forced = rec.recognize(models([
        '文件乙标题',
        '——副标题',
        '乙正文。'
    ]), { rules: disabled, forcedTitleIndex: 0 })
    assert.equal(forced.hasMainTitle, true)
    assert.deepEqual(arr(forced.titleLines), [0])
    assert.deepEqual(arr(forced.subTitleLines), [1])
})

test('识别：XML 与 COM 同一段落模型产生相同结果', () => {
    const rec = load()
    const lines = [
        '×应急〔2026〕5号',
        '关于做好安全生产工作的通知',
        '（送审稿）',
        '正文内容。'
    ]
    const xmlModels = lines.map(function (text, index) {
        return { index: index, wpsNo: index + 1, text: text, backend: 'xml' }
    })
    const comModels = lines.map(function (text, index) {
        return { index: index, wpsNo: index + 1, text: text, backend: 'com' }
    })
    const a = rec.recognize(xmlModels, { rules: RULES })
    const b = rec.recognize(comModels, { rules: RULES })
    assert.deepEqual(arr(a.titleLines), arr(b.titleLines))
    assert.deepEqual(arr(a.subTitleLines), arr(b.subTitleLines))
    assert.deepEqual(arr(a.leadingHeaderLines), arr(b.leadingHeaderLines))
    assert.deepEqual(JSON.parse(JSON.stringify(a.overrides)), JSON.parse(JSON.stringify(b.overrides)))
})

test('识别：同段内自动编号列表文字按序号标题处理而不是主标题', () => {
    const rec = load()
    const result = rec.recognize(models([
        '一、总体要求',
        '正文内容。'
    ]), { rules: RULES })
    assert.equal(result.hasMainTitle, false, '分级标题不占文件标题位')
})

test('识别：关闭副标题规则后不再回退到主标题字体', () => {
    const rules = RULES.filter(rule => rule.id !== 'subTitle')
    const result = load().recognize(models(['关于加强管理的通知', '（征求意见稿）', '正文。']), { rules })
    assert.deepEqual(arr(result.subTitleLines), [])
    assert.equal(result.headingBlockEnd, 0)
    assert.equal(result.overrides[1], undefined)
})

test('识别：段首式标题仅接受前 26 字内的句号，排除小数、空标题和问叹句', () => {
    const sandbox = createSandbox({ GwApi: {} })
    loadScript(sandbox, 'js/rules.js')
    const rules = sandbox.GwRules.DEFAULT_RULES
    const result = sandbox.GwRecognizer.recognize(models([
        '一、' + '甲'.repeat(23) + '。后文。',
        '二、' + '甲'.repeat(24) + '。后文。',
        '三、如何应对？应尽早部署。后文。',
        '四、加快落实！后文。',
        '五、。后文。',
        '3．5亿元。后文。',
        '3.5亿元。后文。',
        '3．明确责任。后文。',
        '（4）跟踪落实。后文。'
    ]), { rules })
    assert.deepEqual(Object.keys(result.overrides), ['0', '7', '8'])
    assert.equal(result.overrides[0].range.end, 26)
    assert.equal(result.overrides[7].fontRole, 'title3')
    assert.equal(result.overrides[8].fontRole, 'title4')
})

test('识别：段首式标题与一是/二是序号式三级标题输出局部覆盖', () => {
    const rec = load()
    const rules = RULES.concat([
        { id: 'title3Seq', name: '序号式三级标题', enabled: true, matchType: 'recognizer', paragraph: {}, fontRole: 'title3' },
        { id: 'headingPartial', name: '段首式标题', enabled: true, matchType: 'recognizer', paragraph: {}, fontRole: 'body' }
    ])
    const result = rec.recognize(models([
        '关于印发安全生产责任清单的通知',
        '一、提高政治站位。必须认清形势，狠抓落实。',
        '一是加强组织领导。各部门要高度重视。',
        '二是强化督促检查。确保工作取得实效。',
        '一是我们高度重视安全生产工作。'
    ]), { rules: rules })
    const partial = result.overrides[1]
    assert.equal(partial.kind, 'partial')
    assert.equal(partial.ruleId, 'headingPartial')
    assert.equal(partial.fontRole, 'title1')
    assert.deepEqual([partial.range.start, partial.range.end], [0, 9], '首句含句号作为标题前缀')
    assert.equal(result.overrides[2].ruleId, 'title3Seq')
    assert.equal(result.overrides[2].bold, true)
    assert.equal(result.overrides[3].ruleId, 'title3Seq', '二是链式命中')
    assert.equal(result.overrides[4], undefined, '一是我们…虚词开头不误判')

    const noPunct = rec.recognize(models(['一、总体要求', '正文内容。']), { rules: rules })
    assert.equal(noPunct.overrides[0], undefined, '无句号的整段标题不按段首式处理')

    const longBody = rec.recognize(models(['（一）本段为正文内容。']), { rules: rules })
    assert.equal(longBody.overrides[0], undefined, '句号在段尾且无后续正文时不按段首式处理')
})

test('识别：段首式标题需要对应级别规则启用，括号日期与排比句不误判', () => {
    const rec = load()
    const rules = RULES.concat([
        { id: 'title3Seq', name: '序号式三级标题', enabled: true, matchType: 'recognizer', paragraph: {}, fontRole: 'title3' },
        { id: 'headingPartial', name: '段首式标题', enabled: true, matchType: 'recognizer', paragraph: {}, fontRole: 'body' }
    ])
    const disabled = rules.map(function (rule) {
        return rule.id === 'title1' ? Object.assign({}, rule, { enabled: false }) : rule
    })
    const off = rec.recognize(models(['一、提高政治站位。必须认清形势。']), { rules: disabled })
    assert.equal(off.overrides[0], undefined, '对应级别标题规则禁用时不按段首式处理')

    const parallel = rec.recognize(models(['一是坚持统筹兼顾，二是狠抓工作落实。']), { rules: rules })
    assert.equal(parallel.overrides[0], undefined, '同段并列排比不按序号式标题处理')

    const commaPrefix = rec.recognize(models(['一、加强领导，落实责任。后续正文。']), { rules: rules })
    assert.equal(commaPrefix.overrides[0], undefined, '首句含逗号不按段首式标题处理')

    const punctSeq = rec.recognize(models(['一是，加强组织领导。']), { rules: rules })
    assert.equal(punctSeq.overrides[0], undefined, '序号后紧跟标点不按序号式标题处理')
})

test('识别：单位词表只追加，扩展单位后缀、职务与文种', () => {
    const rec = load()
    const org = {
        words: { orgSuffix: '事务中心', position: '专员', docType: '备忘录', subTitle: '讨论稿' }
    }
    assert.equal(rec.isOrgNameText('XX市应急事务中心', { org: org }), true, '自定义单位后缀生效')
    assert.equal(rec.isSubTitleCandidate('张某某专员', { org: org }), true, '自定义职务后缀生效')
    assert.equal(rec.isSubTitleCandidate('张某某专员要抓落实', { org: org }), false, '包含职务词不命中')
    assert.equal(rec.endsWithDocType('关于做好工作的通知', { org: org }), true, '内置文种仍生效')
    assert.equal(rec.endsWithDocType('关于做好工作的备忘录', { org: org }), true, '自定义文种生效')
    const continued = rec.recognize(models([
        '关于做好工作的备忘录',
        '正文内容。'
    ]), { rules: RULES, org: org })
    assert.deepEqual(arr(continued.titleLines), [0])
    const subtitle = rec.recognize(models([
        '关于做好工作的通知',
        '讨论稿',
        '正文内容。'
    ]), { rules: RULES, org: org })
    assert.deepEqual(arr(subtitle.subTitleLines), [1], '自定义副标题词生效')
})

test('识别：首段正文和孤立的副标题不建立主标题，稿别在真标题之前不抢大纲', () => {
    const rec = load()
    for (const text of ['当前形势', '（讨论稿）', '——讲话稿', '区财政局要抓好落实', '各单位', '张某某局长']) {
        const result = rec.recognize(models([text, '正文内容。']), { rules: RULES })
        assert.equal(result.hasMainTitle, false, text)
        assert.deepEqual(Object.keys(result.overrides), [], text)
        assert.equal(rec.isTitleContinuation(text, '关于做好', {}), false, text)
    }
    const result = rec.recognize(models(['（讨论稿）', '关于推进安全工作的通知', '正文。']), { rules: RULES })
    assert.deepEqual(arr(result.titleLines), [1])
    assert.equal(result.overrides[0], undefined)
    assert.equal(result.overrides[1].outlineLevel, 1)
    assert.equal(rec.isTitleCandidate('当前形势分析报告'), true)
    assert.equal(rec.isTitleCandidate('关于区财政局要点的通知'), true)
})

test('识别：副标题正则的量词、顿号和分号保留到实际匹配', () => {
    const org = { words: { subTitle: '讨论稿\n/^20\\d{1,2}年[、；]修订稿$/\n试行' } }
    const result = load().recognize(models(['关于加强管理的通知', '2026年、修订稿', '正文。']), { rules: RULES, org })
    assert.deepEqual(arr(result.subTitleLines), [1])
})

test('识别：主送机关紧跟标题块、整行无句号且以冒号收尾', () => {
    const rec = load()
    const unit = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '',
        '各单位：',
        '现将有关事项通知如下。'
    ]), { rules: RULES })
    assert.deepEqual(arr(unit.addresseeLines), [2])
    assert.deepEqual(arr(unit.barriers), [])
    assert.equal(unit.headingBlockEnd, 0, '主送机关不并入标题块')

    const many = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '各市、县人民政府，市直各部门：',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(many.addresseeLines), [1])

    const withSub = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '（征求意见稿）',
        '各单位：',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(withSub.subTitleLines), [1])
    assert.deepEqual(arr(withSub.addresseeLines), [2])

    const disabled = RULES.map(function (rule) {
        return rule.id === 'subTitle' ? Object.assign({}, rule, { enabled: false }) : rule
    })
    const noSub = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '各单位：',
        '正文内容。'
    ]), { rules: disabled })
    assert.deepEqual(arr(noSub.addresseeLines), [1], '副标题规则关闭时仍识别主送机关')
})

test('识别：副标题后可隔普通空段，但主送机关不能跨结构或占用编号段落', () => {
    const rec = load()
    const title = ['关于安全生产的通知', '（征求意见稿）']
    const recognize = lines => rec.recognize(models(title.concat(lines, '正文。')), { rules: RULES })
    assert.deepEqual(arr(recognize(['', '', '各单位：']).addresseeLines), [4])
    for (const key of ['pageBreak', 'pageBreakBefore', 'inTable', 'image', 'field', 'revision', 'inTextBox', 'headingBarrier']) {
        assert.deepEqual(arr(recognize([{ text: '', [key]: true }, '各单位：']).addresseeLines), [], key)
    }
    assert.deepEqual(arr(recognize([{ text: '各单位：', listString: '一、' }]).addresseeLines), [])
})

test('识别：主送机关不误认引出语、句子、称呼和标题', () => {
    const rec = load()
    for (const text of [
        '现将有关事项通知如下：', '各单位：请抓好落实。', '各单位要认真落实：', '同志们：',
        '一、总体要求：', '附件：1.人员名单', '（2026年12月23日）', '联系电话：', '会议决定：',
        '各位同事：', '各位领导、同志们：', '工作部署：', '内部安排：', '各单位：：', '联系人：办公室：',
        '各项任务：', '请各单位：', '各单位、各位领导：', '各单位、、各部门：', '全部：'
    ]) {
        assert.equal(rec.isAddresseeText(text), false, text)
    }
    assert.equal(rec.isAddresseeText('各单位：'), true)
    assert.equal(rec.isAddresseeText('XX公司：'), true)
    assert.equal(rec.isAddresseeText('市应急管理局：'), true)
    assert.equal(rec.isAddresseeText('各科室、直属单位：'), true)
    assert.equal(rec.isAddresseeText('各市（州）、县（市、区）人民政府：'), true)
    for (const text of ['各有关部门：', '有关单位：', '所有单位：', '××有限公司：', '各省、自治区、直辖市人民政府：']) {
        assert.equal(rec.isAddresseeText(text), true, text)
    }
    assert.equal(rec.isAddresseeText('测试专班：', { org: { shortName: '测试专班' } }), true)
    assert.equal(rec.isAddresseeText('各联络点：', { org: { words: { orgSuffix: '联络点' } } }), true)

    const two = rec.recognize(models([
        '关于做好安全生产工作的通知',
        '各单位：',
        '正文内容。'
    ]), { rules: RULES })
    assert.deepEqual(arr(two.addresseeLines), [1])
    assert.deepEqual(arr(two.barriers), [], '主送机关不再算屏障')
})
