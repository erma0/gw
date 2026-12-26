const test = require('node:test')
const assert = require('node:assert/strict')
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom')
const { createSandbox, loadScript } = require('./helpers/load-addon')

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'

function clone(value) {
    return JSON.parse(JSON.stringify(value))
}

function loadRules(initialSettings) {
    const state = {
        data: initialSettings || { fonts: {}, rules: [], rulesVersion: 1 },
        saves: 0
    }
    const GwSettings = {
        get() { return state.data },
        save(next) {
            state.data = next
            state.saves += 1
            return next
        }
    }
    const sandbox = createSandbox({ GwApi: {}, GwSettings: GwSettings })
    loadScript(sandbox, 'js/rules.js')
    return { rules: sandbox.GwRules, state }
}

function paragraphInfo(text, listString) {
    return {
        text: text,
        listString: listString || '',
        full: ((listString || '') + text).trim()
    }
}

test('默认规则：文件标题居中，一至四级标题首行缩进 2 字符', () => {
    const { rules } = loadRules()
    const byId = {}
    rules.DEFAULT_RULES.forEach(function (rule) { byId[rule.id] = rule })

    assert.equal(byId.title.paragraph.alignment, 1)
    assert.equal(byId.title.paragraph.firstLineIndent, 0)
    assert.equal(byId.title.paragraph.outlineLevel, 1)

    ;['title1', 'title2', 'title3', 'title4'].forEach(function (id, index) {
        assert.equal(byId[id].paragraph.alignment, 3, id + ' 应两端对齐')
        assert.equal(byId[id].paragraph.firstLineIndent, 2, id + ' 应缩进 2 字符')
        assert.equal(byId[id].paragraph.outlineLevel, index + 2, id + ' 应映射为大纲 ' + (index + 2) + ' 级')
    })

    assert.equal(byId.body.paragraph.alignment, 3)
    assert.equal(byId.body.paragraph.firstLineIndent, 2)
    assert.equal(byId.body.paragraph.spaceBefore, 0)
    assert.equal(byId.body.paragraph.spaceAfter, 0)

    assert.equal(byId.attachmentNote.fontRole, 'body')
    assert.equal(byId.attachmentNote.paragraph.alignment, 3)
    assert.equal(byId.attachmentNote.paragraph.firstLineIndent, 2)
    assert.equal(byId.attachmentLabel.fontRole, 'attachmentLabel')
    assert.equal(byId.attachmentLabel.paragraph.alignment, 0)
    assert.equal(byId.attachmentLabel.paragraph.firstLineIndent, 0)
    assert.equal(byId.attachmentTitle.fontRole, 'attachmentTitle')
    assert.equal(byId.attachmentTitle.paragraph.alignment, 1)
    assert.equal(byId.attachmentTitle.paragraph.firstLineIndent, 0)

    assert.equal(byId.image.fontRole, 'body')
    assert.equal(byId.image.paragraph.alignment, 1)
    assert.equal(byId.image.paragraph.firstLineIndent, 0)
    assert.equal(byId.image.paragraph.lineSpacingRule, 0)
    assert.equal(byId.caption.fontRole, 'caption')
    assert.equal(byId.caption.paragraph.alignment, 1)
    assert.equal(byId.caption.paragraph.firstLineIndent, 0)
    assert.equal(byId.caption.paragraph.lineSpacingRule, 0)

    assert.equal(byId.signatureName.matchType, 'context')
    assert.equal(byId.signatureName.context, 'signatureName')
    assert.equal(byId.signatureName.paragraph.alignment, 2, '落款署名右对齐')
    assert.equal(byId.signatureName.paragraph.firstLineIndent, 0)
    assert.equal(byId.signatureName.paragraph.rightIndent, 4, '默认按加盖印章口径右空四字')
    assert.equal(byId.signatureDate.matchType, 'context')
    assert.equal(byId.signatureDate.context, 'signatureDate')
    assert.equal(byId.signatureDate.fontRole, 'body')
    assert.equal(byId.signatureDate.paragraph.alignment, 2)
    assert.equal(byId.signatureDate.paragraph.firstLineIndent, 0)
    assert.equal(byId.signatureDate.paragraph.rightIndent, 4, '成文日期右空四字')
    assert.equal(byId.title3Seq.matchType, 'recognizer')
    assert.equal(byId.title3Seq.enabled, true)
    assert.equal(byId.headingPartial.matchType, 'recognizer')
    assert.equal(byId.headingPartial.enabled, true, '段首式标题按产品决定默认开启')
    assert.equal(byId.addressee.matchType, 'recognizer')
    assert.equal(byId.addressee.fontRole, 'body')
    assert.equal(byId.addressee.paragraph.alignment, 3)
    assert.equal(byId.addressee.paragraph.firstLineIndent, 0, '主送机关顶格不缩进')
    assert.equal(byId.addressee.paragraph.outlineLevel, 10)
})

test('一键排版：自动编号 ListString 映射到 XML 段落', () => {
    const { rules } = loadRules()
    const xml = [{}, { numbered: true }, {}]
    const doc = {
        Paragraphs: {
            Count: 3,
            Item(index) {
                return { Range: { ListFormat: { ListString: index === 2 ? '一、' : '' } } }
            }
        }
    }
    const result = rules.readNumberingListStrings(doc, xml, function (paragraph) {
        return !!paragraph.numbered
    })
    assert.equal(result.error, '')
    assert.equal(result.numbered, 1)
    assert.equal(result.map[1], '一、')

    const shortDoc = { Paragraphs: { Count: 2, Item() { return { Range: { ListFormat: { ListString: '' } } } } } }
    const mismatch = rules.readNumberingListStrings(shortDoc, xml, function () { return true })
    assert.match(mismatch.error, /numbering-count-mismatch:3\/2/)
})

test('一键排版：带表格时编号按 WPS 段落序号读取', () => {
    const { rules } = loadRules()
    // 3 个 XML 段落，另有一个表格行末段被 WPS 多算，共 4 段；编号段在 WPS 里是第 4 段
    const xml = [{}, {}, { numbered: true }]
    const reads = []
    const doc = {
        Paragraphs: {
            Count: 4,
            Item(index) {
                reads.push(index)
                return { Range: { ListFormat: { ListString: index === 4 ? '一、' : '' } } }
            }
        }
    }
    const result = rules.readNumberingListStrings(doc, xml, function (paragraph) {
        return !!paragraph.numbered
    }, [1, 2, 4], 4)

    assert.equal(result.error, '')
    assert.deepEqual(reads, [4])
    assert.equal(result.map[2], '一、')
})

test('段落信息：清理控制符并读取自动编号', () => {
    const { rules } = loadRules()
    const info = rules.getParagraphInfo({
        Range: { Text: '总体要求\r\u0007', ListFormat: { ListString: '一、' } }
    })
    assert.equal(info.text, '总体要求')
    assert.equal(info.listString, '一、')
    assert.equal(info.full, '一、总体要求')

    const noList = rules.getParagraphInfo({
        Range: {
            Text: '正文内容\r',
            get ListFormat() { throw new Error('无列表') }
        }
    })
    assert.equal(noList.listString, '')
    assert.equal(noList.full, '正文内容')

    const image = rules.getParagraphInfo({
        Range: { Text: '/\r', InlineShapes: { Count: 1 } }
    })
    assert.equal(image.image, true)
    const slash = rules.getParagraphInfo({
        Range: { Text: '/\r', InlineShapes: { Count: 0 } }
    })
    assert.equal(slash.image, false)
})

test('规则识别：文件标题与一至四级标题', () => {
    const { rules } = loadRules()
    const list = rules.DEFAULT_RULES
    const detect = function (text, listString, first, selectionOnly) {
        return rules.detectRule(list, paragraphInfo(text, listString), !!first, !!selectionOnly).id
    }

    assert.equal(detect('关于印发安全生产责任清单的通知', '', true), 'title')
    assert.equal(detect('一、总体要求', '', false), 'title1')
    assert.equal(detect('（二）工作目标', '', false), 'title2')
    assert.equal(detect('1.加强组织领导', '', false), 'title3')
    assert.equal(detect('（3）具体措施', '', false), 'title4')
    assert.equal(detect('总体要求', '一、', false), 'title1')
    assert.equal(detect('总体要求', '一、', true), 'title1')
})

test('规则识别：长正文、句号结尾不误判为标题', () => {
    const { rules } = loadRules()
    const list = rules.DEFAULT_RULES
    const detect = function (text, first, selectionOnly) {
        return rules.detectRule(list, paragraphInfo(text), !!first, !!selectionOnly).id
    }

    assert.equal(detect('一、' + '甲'.repeat(60), false), 'body')
    assert.equal(detect('（一）本段为正文内容。', false), 'body')
    assert.equal(detect('这是普通正文内容。', false), 'body')
    assert.equal(detect('关于印发安全生产责任清单的通知', true, true), 'body')
})

test('规则识别：小数和冒号引导语不误判为标题', () => {
    const { rules } = loadRules()
    const list = rules.DEFAULT_RULES
    const detect = function (text, first) {
        return rules.detectRule(list, paragraphInfo(text), !!first, false).id
    }

    assert.equal(detect('3.5亿元资金安排', false), 'body')
    assert.equal(detect('3．5亿元资金安排', false), 'body')
    assert.equal(detect('3、加强组织领导', false), 'title3')
    assert.equal(detect('3.加强组织领导', false), 'title3')
    assert.equal(detect('现将有关事项通知如下：', true), 'body')
})

test('规则识别：图片段优先于标题，图后短句识别为图注', () => {
    const { rules } = loadRules()
    const list = rules.DEFAULT_RULES
    const detect = function (info, first) {
        return rules.detectRule(list, info, !!first, false).id
    }

    assert.equal(detect({ text: '/', full: '/', image: true, afterImage: false }, true), 'image')
    assert.equal(detect({ text: '/', full: '/', image: true, afterImage: true }, false), 'image')
    assert.equal(detect({ text: '图1 系统架构', full: '图1 系统架构', afterImage: true }, false), 'caption')
    assert.equal(detect({ text: '图 2-1 总体流程', full: '图 2-1 总体流程', afterImage: true }, false), 'caption')
    assert.equal(detect({ text: '图1 系统架构', full: '图1 系统架构', afterImage: false }, false), 'body')
    assert.equal(detect({ text: '图1 所示为系统架构。', full: '图1 所示为系统架构。', afterImage: true }, false), 'body')
    assert.equal(detect({ text: '图1为总体流程，具体说明如下：', full: '图1为总体流程，具体说明如下：', afterImage: true }, false), 'body')
    assert.equal(detect({ text: '图1 ' + '甲'.repeat(60), full: '图1 ' + '甲'.repeat(60), afterImage: true }, false), 'body')
    assert.equal(detect({ text: '系统架构图', full: '系统架构图', afterImage: true }, false), 'body')
})

test('规则识别：带自动编号的文档标题仍按标题处理', () => {
    const { rules } = loadRules()
    const list = rules.DEFAULT_RULES
    const detect = function (text, listString, first) {
        return rules.detectRule(list, paragraphInfo(text, listString), !!first, false).id
    }

    assert.equal(detect('关于印发安全生产责任清单的通知', '1.', true), 'title')
    assert.equal(detect('关于印发安全生产责任清单的通知', '•', true), 'title')
    assert.equal(detect('总体要求', '一、', true), 'title1')
    assert.equal(detect('工作目标', '（二）', true), 'title2')
})

test('应用规则：仅设首行缩进时也清除左缩进', () => {
    const { rules } = loadRules()
    const paragraph = {
        Alignment: 0,
        CharacterUnitLeftIndent: 2,
        LeftIndent: 20,
        CharacterUnitFirstLineIndent: 0,
        FirstLineIndent: 12,
        Format: {}
    }

    rules.applyRule({ paragraph: { firstLineIndent: 2 } }, paragraph, true)
    assert.equal(paragraph.CharacterUnitLeftIndent, 0)
    assert.equal(paragraph.LeftIndent, 0)
    assert.equal(paragraph.CharacterUnitFirstLineIndent, 2)

    rules.applyRule({ paragraph: { firstLineIndent: 0 } }, paragraph, true)
    assert.equal(paragraph.CharacterUnitFirstLineIndent, 0)
    assert.equal(paragraph.FirstLineIndent, 0)
})

test('应用规则：自定义规则使用自身字体', () => {
    const { rules } = loadRules()
    const font = {}
    const paragraph = {
        Range: { Font: font },
        Format: {},
        Alignment: 0,
        CharacterUnitLeftIndent: 0,
        LeftIndent: 0,
        CharacterUnitFirstLineIndent: 0,
        FirstLineIndent: 0
    }

    rules.applyRule({
        fontRole: 'custom',
        font: { name: '隶书', size: 18, bold: true, italic: false },
        paragraph: {}
    }, paragraph)

    assert.equal(font.Name, '隶书')
    assert.equal(font.NameFarEast, '隶书')
    assert.equal(font.Size, 18)
    assert.equal(font.Bold, 1)
})

test('应用规则：段前段后按规则设置', () => {
    const { rules } = loadRules()
    const paragraph = {
        Alignment: 0,
        CharacterUnitLeftIndent: 0,
        LeftIndent: 0,
        CharacterUnitFirstLineIndent: 0,
        FirstLineIndent: 0,
        Format: {}
    }

    rules.applyRule({ paragraph: { spaceBefore: 6, spaceAfter: 3 } }, paragraph, true)
    assert.equal(paragraph.Format.SpaceBefore, 6)
    assert.equal(paragraph.Format.SpaceAfter, 3)
})

test('全选判定：仅覆盖整篇文档才算全文', () => {
    const { rules } = loadRules()
    const doc = { Content: { Start: 0, End: 100 } }

    assert.equal(rules.isWholeDocument({ Start: 1, End: 98 }, doc), true)
    assert.equal(rules.isWholeDocument({ Start: 20, End: 50 }, doc), false)
    assert.equal(rules.isWholeDocument(null, doc), false)
})

test('旧设置迁移：标题缩进 0 改为 2，自定义缩进保持不变', () => {
    const { rules: loaded } = loadRules()
    const legacy = clone(loaded.DEFAULT_RULES)
    legacy.forEach(function (rule) {
        if (rule.id === 'title1') rule.paragraph.firstLineIndent = 0
        if (rule.id === 'title2') rule.paragraph.firstLineIndent = 0
        if (rule.id === 'title3') rule.paragraph.firstLineIndent = 3
        if (rule.id === 'title1') rule.paragraph.outlineLevel = 1
        if (rule.id === 'title2') rule.paragraph.outlineLevel = 2
        if (rule.id === 'title3') rule.paragraph.outlineLevel = 3
        if (rule.id === 'title4') rule.paragraph.outlineLevel = 4
    })
    legacy.push({
        id: 'custom', name: '自定义', enabled: true,
        matchType: 'regex', pattern: '^【.*】', fontRole: 'body',
        paragraph: { alignment: 0, firstLineIndent: 0, outlineLevel: 10 }
    })

    const { rules, state } = loadRules({ fonts: {}, rules: legacy, rulesVersion: 1 })
    const migrated = rules.getRules()
    const byId = {}
    migrated.forEach(function (rule) { byId[rule.id] = rule })

    assert.equal(byId.title1.paragraph.firstLineIndent, 2)
    assert.equal(byId.title2.paragraph.firstLineIndent, 2)
    assert.equal(byId.title3.paragraph.firstLineIndent, 3)
    assert.equal(byId.custom.paragraph.firstLineIndent, 0)
    assert.equal(state.data.rulesVersion, 6)
    assert.equal(byId.title1.paragraph.outlineLevel, 2, '旧模板迁移后标题大纲同步为新映射')
    assert.equal(byId.title4.paragraph.outlineLevel, 5)
    assert.equal(byId.custom.paragraph.outlineLevel, 10)
    assert.ok(state.saves >= 1)
})

test('缺少 rulesVersion 的旧设置同样迁移', () => {
    const { rules: loaded } = loadRules()
    const legacy = clone(loaded.DEFAULT_RULES)
    legacy.forEach(function (rule) {
        if (rule.id === 'title4') rule.paragraph.firstLineIndent = 0
    })

    const { rules, state } = loadRules({ fonts: {}, rules: legacy })
    const title4 = rules.getRules().find(function (rule) { return rule.id === 'title4' })

    assert.equal(title4.paragraph.firstLineIndent, 2)
    assert.equal(state.data.rulesVersion, 6)
})

test('空规则自动补全内置规则', () => {
    const { rules } = loadRules({ fonts: {}, rules: [], rulesVersion: 2 })
    const result = rules.getRules()

    assert.equal(result.map(function (rule) { return rule.id }).join(','),
        'title,subTitle,addressee,title1,title2,title3,title4,title3Seq,headingPartial,attachmentNote,attachmentLabel,attachmentTitle,image,caption,signatureName,signatureDate,body')
})

test('旧设置补全附件内置规则并插在正文兜底之前', () => {
    const { rules: loaded } = loadRules()
    const legacy = clone(loaded.DEFAULT_RULES).filter(function (rule) {
        return !/^attachment/.test(rule.id)
    })
    const { rules, state } = loadRules({ fonts: {}, rules: legacy, rulesVersion: 3 })
    const migrated = rules.getRules()

    assert.equal(migrated.map(function (rule) { return rule.id }).join(','),
        'title,subTitle,addressee,title1,title2,title3,title4,title3Seq,headingPartial,attachmentNote,attachmentLabel,attachmentTitle,image,caption,signatureName,signatureDate,body')
    assert.equal(migrated.find(function (rule) { return rule.id === 'attachmentLabel' }).enabled, true)
    assert.equal(state.data.rulesVersion, 6)
})

test('规则迁移：多模板快照 v3 到 v4 只迁移默认大纲值，保留用户自定义值', () => {
    const { rules: loaded } = loadRules()
    const templateRules = function () {
        const list = clone(loaded.DEFAULT_RULES)
        list.forEach(function (rule) {
            if (rule.id === 'title') rule.paragraph.outlineLevel = 10
            if (rule.id === 'title1') rule.paragraph.outlineLevel = 1
            if (rule.id === 'title2') rule.paragraph.outlineLevel = 2
            if (rule.id === 'title3') rule.paragraph.outlineLevel = 3
            if (rule.id === 'title4') rule.paragraph.outlineLevel = 4
        })
        return list
    }
    const first = { id: 't1', name: '公文', rules: templateRules(), rulesVersion: 3 }
    const second = { id: 't2', name: '自定义', rules: templateRules(), rulesVersion: 3 }
    second.rules.forEach(function (rule) {
        if (rule.id === 'title3') rule.paragraph.outlineLevel = 9
    })
    const state = {
        fonts: {}, rules: clone(second.rules), rulesVersion: 3,
        templates: [first, second], activeTemplateId: 't2'
    }
    const sandbox = createSandbox({
        GwApi: {},
        GwSettings: { get() { return state }, save(next) { Object.assign(state, next) } }
    })
    loadScript(sandbox, 'js/rules.js')

    const active = sandbox.GwRules.getRules()
    assert.equal(second.rulesVersion, 6)
    assert.equal(first.rulesVersion, 6)
    assert.equal(first.rules.find(function (r) { return r.id === 'title' }).paragraph.outlineLevel, 1)
    assert.equal(first.rules.find(function (r) { return r.id === 'title4' }).paragraph.outlineLevel, 5)
    assert.equal(second.rules.find(function (r) { return r.id === 'title3' }).paragraph.outlineLevel, 9, '自定义值保留')
    assert.equal(second.rules.find(function (r) { return r.id === 'title1' }).paragraph.outlineLevel, 2)
    assert.equal(active.find(function (r) { return r.id === 'title3' }).paragraph.outlineLevel, 9)
    assert.equal(state.rulesVersion, 6)
})

test('附件识别：单个附件不带序号，多个附件带序号', () => {
    const { rules } = loadRules()
    const list = rules.DEFAULT_RULES
    function run(tracker, text) {
        const kind = tracker.observe(text)
        const rule = kind && kind !== 'attachmentBlank'
            ? rules.detectRule(list, paragraphInfo(text), false, false, kind)
            : null
        return { kind: kind, id: rule ? rule.id : null }
    }

    const single = rules.createAttachmentTracker()
    assert.equal(run(single, '正文内容。').kind, null)
    assert.deepEqual(run(single, '附件：年度工作要点'), { kind: 'attachmentNote', id: 'attachmentNote' })
    assert.deepEqual(run(single, '附件'), { kind: 'attachmentLabel', id: 'attachmentLabel' })
    assert.deepEqual(run(single, ''), { kind: 'attachmentBlank', id: null })
    assert.deepEqual(run(single, '年度工作要点'), { kind: 'attachmentTitle', id: 'attachmentTitle' })
    assert.equal(run(single, '一、总体要求').kind, null)

    const multi = rules.createAttachmentTracker()
    const first = run(multi, '附件：1.第一份材料')
    assert.equal(first.id, 'attachmentNote')
    // 多附件说明的续行不能被三级标题正则抢走
    const second = run(multi, '2.第二份材料')
    assert.deepEqual(second, { kind: 'attachmentNoteItem', id: 'attachmentNote' })
    assert.equal(multi.state.notePrefixWidth, 3, '附件：占 3 个全角字符宽度')
    assert.deepEqual(run(multi, '附件1'), { kind: 'attachmentLabel', id: 'attachmentLabel' })
    assert.deepEqual(run(multi, ''), { kind: 'attachmentBlank', id: null })
    assert.deepEqual(run(multi, '第一份材料'), { kind: 'attachmentTitle', id: 'attachmentTitle' })
    assert.equal(run(multi, '正文内容。').kind, null)
    assert.deepEqual(run(multi, '附件2'), { kind: 'attachmentLabel', id: 'attachmentLabel' })
    assert.deepEqual(run(multi, ''), { kind: 'attachmentBlank', id: null })
    assert.deepEqual(run(multi, '第二份材料'), { kind: 'attachmentTitle', id: 'attachmentTitle' })

    // 没有附件说明时，独立的“附件”不能仅凭文本被判成附件标识
    const plain = rules.createAttachmentTracker()
    assert.equal(run(plain, '附件').kind, null)

    // 附件说明后遇到其他正文（如署名、日期）结束序号续行，之后编号段落正常识别
    const sign = rules.createAttachmentTracker()
    assert.equal(run(sign, '附件：1.甲').kind, 'attachmentNote')
    assert.equal(run(sign, 'XX市应急管理局').kind, null)
    assert.equal(run(sign, '2.加强组织领导').kind, null)

    // 上下文命中的附件标题优先于三级标题正则
    assert.equal(rules.detectRule(list, paragraphInfo('1.第一份材料'), false, false, 'attachmentTitle').id,
        'attachmentTitle')

    // 标识与标题之间有空行时不需要补空行；没有空行时标记缺失
    assert.equal(single.state.missingTitleBlank, false)
    const noBlank = rules.createAttachmentTracker()
    assert.equal(noBlank.observe('附件：1.甲'), 'attachmentNote')
    assert.equal(noBlank.observe('附件1'), 'attachmentLabel')
    assert.equal(noBlank.observe('甲标题'), 'attachmentTitle')
    assert.equal(noBlank.state.missingTitleBlank, true)
})

test('附件识别：标识后若直接是正文标题则不误当附件标题', () => {
    const { rules } = loadRules()
    const tracker = rules.createAttachmentTracker()
    tracker.observe('附件：1.甲')
    assert.equal(tracker.observe('附件1'), 'attachmentLabel')
    assert.equal(tracker.observe('一、工作要求'), null)
    assert.equal(tracker.observe('具体要求如下。'), null)
})

test('缺失字体只对已确认的相同需求和字体列表去重', () => {
    let installed = ['宋体']
    let messages = 0
    const sandbox = createSandbox({
        GwApi: { getInstalledFonts: () => installed },
        confirm() { messages++; return true }
    })
    loadScript(sandbox, 'js/rules.js')
    const check = name => sandbox.GwRules.checkMissingFonts([{ font: { name } }])
    check('宋体')
    check('黑体')
    check('黑体')
    assert.equal(messages, 1)
    check('楷体')
    assert.equal(messages, 2)
    installed = ['宋体', '黑体']
    check('楷体')
    assert.equal(messages, 3)
    installed.push('楷体')
    check('楷体')
    installed.pop()
    check('楷体')
    assert.equal(messages, 4)
})

test('一键排版：取消缺失字体提示后再次执行仍会提示', async () => {
    const messages = []
    const app = {
        FontNames: { Count: 1, Item: function () { return '宋体' } },
        ScreenUpdating: true,
        StatusBar: ''
    }
    const sandbox = createSandbox({
        GwSettings: {
            get() {
                return { fonts: { body: { name: '缺失字体' } }, rules: [], rulesVersion: 2 }
            },
            save() { }
        },
        GwApi: {
            getSelection() {
                return { Characters: { Count: 0 }, Start: 0, End: 0, Text: '' }
            },
            getDocument() {
                return { Content: { Start: 0, End: 100 }, Paragraphs: { Count: 0 } }
            },
            getApp() { return app },
            hasSelection(selection) {
                return !!selection && selection.Characters.Count > 0
            },
            withUndo(name, action) { action() },
            withUndoAsync(name, action) { return action() },
            applyPageSetup() { }
        },
        confirm(message) {
            messages.push(message)
            return false
        }
    })
    loadScript(sandbox, 'js/rules.js')

    await sandbox.GwRules.fullFormatAsync()
    await sandbox.GwRules.fullFormatAsync()

    assert.equal(messages.length, 2)
    assert.match(messages[1], /字体未安装/)
})

test('设置同步：rev 变化后重新读取设置', () => {
    const store = {
        'xkl-gw-settings-v1': JSON.stringify({ fonts: { body: { name: '仿宋' } }, general: {} }),
        'xkl-gw-settings-v1:rev': '1'
    }
    const sandbox = createSandbox({
        localStorage: {
            getItem(key) {
                return Object.prototype.hasOwnProperty.call(store, key) ? store[key] : null
            },
            setItem(key, value) {
                store[key] = value
            }
        }
    })
    loadScript(sandbox, 'js/settings.js')

    assert.equal(sandbox.GwSettings.get().fonts.body.name, '仿宋')
    store['xkl-gw-settings-v1'] = JSON.stringify({ fonts: { body: { name: '黑体' } }, general: {} })
    store['xkl-gw-settings-v1:rev'] = '2'
    assert.equal(sandbox.GwSettings.get().fonts.body.name, '黑体')
})

test('一键排版：表格内段落按开关处理，规则编号可覆盖全局', async () => {
    function makeParagraph(text, inTable) {
        return {
            Range: {
                Text: text + '\r',
                Information(type) { return type === 12 ? (inTable ? 1 : 0) : 0 },
                ListFormat: { ListString: '', RemoveNumbers() { } },
                Font: {},
                ParagraphFormat: {}
            },
            Format: { SpaceBefore: 0, SpaceAfter: 0 },
            Style: { NameLocal: '正文' }
        }
    }

    async function run(includeTables, ruleAutoNumber) {
        const paragraphs = [
            makeParagraph('一、测试', true),
            makeParagraph('正文内容', false)
        ]
        const headingCalls = []
        const settings = {
            fonts: {
                title: { name: '方正小标宋', size: 22 },
                title1: { name: '黑体', size: 16 },
                title2: { name: '楷体', size: 16 },
                title3: { name: '仿宋', size: 16 },
                title4: { name: '仿宋', size: 16 },
                body: { name: '仿宋', size: 16 },
                head: { name: '黑体', size: 16 },
                name: { name: '楷体', size: 16 },
                foot: { name: '仿宋', size: 14 },
                pageNumber: { name: '宋体', size: 14 }
            },
            rules: [],
            rulesVersion: 3,
            rulesIncludeTables: includeTables,
            rulesAutoNumber: true
        }
        const app = {
            ScreenUpdating: true,
            StatusBar: '',
            FontNames: {
                Count: 9,
                Item(index) {
                    const names = Object.keys(settings.fonts).map(function (key) {
                        return settings.fonts[key].name
                    })
                    return names[index - 1]
                }
            }
        }
        const selection = {
            Characters: { Count: 1 },
            Start: 0,
            End: 0,
            Text: '',
            Paragraphs: {
                Count: paragraphs.length,
                Item(index) { return paragraphs[index - 1] }
            }
        }
        const sandbox = createSandbox({
            GwSettings: {
                get() { return settings },
                save() { }
            },
            GwApi: {
                ENUM: { informationInTable: 12, numberAllNumbers: 2 },
                getSelection() { return selection },
                getDocument() { return { Content: { Start: 0, End: 100 } } },
                getApp() { return app },
                hasSelection() { return true },
                withUndo(name, action) { action() },
                withUndoAsync(name, action) { return action() },
                applyPageSetup() { },
                setRangeFont(font, value) {
                    font.Name = value.name
                    font.Size = value.size
                    font.Bold = value.bold ? 1 : 0
                }
            },
            GwHeading: {
                applyToRange(range, level) { headingCalls.push(level) },
                syncAutoNumberFont(paragraph, level) { headingCalls.push(level) }
            },
            confirm() { return true },
            console: { warn() { } }
        })
        loadScript(sandbox, 'js/rules.js')
        if (ruleAutoNumber === false) {
            settings.rules = sandbox.GwRules.getRules()
            settings.rules.forEach(function (rule) {
                if (rule.id === 'title1') rule.autoNumber = false
            })
        }
        await sandbox.GwRules.fullFormatAsync()
        return { paragraphs: paragraphs, headingCalls: headingCalls }
    }

    const skipped = await run(false)
    assert.equal(skipped.paragraphs[0].Range.Font.Name, undefined)
    assert.equal(skipped.paragraphs[1].Range.Font.Name, '仿宋')
    assert.equal(skipped.headingCalls.length, 0)

    const included = await run(true)
    assert.equal(included.paragraphs[0].Range.Font.Name, '黑体')
    assert.equal(included.headingCalls.length, 1)

    const noAuto = await run(true, false)
    assert.equal(noAuto.headingCalls.length, 0)
})

test('一键排版：取消标记在首段检查并停止后续排版', async () => {
    function makeParagraph(text) {
        return {
            Range: {
                Text: text + '\r',
                Information() { return 0 },
                ListFormat: { ListString: '', RemoveNumbers() { } },
                Font: {},
                ParagraphFormat: {}
            },
            Format: { SpaceBefore: 0, SpaceAfter: 0 },
            Style: { NameLocal: '正文' }
        }
    }
    const paragraphs = [
        makeParagraph('一、测试'),
        makeParagraph('正文内容')
    ]
    const progress = []
    const settings = {
        fonts: {},
        rules: [],
        rulesVersion: 3,
        rulesIncludeTables: false,
        rulesAutoNumber: true
    }
    const selection = {
        Characters: { Count: 1 },
        Start: 0,
        End: 0,
        Text: '',
        Paragraphs: {
            Count: paragraphs.length,
            Item(index) { return paragraphs[index - 1] }
        }
    }
    const sandbox = createSandbox({
        GwSettings: {
            get() { return settings },
            save() { }
        },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getSelection() { return selection },
            getDocument() { return { Content: { Start: 0, End: 100 } } },
            getApp() { return { ScreenUpdating: true } },
            hasSelection() { return true },
            withUndoAsync(name, action) { return action() },
            withBulk(name, action) { action() },
            applyPageSetup() { },
            perfLog() { }
        },
        GwHeading: {
            applyToRange() { },
            syncAutoNumberFont() { }
        },
        confirm() { return true },
        console: { warn() { } }
    })
    loadScript(sandbox, 'js/rules.js')

    const result = await sandbox.GwRules.fullFormatAsync({
        skipFontCheck: true,
        shouldCancel() { return true },
        onProgress(done, total, text) { progress.push(text) }
    })

    assert.equal(result.cancelled, true)
    assert.equal(paragraphs[0].Range.Font.Name, undefined)
    assert.match(progress[progress.length - 1], /排版已取消/)
})

test('一键排版：进度交给 api.runTask，非模态并在 1.5 秒后开窗', async () => {
    const calls = []
    const notices = []
    const sandbox = createSandbox({
        GwApi: {
            notify(message) { notices.push(message) },
            runTask(options) {
                calls.push(options)
                return Promise.resolve(null)
            }
        },
        GwSettings: {
            get() { return { fonts: {}, rules: [], rulesVersion: 1 } },
            save(next) { return next }
        }
    })
    loadScript(sandbox, 'js/rules.js')

    sandbox.GwRules.openFullFormat()
    assert.equal(calls.length, 1)
    assert.equal(calls[0].modal, false)
    assert.equal(calls[0].delay, 1500)
    assert.equal(calls[0].cancelText, '排版已取消')
    assert.equal(calls[0].describe({ skipped: true }).state, 'skipped')
    assert.equal(calls[0].describe({ skipped: true, warning: '未自动生成目录' }).text,
        '文档已是目标格式，未写回；未自动生成目录')
    assert.equal(calls[0].describe({ aborted: true }).state, 'aborted')
    assert.equal(calls[0].describe({ cancelled: true, reason: 'complex-field' }).state, 'aborted')
    assert.equal(calls[0].describe({ summary: '标题 1' }).state, 'done')
    const view = calls[0].describe({
        summary: '文件标题 1、一级标题 1、二级标题 2、正文 2、图片 1、图注 1、附件说明 1、附件标题 1、自定义规则 1',
        counts: {
            '文件标题': 1,
            '一级标题': 1,
            '二级标题': 2,
            '正文': 2,
            '图片': 1,
            '图注': 1,
            '附件说明': 1,
            '附件标题': 1,
            '自定义规则': 1
        },
        total: 10,
        compileCount: 2,
        warning: '自动编号可能未按篇重启'
    })
    assert.equal(view.state, 'done')
    assert.equal(view.warning, '自动编号可能未按篇重启')
    const details = JSON.parse(JSON.stringify(view.details))
    assert.equal(details.total, 10)
    assert.equal(details.compileCount, 2)
    assert.deepEqual(details.groups.map(function (item) { return item.label + item.count }),
        ['标题4', '正文2', '图片1', '图注1', '附件2', '自定义规则1'])

    await new Promise(function (resolve) { setImmediate(resolve) })
    // 第一个任务结束后才允许再次触发
    sandbox.GwRules.openFullFormat()
    assert.equal(calls.length, 2)
    assert.deepEqual(notices, [])
})

function documentXml(body) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="' + W + '" xmlns:w14="' + W14 + '">' +
        '<w:body>' + body + '</w:body></w:document>'
}

function makeRuleParagraph(text) {
    return {
        Range: {
            Text: text + '\r',
            Information() { return 0 },
            ListFormat: { ListString: '', RemoveNumbers() { } },
            InlineShapes: { Count: text === '/' ? 1 : 0 },
            Font: {},
            ParagraphFormat: {}
        },
        Format: {
            SpaceBefore: 0,
            SpaceAfter: 0,
            LineUnitBefore: 0,
            LineUnitAfter: 0,
            SpaceBeforeAuto: 0,
            SpaceAfterAuto: 0
        },
        Style: { NameLocal: '正文' }
    }
}

test('一键排版：附件区按公文格式处理（多附件）', async () => {
    const { paragraphs } = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。',
        '附件：1.第一份材料',
        '2.第二份材料',
        '附件1',
        '',
        '第一份材料',
        '一、总体要求',
        '附件2',
        '',
        '第二份材料'
    ], { attachmentAutoPageBreak: true, attachmentAutoBlankLine: true })

    assert.equal(paragraphs[2].Range.Font.Name, '仿宋', '附件说明用正文字体')
    assert.equal(paragraphs[2].LeftIndent, 92, '说明回行位置 5.75 字符（按 16 磅折算 92 磅）')
    assert.equal(paragraphs[2].FirstLineIndent, -60, '说明首行悬挂：首行缩进 2 字，回行对齐名称首字')
    assert.equal(paragraphs[3].Range.Font.Name, '仿宋', '多附件说明续行不按三级标题排')
    assert.equal(paragraphs[3].OutlineLevel, 10)
    assert.equal(paragraphs[3].LeftIndent, 92, '续行首行对齐序号，回行对齐名称首字')
    assert.equal(paragraphs[3].FirstLineIndent, -12)

    assert.equal(paragraphs[4].Range.Font.Name, '黑体', '附件标识顶格黑体')
    assert.equal(paragraphs[4].Range.Font.Size, 16)
    assert.equal(paragraphs[4].Alignment, 0)
    assert.equal(paragraphs[4].CharacterUnitFirstLineIndent, 0)
    assert.equal(paragraphs[4].PageBreakBefore, -1, '附件标识前无分页时补段前分页')

    assert.equal(paragraphs[5].Range.Font.Name, '仿宋', '标识与标题之间的空行套用正文行高')
    assert.equal(paragraphs[5].Alignment, 3)
    assert.equal(paragraphs[5].CharacterUnitFirstLineIndent, 0)

    assert.equal(paragraphs[6].Range.Font.Name, '方正小标宋简体', '附件标题居中二号小标宋')
    assert.equal(paragraphs[6].Range.Font.Size, 22)
    assert.equal(paragraphs[6].Alignment, 1)
    assert.equal(paragraphs[6].CharacterUnitFirstLineIndent, 0)

    assert.equal(paragraphs[7].Range.Font.Name, '黑体', '附件正文里的分级标题仍按通用规则处理')
    assert.equal(paragraphs[8].Range.Font.Name, '黑体', '第二个附件标识')
    assert.equal(paragraphs[8].Alignment, 0)
    assert.equal(paragraphs[8].PageBreakBefore, -1)
    assert.equal(paragraphs[10].Range.Font.Name, '方正小标宋简体', '第二个附件标题')
    assert.equal(paragraphs[10].Alignment, 1)
})

test('一键排版：自动补附件页分页与标题前空行', async () => {
    const { paragraphs } = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。',
        '附件：年度工作要点',
        '附件',
        '年度工作要点',
        '一、总体要求'
    ], { attachmentAutoPageBreak: true, attachmentAutoBlankLine: true })

    assert.equal(paragraphs.length, 7, '标识与标题之间缺空行时自动补一个空段')
    assert.equal(paragraphs[2].LeftIndent, 80, '单附件说明回行对齐名称首字')
    assert.equal(paragraphs[2].FirstLineIndent, -48)
    assert.equal(paragraphs[3].Range.Font.Name, '黑体')
    assert.equal(paragraphs[3].PageBreakBefore, -1, '附件标识前无分页时自动另起一页')
    assert.equal(paragraphs[4].Range.Font.Name, '仿宋')
    assert.equal(paragraphs[4].CharacterUnitFirstLineIndent, 0)
    assert.equal(paragraphs[5].Range.Font.Name, '方正小标宋简体')
    assert.equal(paragraphs[5].Alignment, 1)
    assert.equal(paragraphs[6].Range.Font.Name, '黑体')
})

test('一键排版：附件自动分页与补空行默认开启且重复排版不重复插入', async () => {
    const first = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。',
        '附件：年度工作要点',
        '附件',
        '年度工作要点',
        '一、总体要求'
    ])
    assert.equal(first.paragraphs.length, 7, '默认开启时缺空行自动补一段')
    assert.equal(first.paragraphs[3].PageBreakBefore, -1, '默认开启时标识前自动分页')

    const second = await runComFullFormat([], { paragraphs: first.paragraphs })
    assert.equal(second.paragraphs.length, 7, '重复排版不重复补空行')
    let breaks = 0
    second.paragraphs.forEach(function (paragraph) {
        if (paragraph.PageBreakBefore === -1) breaks++
    })
    assert.equal(breaks, 1, '重复排版不重复设置段前分页')
})

test('汇编 COM：上一篇以表格空段结尾时，篇间空段插在表格外且不改表格', async () => {
    const p1 = makeRuleParagraph('文件甲标题')
    const p2 = makeRuleParagraph('甲正文。')
    const tableBlank = makeRuleParagraph('')
    const p4 = makeRuleParagraph('文件乙标题')
    const p5 = makeRuleParagraph('乙正文。')
    tableBlank.Range.Information = function () { return 12 }
    tableBlank.Range.InsertParagraphAfter = function () { throw new Error('不应改写表格内空段') }
    const paragraphs = [p1, p2, tableBlank, p4, p5]
    p4.Range.InsertParagraphBefore = function () {
        const at = paragraphs.indexOf(p4)
        if (at >= 0) paragraphs.splice(at, 0, makeRuleParagraph(''))
    }
    const result = await runComFullFormat([], {
        paragraphs: paragraphs,
        compile: {
            boundaries: [1, 4], skipIndexes: [], autoPageBreak: true, autoBlankLine: true,
            skipFrontMatter: true, tocRanges: [], resetAutoNumber: true
        }
    })
    assert.equal(result.result.viaXml, undefined, '走 COM 路径')
    assert.equal(paragraphs.length, 6, '在表格外插入一个篇间空段')
    assert.equal(tableBlank.Range.Font.Name, undefined, '表格内空段不被套用空段规则')
    assert.equal(tableBlank.PageBreakBefore, undefined)
    assert.equal(paragraphs[3].PageBreakBefore, -1, '分页落在表格外的新增空段上')
    assert.equal(paragraphs[4], p4, '边界标题对象仍指向原段落')
    assert.equal(p4.Range.Font.Name, '方正小标宋简体')
})

test('一键排版：图片居中单倍行距，图注居中且用图注字体', async () => {
    const { paragraphs } = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。',
        '/',
        '图1 系统架构',
        '后续正文。'
    ])

    const image = paragraphs[2]
    assert.equal(image.Alignment, 1)
    assert.equal(image.CharacterUnitLeftIndent, 0)
    assert.equal(image.CharacterUnitFirstLineIndent, 0)
    assert.equal(image.Format.LineSpacingRule, 0, '图片段单倍行距，覆盖节级固定行距')
    assert.equal(image.Format.LineSpacing, 12)

    const caption = paragraphs[3]
    assert.equal(caption.Alignment, 1)
    assert.equal(caption.CharacterUnitFirstLineIndent, 0)
    assert.equal(caption.Format.LineSpacingRule, 0)
    assert.equal(caption.Range.Font.Name, '仿宋')
    assert.equal(caption.Range.Font.Size, 12)

    assert.equal(paragraphs[4].CharacterUnitFirstLineIndent, 2, '图注不吞掉后续正文规则')
})

test('一键排版：首段为图片时不占文件标题位', async () => {
    const { paragraphs } = await runComFullFormat([
        '/',
        '关于印发安全生产责任清单的通知',
        '正文内容。'
    ])

    assert.equal(paragraphs[0].Alignment, 1)
    assert.equal(paragraphs[0].Range.Font.Name, '仿宋', '图片段用正文字体')
    assert.equal(paragraphs[1].Alignment, 1)
    assert.equal(paragraphs[1].Range.Font.Name, '方正小标宋简体', '图片后的首个文字段仍按文件标题处理')
})

test('一键排版：已有分页符时不再额外设置段前分页', async () => {
    const { paragraphs } = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。',
        '附件：年度工作要点',
        '\f',
        '附件',
        '',
        '年度工作要点'
    ], { attachmentAutoPageBreak: true, attachmentAutoBlankLine: true })

    assert.equal(paragraphs[4].Range.Font.Name, '黑体')
    assert.equal(paragraphs[4].PageBreakBefore, undefined, '已有分页符不重复加分页')
    assert.equal(paragraphs.length, 7)
})

test('一键排版：单个附件标识不带序号', async () => {
    const { paragraphs } = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。',
        '附件：年度工作要点',
        '附件',
        '',
        '年度工作要点',
        '一、总体要求'
    ])

    assert.equal(paragraphs[3].Range.Font.Name, '黑体')
    assert.equal(paragraphs[3].PageBreakBefore, -1, '默认自动在附件标识前分页')
    assert.equal(paragraphs[3].Alignment, 0)
    assert.equal(paragraphs[3].CharacterUnitFirstLineIndent, 0)
    assert.equal(paragraphs[4].Range.Font.Name, '仿宋')
    assert.equal(paragraphs[4].CharacterUnitFirstLineIndent, 0)
    assert.equal(paragraphs[5].Range.Font.Name, '方正小标宋简体')
    assert.equal(paragraphs[5].Alignment, 1)
    assert.equal(paragraphs[5].CharacterUnitFirstLineIndent, 0)
})

test('一键排版：文件标题下自动补空行，重复排版不重复补', async () => {
    const first = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '一、总体要求',
        '正文内容。'
    ], { titleAutoBlankLine: true })

    assert.equal(first.paragraphs.length, 4, '标题与正文之间补一个空段')
    assert.equal(first.paragraphs[1].Range.Text.replace(/\r/g, ''), '', '补的是空段')
    assert.equal(first.paragraphs[1].Alignment, 3)
    assert.equal(first.paragraphs[1].Range.Font.Name, '仿宋', '空段按正文格式规范行高')
    assert.equal(first.paragraphs[1].CharacterUnitFirstLineIndent, 0, '空段不首行缩进')
    assert.equal(first.paragraphs[2].Range.Font.Name, '黑体', '一级标题紧随其后')
    assert.equal(first.paragraphs[2].CharacterUnitFirstLineIndent, 2)
    assert.equal(first.paragraphs[3].CharacterUnitFirstLineIndent, 2, '正文仍按正文缩进')

    const second = await runComFullFormat([], { paragraphs: first.paragraphs, titleAutoBlankLine: true })
    assert.equal(second.paragraphs.length, 4, '重复排版不重复补空行')
    assert.equal(second.paragraphs[1].Range.Font.Name, '仿宋')
})

test('一键排版：文件标题下空行跳过括注日期和已有空行', async () => {
    const dated = await runComFullFormat([
        '关于表彰先进集体的决定',
        '（2026年12月23日XX会议通过）',
        '正文内容。'
    ], { titleAutoBlankLine: true })
    assert.equal(dated.paragraphs.length, 3, '标题下紧跟括注日期时不补空行')
    assert.equal(dated.paragraphs[1].Range.Text.replace(/\r$/, ''), '（2026年12月23日XX会议通过）')

    const existing = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '',
        '正文内容。'
    ], { titleAutoBlankLine: true })
    assert.equal(existing.paragraphs.length, 3, '已有空行不重复补')
    assert.equal(existing.paragraphs[1].Range.Font.Name, '仿宋')
    assert.equal(existing.paragraphs[1].Alignment, 3)
    assert.equal(existing.paragraphs[1].CharacterUnitFirstLineIndent, 0)

    const off = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。'
    ])
    assert.equal(off.paragraphs.length, 2, '未开启时不补空行')
})

test('标题下括注日期识别', () => {
    const { rules } = loadRules()
    assert.equal(rules.isTitleDateNote('（2026年12月23日XX会议通过）'), true)
    assert.equal(rules.isTitleDateNote('(二〇二六年十二月二十三日)'), true)
    assert.equal(rules.isTitleDateNote('（此件公开发布）'), false)
    assert.equal(rules.isTitleDateNote('正文提及2026年12月23日。'), false)
    assert.equal(rules.isTitleDateNote('2026年12月23日'), false)
})

test('落款识别：短署名紧跟整行日期才成立', () => {
    const { rules } = loadRules()
    const tracker = rules.createSignatureTracker()
    assert.equal(tracker.observe('XX市人民政府办公室'), null)
    assert.equal(tracker.observe('2026年12月23日'), 'signatureDate')
    assert.equal(tracker.state.nameText, 'XX市人民政府办公室')
    assert.equal(tracker.state.dateText, '2026年12月23日')

    const chinese = rules.createSignatureTracker()
    assert.equal(chinese.observe('XX市人民政府'), null)
    assert.equal(chinese.observe('二〇二六年十二月二十三日'), 'signatureDate')

    assert.equal(rules.isSignatureDateLine('正文提及2026年12月23日。'), false)
    assert.equal(rules.isSignatureDateLine('（2026年12月23日XX会议通过）'), false)
    assert.equal(rules.isSignatureDateLine('2026年12月'), false)
    assert.equal(rules.isSignatureNameCandidate('XX市应急管理局'), true)
    assert.equal(rules.isSignatureNameCandidate('特此通知。'), false)
    assert.equal(rules.isSignatureNameCandidate('联系人：张三'), false)

    const blank = rules.createSignatureTracker()
    assert.equal(blank.observe('XX市人民政府办公室'), null)
    assert.equal(blank.observe(''), null)
    assert.equal(blank.observe('2026年12月23日'), null, '中间隔空段不认落款')

    const notDate = rules.createSignatureTracker()
    assert.equal(notDate.observe('XX市人民政府办公室'), null)
    assert.equal(notDate.observe('正文提及2026年12月23日。'), null)

    const nameRule = { paragraph: { alignment: 2, rightIndent: 4 } }
    const dateRule = { paragraph: { rightIndent: 4 } }
    const layout = rules.withSignatureNameLayout(nameRule, dateRule, 'XX市人民政府办公室', '2026年12月23日')
    assert.equal(layout.paragraph.rightIndent, 3, '署名宽 9、日期宽 7，右空 4 + (7-9)/2 = 3')
    assert.equal(nameRule.paragraph.rightIndent, 4, '不改原规则对象')
    const longName = rules.withSignatureNameLayout(nameRule, dateRule, 'XX市某某某某某某某某某某工作领导小组', '2026年12月23日')
    assert.equal(longName.paragraph.rightIndent, 2, '署名过长时保底右空二字')
})

test('一键排版：落款按加盖印章口径右对齐（署名居中于成文日期）', async () => {
    const { paragraphs, result } = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。',
        '特此通知。',
        '',
        'XX市人民政府办公室',
        '2026年12月23日'
    ])

    assert.equal(paragraphs[4].Alignment, 2, '落款署名右对齐')
    assert.equal(paragraphs[4].CharacterUnitFirstLineIndent, 0)
    assert.equal(paragraphs[4].CharacterUnitRightIndent, 3, '署名居中于成文日期：右空 3 字')
    assert.equal(paragraphs[4].Range.Font.Name, '仿宋')
    assert.equal(paragraphs[5].Alignment, 2, '成文日期右对齐')
    assert.equal(paragraphs[5].CharacterUnitRightIndent, 4, '成文日期右空四字')
    assert.equal(paragraphs[5].CharacterUnitFirstLineIndent, 0)
    assert.equal(paragraphs[1].Alignment, 3, '正文仍两端对齐')
    assert.equal(paragraphs[1].CharacterUnitFirstLineIndent, 2)
    assert.match(result.summary, /落款署名 1/)
    assert.match(result.summary, /成文日期 1/)

    const second = await runComFullFormat([], { paragraphs: paragraphs })
    assert.equal(second.paragraphs.length, 6, '重复排版不新增段落')
    assert.equal(second.paragraphs[4].Alignment, 2)
    assert.equal(second.paragraphs[4].CharacterUnitRightIndent, 3)
    assert.equal(second.paragraphs[5].CharacterUnitRightIndent, 4)
    assert.match(second.result.summary, /落款署名 1/)
})

test('一键排版：落款前缺空行时自动补一个空段，重复排版不重复补', async () => {
    const first = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。',
        'XX市人民政府办公室',
        '2026年12月23日'
    ], { signatureAutoBlankLine: true })

    assert.equal(first.paragraphs.length, 5, '正文与落款之间补一个空段')
    assert.equal(first.paragraphs[2].Range.Text.replace(/\r/g, ''), '', '补的是空段')
    assert.equal(first.paragraphs[2].Range.Font.Name, '仿宋', '空段按正文格式规范行高')
    assert.equal(first.paragraphs[2].Alignment, 3)
    assert.equal(first.paragraphs[2].CharacterUnitFirstLineIndent, 0, '空段不首行缩进')
    assert.equal(first.paragraphs[3].Alignment, 2, '署名右对齐不受影响')
    assert.equal(first.paragraphs[3].CharacterUnitRightIndent, 3)
    assert.equal(first.paragraphs[4].CharacterUnitRightIndent, 4, '成文日期右空四字')
    assert.match(first.result.summary, /落款署名 1/)

    const second = await runComFullFormat([], { paragraphs: first.paragraphs, signatureAutoBlankLine: true })
    assert.equal(second.paragraphs.length, 5, '重复排版不重复补空行')
    assert.equal(second.paragraphs[2].Range.Font.Name, '仿宋')

    const off = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '正文内容。',
        'XX市人民政府办公室',
        '2026年12月23日'
    ])
    assert.equal(off.paragraphs.length, 4, '未开启时不补空行')
    assert.equal(off.paragraphs[2].Alignment, 2, '落款识别不受开关影响')
})

test('一键排版：正文内日期与带标点的短行不误判为落款', async () => {
    const { paragraphs } = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '请于2026年12月23日前报送材料。',
        '2026年12月23日'
    ])

    assert.equal(paragraphs[2].Alignment, 3, '前一段不是署名候选，不按成文日期右对齐')
    assert.equal(paragraphs[2].CharacterUnitFirstLineIndent, 2)
    assert.equal(paragraphs[1].Alignment, 3)

    const titleDate = await runComFullFormat([
        '关于印发安全生产责任清单的通知',
        '2026年12月23日',
        '正文内容。'
    ])
    assert.equal(titleDate.paragraphs[1].Alignment, 3, '文件标题后的整行日期不按成文日期排版')
    assert.equal(titleDate.paragraphs[1].CharacterUnitFirstLineIndent, 2)
})

test('一键排版：主送机关按顶格三号仿宋排版，不首行缩进', async () => {
    const { paragraphs } = await runComFullFormat([
        '关于做好安全生产工作的通知',
        '各单位：',
        '现将有关事项通知如下。'
    ])
    assert.equal(paragraphs[1].Range.Font.Name, '仿宋')
    assert.equal(paragraphs[1].Alignment, 3)
    assert.equal(paragraphs[1].CharacterUnitFirstLineIndent, 0, '主送机关顶格')
    assert.equal(paragraphs[2].CharacterUnitFirstLineIndent, 2, '正文仍首行缩进')
})

test('一键排版 COM：副标题后自动补空行再排版，主送机关仍顶格', async () => {
    const first = await runComFullFormat(['关于安全生产的通知', '（征求意见稿）', '各单位：', '正文。'],
        { titleAutoBlankLine: true })
    assert.equal(first.paragraphs.length, 5)
    assert.equal(first.paragraphs[3].CharacterUnitFirstLineIndent, 0)
    const second = await runComFullFormat([], { paragraphs: first.paragraphs, titleAutoBlankLine: true })
    assert.equal(second.paragraphs.length, 5)
    assert.equal(second.paragraphs[3].CharacterUnitFirstLineIndent, 0)
    assert.equal(second.paragraphs[4].CharacterUnitFirstLineIndent, 2)
})

async function runComFullFormat(texts, options) {
    const opts = options || {}
    const paragraphs = opts.paragraphs || texts.map(makeRuleParagraph)
    paragraphs.forEach(function (paragraph, index) {
        if (paragraph.Range.Start === undefined) paragraph.Range.Start = index * 1000
    })
    const rangeFonts = []
    if (!opts.paragraphs) {
        paragraphs.forEach(function (paragraph) {
            paragraph.Range.InsertParagraphAfter = function () {
                const at = paragraphs.indexOf(paragraph)
                if (at < 0) return
                paragraphs.splice(at + 1, 0, makeRuleParagraph(''))
            }
        })
    }
    const fonts = {
        title: { name: '方正小标宋简体', size: 22 },
        title1: { name: '黑体', size: 16 },
        title2: { name: '楷体', size: 16 },
        title3: { name: '仿宋', size: 16 },
        title4: { name: '仿宋', size: 16 },
        body: { name: '仿宋', size: 16 },
        caption: { name: '仿宋', size: 12 },
        attachmentLabel: { name: '黑体', size: 16 },
        attachmentTitle: { name: '方正小标宋简体', size: 22 },
        head: { name: '黑体', size: 16 },
        name: { name: '楷体', size: 16 },
        foot: { name: '仿宋', size: 14 },
        pageNumber: { name: '宋体', size: 14 }
    }
    const settings = {
        fonts: fonts,
        rules: opts.rules || [],
        rulesVersion: 3,
        rulesIncludeTables: false,
        rulesAutoNumber: opts.rulesAutoNumber !== false,
        attachmentAutoPageBreak: opts.attachmentAutoPageBreak !== false,
        attachmentAutoBlankLine: opts.attachmentAutoBlankLine !== false,
        titleAutoBlankLine: opts.titleAutoBlankLine === true,
        signatureAutoBlankLine: opts.signatureAutoBlankLine === true
    }
    const selection = {
        Characters: { Count: 0 },
        Start: 0,
        End: 0,
        Text: '',
        Paragraphs: { Count: 0, Item() { return null } }
    }
    const doc = {
        Content: { Start: 0, End: 100 },
        Paragraphs: {
            Count: paragraphs.length,
            Item(index) { return paragraphs[index - 1] }
        },
        Range(start, end) {
            const range = { Start: start, End: end, Font: {} }
            rangeFonts.push(range)
            return range
        }
    }
    const sandbox = createSandbox({
        setTimeout: setTimeout,
        clearTimeout: clearTimeout,
        GwSettings: {
            get() { return settings },
            save() { }
        },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getSelection() { return selection },
            getDocument() { return doc },
            getApp() { return { ScreenUpdating: true } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            withUndoAsync(name, action) { return action() },
            withBulk(name, action) { action() },
            applyPageSetup() { },
            perfLog() { },
            setRangeFont(font, value) {
                font.Name = value.name
                font.NameFarEast = value.name
                font.Size = value.size
                font.Bold = value.bold ? 1 : 0
                font.Italic = value.italic ? 1 : 0
            }
        },
        GwHeading: Object.assign({
            applyToRange() { },
            syncAutoNumberFont() { }
        }, opts.heading || {}),
        confirm() { return true },
        console: { warn() { } }
    })
    loadScript(sandbox, 'js/rules.js')
    const formatOptions = { skipFontCheck: true }
    if (opts.compile) formatOptions.compile = opts.compile
    const result = await sandbox.GwRules.fullFormatAsync(formatOptions)
    return { paragraphs: paragraphs, result: result, rangeFonts: rangeFonts }
}

test('一键排版：开启自动编号时文字序号转成自动编号重排', async () => {
    const manualPatterns = [
        /^[一二三四五六七八九十百零〇两]+、/,
        /^[（(][一二三四五六七八九十百零〇两]+[）)]/,
        /^\d+(?:[．](?!\d)|、|\.(?!\d))/,
        /^[（(]\d+[）)]/
    ]
    const calls = []
    const heading = {
        parseManual(text) {
            for (let i = 0; i < manualPatterns.length; i++) {
                if (manualPatterns[i].test(text)) return { level: i + 1 }
            }
            return null
        },
        applyToRange(range, level) {
            calls.push({ text: range.Text.replace(/\r$/, ''), level: level })
        },
        syncAutoNumberFont() { }
    }
    const texts = [
        '关于印发安全生产责任清单的通知',
        '一、目的',
        '正文内容。',
        '一、适用范围',
        '（一）工作目标',
        '1.加强组织领导'
    ]

    const converted = await runComFullFormat(texts, { heading: heading })
    assert.deepEqual(calls, [
        { text: '一、目的', level: 1 },
        { text: '一、适用范围', level: 1 },
        { text: '（一）工作目标', level: 2 },
        { text: '1.加强组织领导', level: 3 }
    ], '重复的文字序号也要重新套用自动编号')
    assert.equal(converted.paragraphs[2].CharacterUnitFirstLineIndent, 2)

    calls.length = 0
    await runComFullFormat(texts, { heading: heading, rulesAutoNumber: false })
    assert.equal(calls.length, 0, '关闭自动编号时保留文字序号')
})

test('应用规则：段落格式与 XML 路径对齐（间距/行距/对齐/大纲/缩进）', () => {
    const sandbox = createSandbox({ GwApi: {} })
    loadScript(sandbox, 'js/rules.js')
    const paragraph = {
        Alignment: 0,
        OutlineLevel: 0,
        CharacterUnitLeftIndent: 3,
        LeftIndent: 30,
        CharacterUnitFirstLineIndent: 0,
        FirstLineIndent: 12,
        Format: {
            SpaceBefore: 99,
            SpaceAfter: 99,
            LineUnitBefore: 99,
            LineUnitAfter: 99,
            SpaceBeforeAuto: 99,
            SpaceAfterAuto: 99,
            LineSpacingRule: 9,
            LineSpacing: 9
        }
    }

    sandbox.GwRules.applyRule({
        paragraph: {
            alignment: 9,
            firstLineIndent: 2,
            outlineLevel: 42,
            spaceBefore: 6,
            spaceAfter: 12,
            lineSpacingRule: 4,
            lineSpacing: 28
        }
    }, paragraph, true)

    assert.equal(paragraph.Alignment, 3)
    assert.equal(paragraph.OutlineLevel, 10)
    assert.equal(paragraph.CharacterUnitLeftIndent, 0)
    assert.equal(paragraph.LeftIndent, 0)
    assert.equal(paragraph.CharacterUnitFirstLineIndent, 2)
    assert.equal(paragraph.Format.LineUnitBefore, 0)
    assert.equal(paragraph.Format.LineUnitAfter, 0)
    assert.equal(paragraph.Format.SpaceBeforeAuto, 0)
    assert.equal(paragraph.Format.SpaceAfterAuto, 0)
    assert.equal(paragraph.Format.SpaceBefore, 6)
    assert.equal(paragraph.Format.SpaceAfter, 12)
    assert.equal(paragraph.Format.LineSpacingRule, 4)

    const hanging = {
        CharacterUnitLeftIndent: 0,
        LeftIndent: 0,
        CharacterUnitFirstLineIndent: 0,
        FirstLineIndent: 0,
        Format: {}
    }
    sandbox.GwRules.applyRule({ paragraph: { leftIndent: 5.75, firstLineIndent: -3.75 } }, hanging, true)
    assert.equal(hanging.LeftIndent, 92)
    assert.equal(hanging.FirstLineIndent, -60)
    assert.equal(hanging.CharacterUnitLeftIndent, 0)
    assert.equal(hanging.CharacterUnitFirstLineIndent, 0)
    assert.equal(paragraph.Format.LineSpacing, 28)

    const single = { Format: {} }
    sandbox.GwRules.applyRule({ paragraph: { lineSpacingRule: 0 } }, single, true)
    assert.equal(single.Format.LineSpacingRule, 0)
    assert.equal(single.Format.LineSpacing, 12)

    const oneHalf = { Format: {} }
    sandbox.GwRules.applyRule({ paragraph: { lineSpacingRule: 1 } }, oneHalf, true)
    assert.equal(oneHalf.Format.LineSpacingRule, 1)
    assert.equal(oneHalf.Format.LineSpacing, 18)

    const exact = { Format: {} }
    sandbox.GwRules.applyRule({ paragraph: { lineSpacingRule: 3 } }, exact, true)
    assert.equal(exact.Format.LineSpacingRule, 3)
    assert.equal(exact.Format.LineSpacing, undefined)

    const unknown = { Format: {} }
    sandbox.GwRules.applyRule({ paragraph: { lineSpacingRule: 9 } }, unknown, true)
    assert.equal(unknown.Format.LineSpacingRule, 5)
})

test('一键排版：COM 回退中途取消时撤销已排内容并恢复 ScreenUpdating', async () => {
    const paragraphs = []
    for (let i = 0; i < 12; i++) paragraphs.push(makeRuleParagraph('正文内容'))
    const undoCalls = []
    const app = { ScreenUpdating: true, StatusBar: '' }
    const doc = {
        Content: { Start: 0, End: 100 },
        Undo(times) { undoCalls.push(times); return true }
    }
    const selection = {
        Characters: { Count: 1 },
        Start: 0,
        End: 0,
        Text: '',
        Paragraphs: {
            Count: paragraphs.length,
            Item(index) { return paragraphs[index - 1] }
        }
    }
    const settings = {
        fonts: {},
        rules: [],
        rulesVersion: 3,
        rulesIncludeTables: false,
        rulesAutoNumber: true
    }
    const sandbox = createSandbox({
        GwSettings: {
            get() { return settings },
            save() { }
        },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getSelection() { return selection },
            getDocument() { return doc },
            getApp() { return app },
            hasSelection() { return true },
            withUndo(name, action) { return action() },
            withUndoAsync(name, action) { return action() },
            withBulk(name, action) { return action() },
            applyPageSetup() { },
            perfLog() { }
        },
        GwHeading: {
            applyToRange() { },
            syncAutoNumberFont() { }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/rules.js')

    let checks = 0
    const result = await sandbox.GwRules.fullFormatAsync({
        skipFontCheck: true,
        shouldCancel() {
            checks += 1
            return checks >= 2
        },
        onProgress() { }
    })

    assert.equal(result.cancelled, true)
    assert.equal(checks, 2)
    assert.deepEqual(undoCalls, [1])
    assert.equal(app.ScreenUpdating, true)
    assert.equal(paragraphs[0].Alignment, 3)
    assert.equal(paragraphs[9].Alignment, undefined)
})

test('一键排版：长文档让出期间不重读整包 XML，文本变化仍会放弃 XML 路径', async (t) => {
    const plain = '<w:p><w:r><w:t>正文</w:t></w:r></w:p>'
    let body = ''
    for (let i = 0; i < 501; i++) body += plain
    const raw = documentXml(body)
    const perfLogs = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '正文\r'.repeat(501), Start: 0, End: 100 },
        Paragraphs: { Count: 0, Item() { return null } }
    }
    let editedDuringYield = false
    const selection = {
        Start: 0,
        End: 100,
        Characters: { Count: 1 },
        Text: '',
        Paragraphs: { Count: 0, Item() { return null } }
    }
    const settings = {
        fonts: {},
        rules: [],
        rulesVersion: 3,
        rulesIncludeTables: false,
        rulesAutoNumber: true,
        general: {}
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        setTimeout(fn, ms) {
            return setTimeout(function () {
                if (!editedDuringYield) {
                    editedDuringYield = true
                    doc.Content.Text = '正文已改动'
                }
                fn()
            }, ms)
        },
        clearTimeout: clearTimeout,
        GwSettings: {
            get() { return settings },
            save(next) { return next }
        },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getSelection() { return selection },
            getDocument() { return doc },
            getApp() { return { ScreenUpdating: true } },
            hasSelection() { return true },
            withUndoAsync(name, action) { return action() },
            withBulk(name, action) { return action() },
            applyPageSetup() { },
            perfLog(name, ms, detail) { perfLogs.push({ name: name, detail: String(detail || '') }) }
        },
        GwHeading: {
            applyToRange() { },
            syncAutoNumberFont() { }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/rules.js')

    const originalOpen = sandbox.GwDocXml.open
    let opens = 0
    sandbox.GwDocXml.open = function (options) {
        opens += 1
        return originalOpen(options)
    }
    const originalWrite = sandbox.GwDocXml.write
    let writes = 0
    sandbox.GwDocXml.write = function () {
        writes += 1
        return originalWrite.apply(this, arguments)
    }

    const result = await sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })

    assert.equal(opens, 1, '长文档让出时不能再重读整包 XML')
    assert.equal(writes, 0, '文本变化后不能写回')
    assert.equal(result.viaXml, undefined)
    assert.ok(perfLogs.some(function (item) {
        return item.name === 'XML排版回退' && /edited-during-yield/.test(item.detail)
    }), '应因让出期间文本变化回退')
})

test('一键排版 COM：前导行跳过，多行标题续行与副标题与 XML 同口径', async () => {
    const texts = [
        '×应急〔2026〕5号',
        'XX市应急管理局',
        '关于进一步做好安全生产',
        '责任清单的通知',
        '（送审稿）',
        '正文内容。'
    ]
    const { paragraphs } = await runComFullFormat(texts, { titleAutoBlankLine: true })
    assert.equal(paragraphs[0].Range.Font.Name, undefined, '文号前导行不被排版')
    assert.equal(paragraphs[1].Range.Font.Name, undefined, '机关抬头不被排版')
    assert.equal(paragraphs[2].Range.Font.Name, '方正小标宋简体')
    assert.equal(paragraphs[2].OutlineLevel, 1, '标题首行大纲 1')
    assert.equal(paragraphs[3].Range.Font.Name, '方正小标宋简体', '标题续行套标题字体')
    assert.equal(paragraphs[3].OutlineLevel, 10, '标题续行不占大纲 1')
    assert.equal(paragraphs[4].Alignment, 1, '副标题居中')
    assert.equal(paragraphs[4].OutlineLevel, 10)
    assert.equal(paragraphs[5].Alignment, 3, '正文仍按正文格式')
})

test('一键排版 COM：文号后直接是分级标题时不套文件标题格式', async () => {
    const { paragraphs } = await runComFullFormat(['×应急〔2026〕5号', '一、总体要求', '正文。'])
    assert.equal(paragraphs[0].Range.Font.Name, undefined)
    assert.equal(paragraphs[1].OutlineLevel, 2)
})

test('一键排版 COM：中文自动编号不被文件标题吞掉，段首区间不计入列表编号', async () => {
    const paragraphs = ['总体要求', '明确责任。各单位分工落实。'].map(makeRuleParagraph)
    const removed = []
    paragraphs.forEach(function (p, index) {
        p.Range.ListFormat.ListString = index === 0 ? '一、' : '（一）'
        p.Range.ListFormat.RemoveNumbers = () => removed.push(index)
    })
    const output = await runComFullFormat([], { paragraphs, rulesAutoNumber: false })
    assert.deepEqual(removed, [])
    assert.equal(paragraphs[0].OutlineLevel, 2)
    assert.equal(paragraphs[1].OutlineLevel, 10)
    assert.ok(output.rangeFonts.some(r => r.Start === 1000 && r.End === 1005 && r.Font.Name === '楷体'))
})

test('一键排版 COM：关闭段首式标题后保留普通分级标题，句号段按正文处理', async () => {
    const result = await runComFullFormat(['一、总体要求', '（一）明确责任。各单位分工落实。'], {
        rules: [{ id: 'headingPartial', enabled: false }], rulesAutoNumber: false
    })
    assert.equal(result.paragraphs[0].OutlineLevel, 2)
    assert.equal(result.paragraphs[1].OutlineLevel, 10)
    assert.equal(result.paragraphs[1].Range.Font.Name, '仿宋')
    assert.equal(result.rangeFonts.length, 0)
})

test('一键排版 COM：默认启用段首式标题与一是/二是序号式三级标题，只套前缀局部字体', async () => {
    const texts = [
        '关于印发安全生产责任清单的通知',
        '一、提高政治站位。必须认清形势，狠抓落实。',
        '一是加强组织领导。各部门要高度重视。',
        '二是强化督促检查。确保工作取得实效。',
        '一是我们高度重视安全生产工作。'
    ]
    const { paragraphs, rangeFonts } = await runComFullFormat(texts)
    assert.equal(paragraphs[1].Alignment, 3, '段首式标题整段仍按正文段落格式')
    assert.equal(paragraphs[1].CharacterUnitFirstLineIndent, 2)
    assert.equal(paragraphs[1].Range.Font.Name, '仿宋', '整段先套正文字体')
    const headingRange = rangeFonts.find(function (range) { return range.Start === 1000 && range.End === 1000 + 9 })
    assert.ok(headingRange, '段首式标题前缀应有局部字体区间')
    assert.equal(headingRange.Font.Name, '黑体', '一级标题前缀套黑体')

    const seqRanges = rangeFonts.filter(function (range) { return range.Start >= 2000 && range.Start < 3000 })
    assert.ok(seqRanges.length >= 1, '一是段落应有局部加粗区间')
    assert.equal(seqRanges[0].Font.Bold, 1, '一是/二是前缀加粗')
    assert.equal(seqRanges[0].Font.Name, '仿宋', '前缀保持三级标题字体')
    const secondSeq = rangeFonts.find(function (range) { return range.Start >= 3000 && range.Start < 4000 })
    assert.ok(secondSeq, '二是链式命中')
    assert.equal(paragraphs[4].Alignment, 3, '一是我们…属于正文')
    const badSeq = rangeFonts.filter(function (range) { return range.Start >= 4000 && range.Start < 5000 })
    assert.equal(badSeq.length, 0, '虚词开头不误判')
})

test('一键排版 COM：首段正文和副标题形态不会被首段兜底重新判为标题', async () => {
    for (const first of ['当前形势', '（讨论稿）', '——讲话稿', '区财政局要抓好落实']) {
        const { paragraphs } = await runComFullFormat([first, '正文。'])
        assert.notEqual(paragraphs[0].OutlineLevel, 1, first)
        assert.notEqual(paragraphs[0].Range.Font.Name, '方正小标宋简体', first)
    }
})

test('一键排版 COM：域、修订和跨段域结果不写局部字体，安全段仍然命中', async () => {
    const paragraphs = ['关于管理的通知', '一、落实责任。正文。', '一是加强领导。正文。',
        '二是压实责任。正文。', '（一）组织实施。正文。', '一、认真落实。正文。'].map(makeRuleParagraph)
    paragraphs[1].Range.Fields = { Count: 1 }
    paragraphs[2].Range.Revisions = { Count: 1 }
    paragraphs[4].Range.Information = key => key === 45 ? -1 : 0
    const { rangeFonts } = await runComFullFormat([], { paragraphs })
    assert.deepEqual(rangeFonts.map(range => range.Start), [5000])
})

test('排版规则：旧编辑器遗留的内部类型不能让自定义规则意外启用', () => {
    const { rules } = loadRules({ fonts: {}, rulesVersion: 6, rules: [
        { id: 'subTitle', matchType: 'regex', enabled: false },
        { id: 'headingPartial', matchType: 'partial' },
        { id: 'attachmentLabel', matchType: 'recognizer' },
        { id: 'custom_a', matchType: 'recognizer', enabled: true, pattern: '^旧规则' },
        { id: 'custom_b', matchType: 'partial', enabled: true }
    ] })
    const list = rules.getRules()
    const find = id => list.find(r => r.id === id)
    assert.equal(find('subTitle').matchType, 'recognizer')
    assert.equal(find('subTitle').enabled, false)
    assert.equal(find('headingPartial').matchType, 'recognizer')
    assert.equal(find('attachmentLabel').matchType, 'context')
    for (const id of ['custom_a', 'custom_b']) {
        assert.equal(find(id).matchType, 'regex')
        assert.equal(find(id).enabled, false)
    }
    assert.equal(find('custom_a').pattern, '^旧规则')
})

test('创建样式：每个样式只取一次 Font / ParagraphFormat 对象，不再反复过 COM 桥', () => {
    const settings = {
        fonts: {
            title: { name: '方正小标宋简体', size: 22, bold: false, italic: false },
            title1: { name: '黑体', size: 16, bold: false, italic: false },
            title2: { name: '楷体', size: 16, bold: false, italic: false },
            title3: { name: '仿宋', size: 16, bold: false, italic: false },
            title4: { name: '仿宋', size: 16, bold: false, italic: false },
            body: { name: '仿宋', size: 16, bold: false, italic: false }
        },
        general: { latinFont: 'Times New Roman' },
        rules: [], rulesVersion: 1
    }
    const counters = { font: 0, pf: 0 }
    const failures = []
    const styles = {}
    function makeStyle() {
        const font = { NameFarEast: '宋体', Size: 10, Bold: 0, Italic: 0, NameAscii: '宋体', NameOther: '宋体' }
        const pf = { Alignment: 0, CharacterUnitFirstLineIndent: 0, CharacterUnitLeftIndent: 0, OutlineLevel: 10, SpaceBefore: 0, SpaceAfter: 0 }
        const style = {
            get Font() { counters.font++; return font },
            get ParagraphFormat() { counters.pf++; return pf },
            ListTemplate: null,
            ListLevelNumber: 0,
            BaseStyle: 0,
            LinkToListTemplate() { style.ListTemplate = {}; style.ListLevelNumber = 1 }
        }
        return style
    }
    const doc = {
        Styles: {
            Item(name) {
                if (!styles[name]) throw new Error('no style')
                return styles[name]
            },
            Add(name) {
                styles[name] = makeStyle()
                return styles[name]
            }
        },
        ListTemplates: { Add() { return { ListLevels: { Item() { return { Font: {} } } } } } }
    }
    const sandbox = createSandbox({
        GwSettings: { get() { return settings }, save(next) { return next } },
        GwApi: {
            ENUM: { alignCenter: 1, alignRight: 2, alignJustify: 3, taskPaneFormatting: 0 },
            getDocument() { return doc },
            getSettings() { return settings },
            getApp() { return { TaskPanes: { Item() { return null } }, ShowStylePreviews: false } },
            showError(error, title) { failures.push(title + error.message) },
            notify() { },
            withBulk(name, action) { return action() }
        }
    })
    loadScript(sandbox, 'js/rules.js')
    sandbox.GwRules.createDocumentStyles()
    // 7 个样式：新建后写字体取一次对象、写段落格式取一次对象
    assert.equal(counters.font, 7)
    assert.equal(counters.pf, 7)
    counters.font = 0
    counters.pf = 0
    sandbox.GwRules.createDocumentStyles()
    // 第二遍走检查：每个样式仍只取一次对象
    assert.equal(counters.font, 7)
    assert.equal(counters.pf, 7)
    const names = Object.keys(styles)
    const last = styles[names[6]].Font
    last.Size = 8
    counters.font = counters.pf = 0
    sandbox.GwRules.createDocumentStyles()
    assert.equal(last.Size, 16)
    assert.deepEqual(counters, { font: 7, pf: 7 })
    assert.deepEqual(failures, [])
    Object.defineProperty(styles[names[0]], 'Font', { get() { throw Error('字体读取失败') } })
    Object.defineProperty(styles[names[1]], 'ParagraphFormat', { get() { throw Error('段落读取失败') } })
    last.Size = 8
    sandbox.GwRules.createDocumentStyles()
    assert.equal(last.Size, 16, '后面的样式仍能修复')
    assert.equal(failures.length, 1)
    assert.match(failures[0], /校正 1 个.*失败 2 个/)
    for (const key of [names[0], names[1], '字体读取失败', '段落读取失败']) assert.ok(failures[0].includes(key))
})
