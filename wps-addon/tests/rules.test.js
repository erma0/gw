const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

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

    ;['title1', 'title2', 'title3', 'title4'].forEach(function (id, index) {
        assert.equal(byId[id].paragraph.alignment, 3, id + ' 应两端对齐')
        assert.equal(byId[id].paragraph.firstLineIndent, 2, id + ' 应缩进 2 字符')
        assert.equal(byId[id].paragraph.outlineLevel, index + 1)
    })

    assert.equal(byId.body.paragraph.alignment, 3)
    assert.equal(byId.body.paragraph.firstLineIndent, 2)
    assert.equal(byId.body.paragraph.spaceBefore, 0)
    assert.equal(byId.body.paragraph.spaceAfter, 0)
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
    assert.equal(state.data.rulesVersion, 3)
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
    assert.equal(state.data.rulesVersion, 3)
})

test('空规则自动补全内置规则', () => {
    const { rules } = loadRules({ fonts: {}, rules: [], rulesVersion: 2 })
    const result = rules.getRules()

    assert.equal(result.map(function (rule) { return rule.id }).join(','),
        'title,title1,title2,title3,title4,body')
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
    assert.equal(calls[0].describe({ aborted: true }).state, 'aborted')
    assert.equal(calls[0].describe({ cancelled: true, reason: 'complex-field' }).state, 'aborted')
    assert.equal(calls[0].describe({ summary: '标题 1' }).state, 'done')

    await new Promise(function (resolve) { setImmediate(resolve) })
    // 第一个任务结束后才允许再次触发
    sandbox.GwRules.openFullFormat()
    assert.equal(calls.length, 2)
    assert.deepEqual(notices, [])
})
