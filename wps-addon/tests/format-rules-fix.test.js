const test = require('node:test')
const assert = require('node:assert/strict')
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom')
const { createSandbox, loadScript } = require('./helpers/load-addon')

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'

function documentXml(body) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="' + W + '" xmlns:w14="' + W14 + '">' +
        '<w:body>' + body + '</w:body></w:document>'
}

function createFormatSandbox(config) {
    const cfg = config || {}
    const state = {
        notices: [],
        undoRecords: [],
        undoSnapshots: [],
        bulkRecords: [],
        findCalls: [],
        remapCalls: [],
        perfLogs: [],
        openCalls: 0,
        writeCalls: 0,
        settingsSaves: 0,
        normalFont: {}
    }
    function makeFind() {
        const find = {
            Font: {},
            Replacement: { Font: {}, ClearFormatting() { } },
            ClearFormatting() { },
            Execute() {
                state.findCalls.push({
                    oldFont: find.Font.NameFarEast,
                    newFont: find.Replacement.Font.NameFarEast,
                    fontName: find.Replacement.Font.Name,
                    findText: String(arguments[0]),
                    wildcard: !!arguments[3]
                })
                return typeof cfg.findResult === 'function'
                    ? !!cfg.findResult(arguments[0], state.findCalls.length)
                    : !!cfg.findResult
            }
        }
        return find
    }
    const contentFind = makeFind()
    const selectionFind = makeFind()
    const document = {
        Content: { Text: '', Find: contentFind },
        Styles: { Item() { return { Font: state.normalFont } } },
        TrackRevisions: false
    }
    const selection = { Find: selectionFind }
    const settings = { general: {} }
    const api = {
        getDocument() { return document },
        getSelection() { return selection },
        hasSelection() { return cfg.selectionOnly === true },
        withUndo(name, action) {
            state.undoRecords.push(name)
            const out = action()
            state.undoSnapshots.push({
                name: name,
                normalFont: Object.assign({}, state.normalFont)
            })
            return out
        },
        withBulk(name, action) {
            state.undoRecords.push(name)
            state.bulkRecords.push(name)
            return action()
        },
        withUndoAsync(name, action) {
            state.undoRecords.push(name)
            return action()
        },
        notify(text) { state.notices.push(text) },
        perfLog(name, ms, detail) { state.perfLogs.push({ name: name, detail: detail }) },
        showDialog() { }
    }
    if (cfg.runTask) api.runTask = cfg.runTask
    const sandbox = createSandbox({
        DOMParser: function DOMParser() { },
        GwApi: api,
        GwDocXml: {
            open() {
                state.openCalls += 1
                return { paragraphsBefore: 1 }
            },
            remapFonts(session, spec) {
                state.remapCalls.push(spec)
                if (cfg.remapFonts) return cfg.remapFonts(spec, state.remapCalls.length)
                return { runs: 1, fonts: 0 }
            },
            write() { state.writeCalls += 1 }
        },
        GwSettings: {
            get() { return settings },
            save(next) { state.settingsSaves += 1; return next }
        }
    })
    loadScript(sandbox, 'js/commands/format.js')
    return {
        sandbox: sandbox,
        state: state,
        document: document,
        settings: settings,
        contentFind: contentFind,
        selectionFind: selectionFind
    }
}

function makeRuleParagraph(text) {
    return {
        Range: {
            Text: text + '\r',
            Information() { return 0 },
            ListFormat: { ListString: '', RemoveNumbers() { } },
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

test('字体替换：XML remap 抛错时回退 COM Find', () => {
    const ctx = createFormatSandbox({
        findResult: true,
        remapFonts() { throw new Error('remap boom') }
    })

    assert.doesNotThrow(function () {
        ctx.sandbox.GwFormat.fontSwitch('仿宋', '黑体', true)
    })
    assert.equal(ctx.state.openCalls, 1)
    assert.equal(ctx.state.findCalls.length, 1)
    assert.equal(ctx.state.findCalls[0].oldFont, '仿宋')
    assert.equal(ctx.state.findCalls[0].newFont, '黑体')
    assert.equal(ctx.state.writeCalls, 0)
    assert.deepEqual(ctx.state.bulkRecords, ['替换字体'])
})

test('字体替换：XML 未命中时用 COM 处理，真无匹配才提示', () => {
    const found = createFormatSandbox({
        findResult: true,
        remapFonts() { return { runs: 0, fonts: 0 } }
    })
    found.sandbox.GwFormat.fontSwitch('仿宋', '黑体')
    assert.equal(found.state.findCalls.length, 1)
    assert.deepEqual(found.state.notices, [])

    const missing = createFormatSandbox({
        findResult: false,
        remapFonts() { return { runs: 0, fonts: 0 } }
    })
    missing.sandbox.GwFormat.fontSwitch('仿宋', '黑体')
    assert.equal(missing.state.findCalls.length, 1)
    assert.equal(missing.state.notices.length, 1)
    assert.match(missing.state.notices[0], /未找到使用“仿宋”的文本/)
})

test('西文字体：XML 未命中回退 COM，命中时不重复替换，设置都在撤销记录内', () => {
    const fallback = createFormatSandbox({
        findResult: true,
        remapFonts() { return { runs: 0, fonts: 0 } }
    })
    fallback.sandbox.GwFormat.applyWesternFont('Times New Roman')
    assert.equal(fallback.state.findCalls.length, 2)
    assert.equal(fallback.state.findCalls[0].findText, '[A-Za-z]')
    assert.equal(fallback.state.findCalls[1].findText, '[0-9]')
    assert.equal(fallback.state.normalFont.NameAscii, 'Times New Roman')
    assert.equal(fallback.state.normalFont.NameOther, 'Times New Roman')
    assert.deepEqual(fallback.state.notices, [])
    const settingsSnapshot = fallback.state.undoSnapshots.filter(function (item) {
        return item.name === '西文字体设置'
    })
    assert.equal(settingsSnapshot.length, 1)
    assert.equal(settingsSnapshot[0].normalFont.NameAscii, 'Times New Roman')

    const noMatch = createFormatSandbox({
        findResult: false,
        remapFonts() { return { runs: 0, fonts: 0 } }
    })
    noMatch.sandbox.GwFormat.applyWesternFont('Arial')
    assert.equal(noMatch.state.notices.length, 1)
    assert.match(noMatch.state.notices[0], /未找到需要替换的西文或数字/)

    const xmlHit = createFormatSandbox({
        findResult: true,
        remapFonts() { return { runs: 3, fonts: 0 } }
    })
    xmlHit.sandbox.GwFormat.applyWesternFont('Arial')
    assert.equal(xmlHit.state.findCalls.length, 0)
    assert.equal(xmlHit.state.normalFont.NameAscii, 'Arial')
    assert.ok(xmlHit.state.undoRecords.indexOf('西文字体设置') >= 0)
    assert.equal(xmlHit.state.undoRecords[xmlHit.state.undoRecords.length - 1], '西文字体设置')
})

test('字体预设：多组字体合并为一次 XML 会话、一次写回、一条撤销', () => {
    const ctx = createFormatSandbox({
        findResult: true,
        remapFonts(spec, index) {
            return index === 1 ? { runs: 2, fonts: 0 } : { runs: 0, fonts: 0 }
        },
        runTask(options) { return options.work({ update() { } }) }
    })

    const result = ctx.sandbox.GwFormat.applyFontPreset('xbs2ht')

    assert.equal(result.summary, '已处理 2 组字体')
    assert.equal(ctx.state.openCalls, 1)
    assert.equal(ctx.state.remapCalls.length, 2)
    assert.equal(ctx.state.remapCalls[0].eastAsiaFrom, '方正小标宋_GBK')
    assert.equal(ctx.state.remapCalls[1].eastAsiaFrom, '方正小标宋简体')
    assert.equal(ctx.state.writeCalls, 1)
    assert.deepEqual(ctx.state.undoRecords, ['字体预设替换'])
    assert.deepEqual(ctx.state.bulkRecords, ['字体预设替换'])
    assert.equal(ctx.state.findCalls.length, 1)
    assert.equal(ctx.state.findCalls[0].oldFont, '方正小标宋简体')
    assert.equal(ctx.state.findCalls[0].newFont, '黑体')
})

test('字体预设：XML 全部未命中或抛错时整批回退 COM，仍只有一条撤销', () => {
    const miss = createFormatSandbox({
        findResult: true,
        remapFonts() { return { runs: 0, fonts: 0 } },
        runTask(options) { return options.work({ update() { } }) }
    })
    miss.sandbox.GwFormat.applyFontPreset('xbs2ht')
    assert.equal(miss.state.writeCalls, 0)
    assert.equal(miss.state.findCalls.length, 2)
    assert.deepEqual(miss.state.bulkRecords, ['字体预设替换'])

    const failed = createFormatSandbox({
        findResult: true,
        remapFonts() { throw new Error('remap boom') },
        runTask(options) { return options.work({ update() { } }) }
    })
    failed.sandbox.GwFormat.applyFontPreset('xbs2ht')
    assert.equal(failed.state.writeCalls, 0)
    assert.equal(failed.state.findCalls.length, 2)
    assert.deepEqual(failed.state.bulkRecords, ['字体预设替换'])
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

test('一键排版：让出期间只改格式（加粗）也会放弃 XML 路径', async (t) => {
    const plain = '<w:p><w:r><w:t>正文</w:t></w:r></w:p>'
    const bold = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>正文</w:t></w:r></w:p>'
    let body = ''
    for (let i = 0; i < 501; i++) body += plain
    const raw = documentXml(body)
    const changedRaw = documentXml(bold + body.replace(plain, ''))
    const perfLogs = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '', Start: 0, End: 100 },
        Paragraphs: { Count: 0, Item() { return null } }
    }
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
        setTimeout: setTimeout,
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
        if (opens === 2) doc.Content.WordOpenXML = changedRaw
        return originalOpen(options)
    }
    const originalWrite = sandbox.GwDocXml.write
    let writes = 0
    sandbox.GwDocXml.write = function () {
        writes += 1
        return originalWrite.apply(this, arguments)
    }

    const result = await sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })

    assert.equal(opens, 2, '初始打开一次，让出时重新打开一次')
    assert.equal(writes, 0, '格式变化后不能写回')
    assert.equal(result.viaXml, undefined)
    assert.ok(perfLogs.some(function (item) {
        return item.name === 'XML排版回退' && /edited-during-yield/.test(item.detail)
    }), '应因让出期间格式变化回退')
})

function loadApi(storage) {
    const sandbox = createSandbox({
        Application: {
            ActiveDocument: { FullName: 'C:/tmp/format-fix.docx' },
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
