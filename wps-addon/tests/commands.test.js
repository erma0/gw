const test = require('node:test')
const assert = require('node:assert/strict')
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom')
const { createSandbox, loadScript } = require('./helpers/load-addon')

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

test('布局命令：首行缩进、顶格、居中和右对齐清除缩进', () => {
    const format = {
        Alignment: 0,
        CharacterUnitLeftIndent: 2,
        LeftIndent: 20,
        CharacterUnitFirstLineIndent: 0,
        FirstLineIndent: 12
    }
    const undo = []
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { alignCenter: 1, alignRight: 2, alignJustify: 3 },
            getSelection() { return { ParagraphFormat: format } },
            withUndo(name, action) { undo.push(name); action() }
        }
    })
    loadScript(sandbox, 'js/commands/layout.js')

    sandbox.GwLayout.indentFirstLine()
    assert.equal(format.Alignment, 3)
    assert.equal(format.CharacterUnitLeftIndent, 0)
    assert.equal(format.LeftIndent, 0)
    assert.equal(format.CharacterUnitFirstLineIndent, 2)

    sandbox.GwLayout.alignTop()
    assert.equal(format.Alignment, 3)
    assert.equal(format.CharacterUnitFirstLineIndent, 0)
    assert.equal(format.FirstLineIndent, 0)
    assert.equal(format.LeftIndent, 0)
    assert.equal(format.CharacterUnitLeftIndent, 0)

    sandbox.GwLayout.alignCenter()
    assert.equal(format.Alignment, 1)
    assert.equal(format.CharacterUnitFirstLineIndent, 0)
    assert.equal(format.LeftIndent, 0)

    sandbox.GwLayout.alignRight()
    assert.equal(format.Alignment, 2)
    assert.equal(format.CharacterUnitFirstLineIndent, 0)
    assert.deepEqual(undo, ['首行缩进2字符', '段落顶格', '居中', '右对齐'])
})

test('公文页面：应用边距、A4、固定行距和嵌入字体', () => {
    const normal = { Font: {} }
    const portrait = { SnapToGrid: true, LineSpacingRule: 0, LineSpacing: 0 }
    const landscape = { SnapToGrid: true, LineSpacingRule: 0, LineSpacing: 0 }
    const sections = [
        {
            PageSetup: {
                Orientation: 0, TopMargin: 0, BottomMargin: 0, LeftMargin: 0, RightMargin: 0,
                FooterDistance: 0, PageWidth: 0, PageHeight: 0, LayoutMode: -1
            },
            Range: { ParagraphFormat: portrait }
        },
        {
            PageSetup: {
                Orientation: 1, TopMargin: 0, BottomMargin: 0, LeftMargin: 0, RightMargin: 0,
                FooterDistance: 0, PageWidth: 0, PageHeight: 0, LayoutMode: -1
            },
            Range: { ParagraphFormat: landscape }
        }
    ]
    const doc = {
        Styles: { Item() { return normal } },
        Sections: { Count: sections.length, Item(index) { return sections[index - 1] } },
        EmbedTrueTypeFonts: false,
        SaveSubsetFonts: false
    }
    const app = {
        ActiveDocument: doc,
        MillimetersToPoints(value) { return value * 2 },
        CentimetersToPoints(value) { return value * 10 },
        UndoRecord: { StartCustomRecord() { }, EndCustomRecord() { } },
        StatusBar: ''
    }
    const stored = {
        page: {
            top: 37, bottom: 35, left: 28, right: 26, footer: 24.7,
            lineSpacing: 28, gongwenLayout: true, embedFonts: true, pageNumberMode: 'outside'
        },
        fonts: { body: { name: '仿宋', size: 16, bold: false, italic: false } },
        general: { latinFont: 'Times New Roman' }
    }
    const sandbox = createSandbox({
        localStorage: {
            getItem() { return JSON.stringify(stored) },
            setItem() { }
        },
        Application: app,
        document: { location: { toString() { return 'file:///tmp/index.html' } } }
    })
    loadScript(sandbox, 'js/settings.js')
    loadScript(sandbox, 'js/api.js')

    sandbox.GwApi.applyPageSetup({ gongwenLayout: true })

    assert.equal(normal.Font.NameFarEast, '仿宋')
    assert.equal(normal.Font.NameAscii, 'Times New Roman')
    assert.equal(normal.Font.Size, 16)
    assert.equal(sections[0].PageSetup.TopMargin, 74)
    assert.equal(sections[0].PageSetup.BottomMargin, 70)
    assert.equal(sections[0].PageSetup.LeftMargin, 56)
    assert.equal(sections[0].PageSetup.RightMargin, 52)
    assert.equal(sections[0].PageSetup.FooterDistance, 49.4)
    assert.equal(sections[0].PageSetup.PageWidth, 210)
    assert.equal(sections[0].PageSetup.PageHeight, 297)
    assert.equal(portrait.SnapToGrid, false)
    assert.equal(portrait.LineSpacingRule, 4)
    assert.equal(portrait.LineSpacing, 28)
    assert.equal(sections[1].PageSetup.PageWidth, 297)
    assert.equal(sections[1].PageSetup.PageHeight, 210)
    assert.equal(doc.EmbedTrueTypeFonts, true)
    assert.equal(doc.SaveSubsetFonts, true)

    sandbox.GwApi.applyPageSetup({ embedFonts: false })
    assert.equal(doc.EmbedTrueTypeFonts, false)
    assert.equal(doc.SaveSubsetFonts, false)
})

test('清理命令：删除空格按选区或全文选择查找范围', () => {
    const calls = []
    function createFind() {
        return {
            ClearFormatting() { },
            Replacement: { ClearFormatting() { } },
            Execute(...args) { calls.push(args) }
        }
    }
    const selection = { Characters: { Count: 5 }, Find: createFind() }
    const content = { Find: createFind() }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            getSelection() { return selection },
            getDocument() { return { Content: content } },
            getApp() { return app },
            hasSelection(target) {
                const current = target || selection
                if (typeof current.Type === 'number') return current.Type === 2
                return current.Characters.Count > 0
            },
            withUndo(name, action) { action() },
            withBulk(name, action) { action() }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.removeAllSpaces()
    assert.equal(calls.length, 4)
    assert.equal(calls[0][0], ' ')
    assert.equal(calls[0][7], 0)
    assert.equal(calls[1][0], '^t')
    assert.equal(calls[1][7], 0)
    assert.equal(calls[2][0], '　')
    assert.equal(calls[2][7], 0)
    assert.equal(calls[3][0], '\u00a0')
    assert.equal(calls[3][7], 0)

    calls.length = 0
    selection.Characters.Count = 0
    sandbox.GwClean.removeAllSpaces()
    assert.equal(calls.length, 4)
    calls.forEach(function (call) {
        assert.equal(call[7], 1)
    })
})

test('清理页眉水印：按页眉部件形状 id 删除，正文左上角图片保留', () => {
    const deleted = []
    function makeShape(id, storyLength) {
        return {
            ID: id,
            Type: 13,
            Top: 0,
            Left: 0,
            WrapFormat: { Type: 3 },
            Anchor: { Start: 0, End: 1, StoryLength: storyLength },
            Delete() { deleted.push(id) }
        }
    }
    // id=1 是页眉部件里的形状，id=2 是正文首段的浮动图片；两者的锚点字段都可以很“像页眉”。
    const items = [makeShape(1, 6), makeShape(2, 2)]
    const packageXml = '<pkg:package>' +
        '<pkg:part pkg:name="/word/header1.xml"><pkg:xmlData>' +
        '<w:hdr><w:p><w:r><w:drawing><wp:anchor wp:simplePos="0">' +
        '<wp:docPr id="1" name="页眉图片"/></wp:anchor></w:drawing></w:r></w:p></w:hdr>' +
        '</pkg:xmlData></pkg:part></pkg:package>'
    const messages = []
    const doc = {
        Content: { WordOpenXML: packageXml },
        Shapes: { Count: items.length, Item(index) { return items[index - 1] } },
        Sections: {
            Count: 1,
            Item() {
                return { Headers: { Item() { return { Shapes: { Count: 0 } } } } }
            }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            getDocument() { return doc },
            getApp() { return {} },
            withBulk(name, action) { action() },
            notify(message) { messages.push(message) }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.removeHeaderWatermark()
    assert.deepEqual(deleted, [1])
    assert.match(messages[0], /已删除 1 个页眉图形/)
})

test('清理命令：三种数字括号互转，非数字括号不动', () => {
    function run(method, text) {
        const replaced = []
        const messages = []
        const paragraph = { Range: { Text: text, Start: 10 } }
        const paragraphs = { Count: 1, Item() { return paragraph } }
        const doc = {
            Paragraphs: paragraphs,
            Content: { Start: 0, End: 100, Paragraphs: paragraphs },
            Range(start, end) {
                return {
                    set Text(value) { replaced.push([start, end, value]) }
                }
            }
        }
        const sandbox = createSandbox({
            GwApi: {
                getSelection() { return { Characters: { Count: 0 } } },
                getDocument() { return doc },
                hasSelection() { return false },
                withBulk(name, action) { action() },
                notify(message) { messages.push(message) }
            },
            confirm() { return true }
        })
        loadScript(sandbox, 'js/commands/clean.js')
        sandbox.GwClean[method]()
        return { replaced: replaced, messages: messages }
    }

    const six = run('convertBracketsToSix', '[2026]、【1】和[注]')
    assert.deepEqual(six.replaced, [
        [17, 20, '〔1〕'],
        [10, 16, '〔2026〕']
    ])
    assert.equal(six.messages.length, 0)

    const square = run('convertBracketsToSquare', '〔2026〕、[1]和[注]')
    assert.deepEqual(square.replaced, [
        [17, 20, '【1】'],
        [10, 16, '【2026】']
    ])

    const ascii = run('convertBracketsToAscii', '〔2026〕、【1】和[注]')
    assert.deepEqual(ascii.replaced, [
        [17, 20, '[1]'],
        [10, 16, '[2026]']
    ])

    const date = run('convertBracketsToSix', '[2026.12.09]')
    assert.equal(date.replaced.length, 1)
    assert.equal(date.replaced[0][2], '〔2026.12.09〕')

    const cnDate = run('convertBracketsToSix', '[2026年12月9日]')
    assert.equal(cnDate.replaced.length, 1)
    assert.equal(cnDate.replaced[0][2], '〔2026年12月9日〕')

    const longNumber = run('convertBracketsToSix', '[123456789]')
    assert.equal(longNumber.replaced.length, 0)
    assert.match(longNumber.messages[0], /未找到可转换的括号/)
})

test('编号互转：全文括号转圆圈优先走 XML 段落改写', () => {
    let planned = null
    let written = null
    const doc = { TrackRevisions: false, Content: { Text: '（1）和（2）' } }
    const sandbox = createSandbox({
        GwApi: {
            getSelection() { return { Characters: { Count: 0 } } },
            getDocument() { return doc },
            hasSelection() { return false },
            withBulk(name, action) { action() },
            notify() { },
            perfLog() { }
        },
        GwDocXml: {
            open() { return { documentNode: {} } },
            hasRiskyMarkup() { return false },
            rewriteRuns(session, planner) {
                planned = planner('（1）和（2）')
                return { count: planned.length, changes: planned.length, crossRun: false }
            },
            fullText() { return '①和②' },
            markDirty() { },
            write(session, expected, options) { written = { expected: expected, options: options } }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/commands/insert.js')

    sandbox.GwInsert.convertBracketsToCircled()

    assert.equal(JSON.stringify(planned.map(function (item) { return [item.start, item.end, item.text] })),
        JSON.stringify([[0, 3, '①'], [4, 7, '②']]))
    assert.equal(written.expected, '①和②')
    assert.equal(written.options.formatSample, 5)
})

test('文字规范：中英文加空格全文优先走 XML 段落改写', () => {
    let planned = null
    let written = null
    const sandbox = createSandbox({
        GwApi: {
            getSelection() { return { Characters: { Count: 0 } } },
            getDocument() { return { TrackRevisions: false } },
            hasSelection() { return false },
            withBulk(name, action) { action() },
            notify() { },
            perfLog() { }
        },
        GwDocXml: {
            open() { return { documentNode: {} } },
            hasRiskyMarkup() { return false },
            rewriteRuns(session, planner) {
                planned = planner('中文ABC测试')
                return { count: planned.length, changes: planned.length, crossRun: false }
            },
            fullText() { return '中文 ABC 测试' },
            markDirty() { },
            write(session, expected, options) { written = { expected: expected, options: options } }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.addSpaceBetweenChineseAndLatin()

    assert.equal(JSON.stringify(planned.map(function (item) { return [item.start, item.end, item.text] })),
        JSON.stringify([[2, 2, ' '], [5, 5, ' ']]))
    assert.equal(written.expected, '中文 ABC 测试')
    assert.equal(written.options.formatSample, 5)
})

test('自定义替换：规则列表可为空，通配符规则可执行', () => {
    function run(settings) {
        const calls = []
        const messages = []
        const find = {
            ClearFormatting() { },
            Replacement: { ClearFormatting() { } },
            Execute() { calls.push(Array.prototype.slice.call(arguments)); return true }
        }
        const doc = { Content: { Text: '[2026]...', Find: find } }
        const sandbox = createSandbox({
            GwApi: {
                getSelection() { return { Characters: { Count: 0 } } },
                getDocument() { return doc },
                getSettings() { return settings },
                hasSelection() { return false },
                withBulk(name, action) { action() },
                notify(message) { messages.push(message) }
            },
            confirm() { return true }
        })
        loadScript(sandbox, 'js/commands/clean.js')
        const result = sandbox.GwClean.autoReplace()
        return { calls: calls, messages: messages, result: result }
    }

    const empty = run({ replaceRules: [] })
    assert.equal(empty.calls.length, 0)
    assert.deepEqual(empty.messages, [])
    assert.equal(empty.result.total, 0)
    assert.equal(empty.result.hits, 0)

    const custom = run({ replaceRules: ['[2026] => 〔2026〕'] })
    assert.equal(custom.calls.length, 1)
    assert.equal(custom.calls[0][0], '[2026]')
    assert.equal(custom.calls[0][9], '〔2026〕')
    assert.equal(custom.result.total, 1)
    assert.equal(custom.result.hits, 1)
    assert.equal(custom.result.selectionOnly, false)

    const wildcard = run({ replaceRules: ['* \\[([0-9]{1,8})\\] => 〔\\1〕'] })
    assert.equal(wildcard.calls.length, 1)
    assert.equal(wildcard.calls[0][0], '\\[([0-9]{1,8})\\]')
    assert.equal(wildcard.calls[0][3], true)
    assert.equal(wildcard.calls[0][9], '〔\\1〕')

    // 分隔符后只吃掉一个空格，替换内容里的空格要保留
    const space = run({ replaceRules: ['[2026] =>' + '  '] })
    assert.equal(space.calls[0][9], ' ')
})

test('清理命令：幽灵字符按连续区间批量删除', () => {
    const deletes = []
    const paragraph = { Range: { Text: 'a\u200B\u200Bb', Start: 10 } }
    const doc = {
        Paragraphs: { Count: 1, Item() { return paragraph } },
        Range(start, end) {
            return { Delete() { deletes.push([start, end]) } }
        }
    }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            getDocument() { return doc },
            getApp() { return app },
            withUndo(name, action) { action() },
            withBulk(name, action) { action() }
        }
    })
    loadScript(sandbox, 'js/commands/quick.js')

    sandbox.GwQuick.removeGhostChars()

    assert.deepEqual(deletes, [[11, 13]])
    assert.match(app.StatusBar, /已删除 2 个幽灵字符/)
})

test('中英文去空格：连续空格按整段删除', () => {
    const deleted = []
    const text = '中文   abc'
    const doc = {
        Content: { Start: 0, Text: text },
        Range(start, end) {
            return {
                set Text(value) {
                    deleted.push([start, end, value])
                }
            }
        }
    }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            getSelection() { return { Characters: { Count: 0 } } },
            getDocument() { return doc },
            getApp() { return app },
            hasSelection() { return false },
            withBulk(name, action) { action() }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.removeSpaceBetweenChineseAndLatin()

    assert.deepEqual(deleted, [[2, 5, '']])
    assert.equal(app.StatusBar, '')
})


test('页码清理：只删除 PAGE 域和残留破折号', () => {
    const deletedFields = []
    const deletedRanges = []

    const dashRange = {
        Text: '— —',
        Start: 30,
        End: 35,
        SetRange(start, end) {
            this.Start = start
            this.End = end
        },
        Delete() {
            deletedRanges.push([this.Start, this.End])
        }
    }
    const fields = {
        Count: 2,
        Item(index) {
            if (index === 1) {
                return {
                    Type: 33,
                    Code: { Text: 'PAGE', Start: 20 },
                    Result: { End: 24 },
                    Delete() { deletedFields.push('PAGE') }
                }
            }
            return { Type: 88, Code: { Text: 'HYPERLINK' } }
        }
    }
    dashRange.Fields = fields
    const paragraph = { Range: dashRange }
    const footer = {
        Range: {
            Fields: fields,
            Paragraphs: { Count: 1, Item() { return paragraph } }
        }
    }
    const section = {
        Footers: {
            Item(index) {
                if (index !== 1) throw new Error('没有更多页脚')
                return footer
            }
        }
    }
    const doc = {
        Sections: { Count: 1, Item() { return section } }
    }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { fieldPage: 33 },
            getDocument() { return doc },
            getApp() { return app },
            withUndo(name, action) { action() }
        },
        GwSettings: { get() { return { fonts: {} } } }
    })
    loadScript(sandbox, 'js/commands/pagenumber.js')

    sandbox.GwPageNumber.remove()

    assert.deepEqual(deletedFields, ['PAGE'])
    assert.deepEqual(deletedRanges, [[30, 34]])
    assert.equal(app.StatusBar, '')
})

test('外侧页码：奇数页与首页靠右，偶数页靠左', () => {
    const alignments = {}

    function makeFooter(index) {
        const paragraphFormat = {}
        Object.defineProperty(paragraphFormat, 'Alignment', {
            get() { return alignments[index] },
            set(value) { alignments[index] = value }
        })
        const fields = []
        const range = {
            Start: 0,
            End: 10,
            ParagraphFormat: paragraphFormat,
            Font: {},
            Fields: {
                get Count() { return fields.length },
                Item(fieldIndex) { return fields[fieldIndex - 1] },
                Add() {
                    fields.push({ Type: 33, Code: { Text: 'PAGE \\* Arabic' }, Result: { End: 0 } })
                }
            },
            SetRange(start, end) {
                this.Start = start
                this.End = end
            },
            InsertAfter(text) {
                this.End += String(text).length
            }
        }
        return { Range: range, LinkToPrevious: false }
    }

    const footers = { 1: makeFooter(1), 2: makeFooter(2), 3: makeFooter(3) }
    const section = {
        PageSetup: {},
        Footers: {
            Item(index) {
                if (!footers[index]) throw new Error('没有更多页脚')
                return footers[index]
            }
        }
    }
    const doc = {
        PageSetup: {},
        ComputeStatistics() { return 2 },
        Sections: { Count: 1, Item() { return section } }
    }
    const app = { StatusBar: '' }
    const settings = {
        page: { pageNumberMode: 'outside' },
        fonts: { pageNumber: { name: '宋体', size: 14, bold: false, italic: false } }
    }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { fieldPage: 33 },
            getDocument() { return doc },
            getApp() { return app },
            withUndo(name, action) { action() },
            showError() { throw new Error('不应触发页码校验失败') }
        },
        GwSettings: {
            get() { return settings },
            save() { }
        }
    })
    loadScript(sandbox, 'js/commands/pagenumber.js')

    sandbox.GwPageNumber.addOutside()

    assert.equal(alignments[1], 2)
    assert.equal(alignments[2], 2)
    assert.equal(alignments[3], 0)
    assert.equal(app.StatusBar, '')
})

test('公章：每节页眉盖章跳过链接页眉', () => {
    const added = []
    const app = {
        FileSystem: { Exists(path) { return path === 'seal.png' } },
        CentimetersToPoints(value) { return value * 10 },
        ScreenUpdating: true,
        StatusBar: ''
    }
    function createShape() {
        return {
            WrapFormat: {},
            LockAspectRatio: 0,
            Width: 0,
            Height: 0,
            Left: 0,
            Top: 0,
            ZOrder() { }
        }
    }
    const headers = [
        {
            LinkToPrevious: false,
            Shapes: {
                AddPicture(path, link) {
                    added.push({ path: path, link: link })
                    return createShape()
                }
            }
        },
        {
            LinkToPrevious: true,
            Shapes: {
                AddPicture(path, link) {
                    added.push({ path: path, link: link })
                    return createShape()
                }
            }
        }
    ]
    const sections = headers.map(function (header) {
        return {
            PageSetup: { PageWidth: 595, PageHeight: 842, RightMargin: 73, BottomMargin: 99 },
            Headers: { Item() { return header } }
        }
    })
    const doc = { Sections: { Count: sections.length, Item(index) { return sections[index - 1] } } }
    const sandbox = createSandbox({
        GwApi: {
            getDocument() { return doc },
            getApp() { return app },
            withUndo(name, action) { action() },
            withBulk(name, action) { action() }
        },
        GwSettings: { get() { return { seal: {} } } }
    })
    loadScript(sandbox, 'js/commands/seal.js')

    const ok = sandbox.GwSeal.insertSeal({
        path: 'seal.png',
        mode: 'embed',
        size: 4.2,
        position: 'bottom-right',
        offsetX: 0,
        offsetY: 0,
        everyPage: true
    })

    assert.equal(ok, true)
    assert.equal(added.length, 1)
    assert.deepEqual(added[0], { path: 'seal.png', link: false })
    assert.equal(app.StatusBar, '')
})

test('字体替换：单字符选区只处理选区', () => {
    let selectionFind = 0
    let documentFind = 0
    function createFind(counter) {
        return {
            Font: {},
            Replacement: { Font: {}, ClearFormatting() { } },
            ClearFormatting() { },
            Execute() { counter() }
        }
    }
    const selection = { Type: 2, Characters: { Count: 1 }, Find: createFind(function () { selectionFind++ }) }
    const content = { Find: createFind(function () { documentFind++ }) }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { selectionNormal: 2 },
            getSelection() { return selection },
            getDocument() { return { Content: content } },
            getApp() { return app },
            hasSelection(target) { return target.Type === 2 },
            withBulk(name, action) { action() }
        }
    })
    loadScript(sandbox, 'js/commands/format.js')

    sandbox.GwFormat.fontSwitch('仿宋', '黑体')

    assert.equal(selectionFind, 1)
    assert.equal(documentFind, 0)
})

test('选区判定：单字符选区仍算选中', () => {
    const sandbox = createSandbox({})
    loadScript(sandbox, 'js/api.js')

    assert.equal(sandbox.GwApi.hasSelection({ Type: 2, Characters: { Count: 1 } }), true)
    assert.equal(sandbox.GwApi.hasSelection({ Type: 1, Characters: { Count: 1 } }), false)
})

test('标题编号：跨级套用会清除旧手工编号', () => {
    const deletions = []
    const applied = []
    const listLevel = { Font: {} }
    const template = { Name: 'XKL_GW_HEADING_L1', ListLevels: { Item() { return listLevel } } }
    const range = {
        Paragraphs: null,
        ListFormat: { RemoveNumbers() { }, ApplyListTemplate() { } }
    }
    const paragraph = {
        Range: {
            Text: '（一）工作目标\r',
            Start: 100,
            Font: {},
            ListFormat: {
                ListString: '',
                ListType: 0,
                RemoveNumbers() { },
                ApplyListTemplate(template, continueList) {
                    applied.push({ template: template, continueList: continueList })
                }
            }
        },
        Format: {},
        OutlineLevel: 10,
        Alignment: 0
    }
    range.Paragraphs = { Count: 1, Item() { return paragraph } }
    const doc = {
        ListTemplates: { Count: 0, Add() { return template } },
        Range(start, end) {
            return { Delete() { deletions.push([start, end]) } }
        }
    }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { trailingNone: 2 },
            FONTS: { title1: { name: '黑体', size: 16, bold: false, italic: false } },
            getDocument() { return doc },
            getApp() { return app },
            getSelection() { return { Range: range } },
            withBulk(name, action) { action() },
            setRangeFont(font, value) {
                font.Name = value.name
                font.NameFarEast = value.name
                font.Size = value.size
            }
        }
    })
    loadScript(sandbox, 'js/commands/heading.js')

    sandbox.GwHeading.setLevel(1)

    assert.deepEqual(deletions, [[100, 103]])
    assert.equal(listLevel.NumberFormat, '%1、')
    assert.equal(paragraph.Alignment, 3)
    assert.equal(applied.length, 1)
    assert.equal(applied[0].template.Name, 'XKL_GW_HEADING_L1')
    assert.equal(applied[0].continueList, false)
})

test('分级标题：多段选择整段套用列表模板连续编号并保留已有编号', () => {
    const deletions = []
    const applied = []
    const removed = []
    const listLevel = { Font: {}, StartAt: 1 }
    const template = { Name: 'XKL_GW_HEADING_L1', ListLevels: { Item() { return listLevel } } }
    function record(source) {
        return function (tpl, continueList) {
            applied.push({ source: source, template: tpl.Name, continueList: continueList, startAt: listLevel.StartAt })
        }
    }
    function makeParagraph(text, start, end, outline, listType, listValue) {
        const range = {
            Text: text,
            Start: start,
            End: end,
            Font: {},
            ListFormat: {
                ListString: '',
                ListType: listType || 0,
                ListValue: listValue || 0,
                RemoveNumbers() { removed.push(text) },
                ApplyListTemplate: record(text)
            }
        }
        return { Range: range, Format: {}, OutlineLevel: outline || 10, Alignment: 0 }
    }
    const paragraphs = [
        makeParagraph('一、甲\r', 0, 4),
        makeParagraph('乙正文\r', 4, 9),
        makeParagraph('已有编号标题\r', 9, 16, 2, 1, 2),
        makeParagraph('1.丙\r', 16, 20)
    ]
    const doc = {
        ListTemplates: {
            Count: 1,
            Item() { return template }
        },
        Range(start, end) {
            return {
                Delete() { deletions.push([start, end]) },
                ListFormat: { ApplyListTemplate: record('range:' + start + '-' + end) }
            }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { trailingNone: 2 },
            FONTS: { title1: { name: '黑体', size: 16, bold: false, italic: false } },
            getDocument() { return doc },
            getApp() { return { StatusBar: '' } },
            getSelection() {
                return { Range: { Paragraphs: { Count: paragraphs.length, Item(index) { return paragraphs[index - 1] } } } }
            },
            withBulk(name, action) { action() },
            setRangeFont(font, value) {
                font.Name = value.name
                font.NameFarEast = value.name
                font.Size = value.size
                font.Bold = value.bold ? 1 : 0
                font.Italic = value.italic ? 1 : 0
            }
        }
    })
    loadScript(sandbox, 'js/commands/heading.js')

    sandbox.GwHeading.setLevel(1)

    assert.deepEqual(deletions, [[16, 18], [0, 2]])
    assert.deepEqual(applied, [
        { source: 'range:0-9', template: 'XKL_GW_HEADING_L1', continueList: false, startAt: 1 },
        { source: '1.丙\r', template: 'XKL_GW_HEADING_L1', continueList: false, startAt: 3 }
    ])
    assert.deepEqual(removed, [])
    assert.equal(listLevel.StartAt, 1)
    paragraphs.forEach(function (paragraph) {
        assert.equal(paragraph.OutlineLevel, 2)
        assert.equal(paragraph.Alignment, 3)
        assert.equal(paragraph.Range.Font.Name, '黑体')
    })
})

test('分级标题：已选段落全是断开的一号自动编号时重排连续编号', () => {
    const applied = []
    const removed = []
    const listLevel = { Font: {}, StartAt: 1 }
    const template = { Name: 'XKL_GW_HEADING_L1', ListLevels: { Item() { return listLevel } } }
    function makeParagraph(text, start, end) {
        return {
            Range: {
                Text: text,
                Start: start,
                End: end,
                Font: {},
                ListFormat: {
                    ListString: '一、',
                    ListType: 1,
                    ListValue: 1,
                    RemoveNumbers() { removed.push(text) },
                    ApplyListTemplate(tpl, continueList) {
                        applied.push({ text: text, template: tpl.Name, continueList: continueList, startAt: listLevel.StartAt })
                    }
                }
            },
            Format: {},
            OutlineLevel: 2,
            Alignment: 0
        }
    }
    const paragraphs = [
        makeParagraph('甲\r', 0, 4),
        makeParagraph('乙\r', 4, 8),
        makeParagraph('丙\r', 8, 12)
    ]
    const doc = {
        ListTemplates: { Count: 1, Item() { return template } },
        Range(start, end) {
            return {
                Delete() { },
                ListFormat: {
                    ApplyListTemplate(tpl, continueList) {
                        applied.push({ text: 'range:' + start + '-' + end, template: tpl.Name, continueList: continueList, startAt: listLevel.StartAt })
                    }
                }
            }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { trailingNone: 2 },
            FONTS: { title1: { name: '黑体', size: 16, bold: false, italic: false } },
            getDocument() { return doc },
            getApp() { return { StatusBar: '' } },
            getSelection() {
                return { Range: { Paragraphs: { Count: paragraphs.length, Item(index) { return paragraphs[index - 1] } } } }
            },
            withBulk(name, action) { action() },
            setRangeFont(font, value) {
                font.Name = value.name
                font.NameFarEast = value.name
                font.Size = value.size
                font.Bold = value.bold ? 1 : 0
                font.Italic = value.italic ? 1 : 0
            }
        }
    })
    loadScript(sandbox, 'js/commands/heading.js')

    sandbox.GwHeading.setLevel(1)

    assert.deepEqual(removed, ['甲\r', '乙\r', '丙\r'])
    assert.deepEqual(applied, [
        { text: 'range:0-12', template: 'XKL_GW_HEADING_L1', continueList: false, startAt: 1 }
    ])
})

test('分级标题：单段套用接续前一个同级自动编号', () => {
    const applied = []
    const listLevel = { Font: {}, StartAt: 1 }
    const template = { Name: 'XKL_GW_HEADING_L2', ListLevels: { Item() { return listLevel } } }
    const previous = {
        Range: {
            Text: '（二）上一条\r',
            Start: 0,
            ListFormat: { ListString: '（二）', ListType: 1, ListValue: 2 }
        },
        OutlineLevel: 3
    }
    const paragraph = {
        Range: {
            Text: '新标题\r',
            Start: 20,
            End: 24,
            Font: {},
            ListFormat: {
                ListString: '',
                ListType: 0,
                ListValue: 0,
                RemoveNumbers() { },
                ApplyListTemplate(tpl, continueList) {
                    applied.push({ template: tpl.Name, continueList: continueList, startAt: listLevel.StartAt })
                }
            }
        },
        Format: {},
        OutlineLevel: 10,
        Alignment: 0,
        Previous() { return previous }
    }
    const doc = {
        ListTemplates: { Count: 1, Item() { return template } },
        Range() { return { Delete() { } } }
    }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { trailingNone: 2 },
            FONTS: { title2: { name: '楷体', size: 16, bold: false, italic: false } },
            getDocument() { return doc },
            getApp() { return { StatusBar: '' } },
            withBulk(name, action) { action() },
            setRangeFont(font, value) {
                font.Name = value.name
                font.NameFarEast = value.name
                font.Size = value.size
                font.Bold = value.bold ? 1 : 0
                font.Italic = value.italic ? 1 : 0
            }
        }
    })
    loadScript(sandbox, 'js/commands/heading.js')

    sandbox.GwHeading.applyToRange({ Paragraphs: { Count: 1, Item() { return paragraph } } }, 2)

    assert.deepEqual(applied, [{ template: 'XKL_GW_HEADING_L2', continueList: false, startAt: 3 }])
    assert.equal(listLevel.StartAt, 1)
})

test('标题编号修正：统一手工编号并跳过自动编号', () => {
    const cases = [
        { text: '(一)测试', list: '', type: 0 },
        { text: '（一）、测试', list: '', type: 0 },
        { text: '1、测试', list: '', type: 0 },
        { text: '1。测试', list: '', type: 0 },
        { text: '(1)测试', list: '', type: 0 },
        { text: '（1）、测试', list: '', type: 0 },
        { text: '一.测试', list: '', type: 0 },
        { text: '（一）已正确', list: '', type: 0 },
        { text: '1.已正确', list: '', type: 0 },
        { text: '（1）已正确', list: '', type: 0 },
        { text: '3.5亿元资金', list: '', type: 0 },
        { text: '一、已正确', list: '', type: 0 },
        { text: '（一）自动编号', list: '1.', type: 1 },
        { text: '(二)空白列表号', list: ' ', type: 0 }
    ]
    const paragraphs = cases.map(function (item, index) {
        return {
            Range: {
                Text: item.text,
                Start: index * 100,
                ListFormat: { ListString: item.list, ListType: item.type }
            }
        }
    })
    const replacements = []
    const app = { StatusBar: '' }
    const doc = {
        Paragraphs: { Count: paragraphs.length, Item(index) { return paragraphs[index - 1] } },
        Range(start) {
            return { set Text(value) { replacements.push({ start: start, value: value }) } }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            getDocument() { return doc },
            getApp() { return app },
            withUndo(name, action) { action() },
            withBulk(name, action) { action() }
        }
    })
    loadScript(sandbox, 'js/commands/heading.js')

    sandbox.GwHeading.correctNumbers()

    const values = replacements.map(function (item) { return item.value }).sort()
    assert.deepEqual(values, ['（一）', '（一）', '（二）', '（1）', '（1）', '一、', '1.', '1.'].sort())
    assert.equal(replacements.length, 8)
    assert.equal(app.StatusBar, '')
})

test('标题编号：自动编号字体字号跟随标题设置', () => {
    const listLevel = { Font: {} }
    const template = { Name: 'XKL_GW_HEADING_L2', ListLevels: { Item() { return listLevel } } }
    const range = {
        Start: 0,
        Text: '标题\r',
        Font: {},
        ListFormat: { ListString: '', RemoveNumbers() { }, ApplyListTemplate() { }, ListTemplate: template },
        Paragraphs: null
    }
    const paragraph = {
        Range: range,
        Format: {},
        OutlineLevel: 10,
        Alignment: 0
    }
    range.Paragraphs = { Count: 1, Item() { return paragraph } }
    const doc = {
        ListTemplates: { Count: 0, Add() { return template } },
        Range() { return { Delete() { } } }
    }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { trailingNone: 2 },
            FONTS: { title2: { name: '楷体', size: 16, bold: false, italic: false } },
            getDocument() { return doc },
            getApp() { return app },
            getSelection() { return { Range: range } },
            withUndo(name, action) { action() },
            withBulk(name, action) { action() },
            setRangeFont(font, value) {
                font.Name = value.name
                font.NameFarEast = value.name
                font.Size = value.size
                font.Bold = value.bold ? 1 : 0
                font.Italic = value.italic ? 1 : 0
            }
        }
    })
    loadScript(sandbox, 'js/commands/heading.js')

    sandbox.GwHeading.setLevel(2)

    assert.equal(listLevel.Font.Name, '楷体')
    assert.equal(listLevel.Font.NameFarEast, '楷体')
    assert.equal(listLevel.Font.Size, 16)
    assert.equal(listLevel.NumberFormat, '（%1）')
    assert.equal(range.Font.Name, '楷体')
    assert.equal(range.Font.Size, 16)

    listLevel.Font = {}
    sandbox.GwHeading.syncAutoNumberFont(paragraph, 2)
    assert.equal(listLevel.Font.Name, '楷体')
    assert.equal(listLevel.Font.Size, 16)
})

test('标题升级降级：手工编号同步目标级别字体与段落格式', () => {
    const font = { Name: '', NameFarEast: '', Size: 0, Bold: 0, Italic: 0 }
    const paragraph = {
        Range: { Text: '一、工作目标\r', Start: 100, Font: font },
        Format: {},
        OutlineLevel: 2,
        Alignment: 0,
        CharacterUnitLeftIndent: 2,
        LeftIndent: 20,
        CharacterUnitFirstLineIndent: 0
    }
    const doc = {
        Range(start, end) {
            return {
                set Text(value) {
                    const length = end - start
                    paragraph.Range.Text = value + paragraph.Range.Text.slice(length)
                }
            }
        }
    }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { trailingNone: 2 },
            FONTS: {
                title1: { name: '黑体', size: 16, bold: false, italic: false },
                title2: { name: '楷体', size: 16, bold: false, italic: false }
            },
            getDocument() { return doc },
            getApp() { return app },
            getSelection() { return { Paragraphs: { Count: 1, Item() { return paragraph } } } },
            withBulk(name, action) { action() },
            setRangeFont(font, value) {
                font.Name = value.name
                font.NameFarEast = value.name
                font.Size = value.size
                font.Bold = value.bold ? 1 : 0
                font.Italic = value.italic ? 1 : 0
            }
        }
    })
    loadScript(sandbox, 'js/commands/heading.js')

    sandbox.GwHeading.demote()
    assert.equal(paragraph.Range.Text, '（一）工作目标\r')
    assert.equal(font.Name, '楷体')
    assert.equal(font.Size, 16)
    assert.equal(paragraph.OutlineLevel, 3)
    assert.equal(paragraph.Alignment, 3)
    assert.equal(paragraph.CharacterUnitLeftIndent, 0)
    assert.equal(paragraph.LeftIndent, 0)
    assert.equal(paragraph.CharacterUnitFirstLineIndent, 2)

    sandbox.GwHeading.promote()
    assert.equal(paragraph.Range.Text, '一、工作目标\r')
    assert.equal(font.Name, '黑体')
    assert.equal(font.Size, 16)
    assert.equal(paragraph.OutlineLevel, 2)
})

test('标题升级降级：混选自动编号与手工编号按各自级别调整', () => {
    const manualFont = { Name: '', NameFarEast: '', Size: 0, Bold: 0, Italic: 0 }
    const autoFont = { Name: '', NameFarEast: '', Size: 0, Bold: 0, Italic: 0 }
    const manualParagraph = {
        Range: { Text: '一、手工标题\r', Start: 100, Font: manualFont },
        Format: {},
        OutlineLevel: 2,
        Alignment: 0,
        CharacterUnitLeftIndent: 2,
        LeftIndent: 20,
        CharacterUnitFirstLineIndent: 0
    }
    const applied = []
    const listLevel = { Font: {} }
    const templates = []
    const autoRange = {
        Start: 200,
        Text: '自动标题\r',
        Font: autoFont,
        ListFormat: {
            ListString: '',
            ListType: 1,
            RemoveNumbers() { },
            ApplyListTemplate(template, continueList) {
                applied.push({ template: template, continueList: continueList })
            },
            ListTemplate: null
        },
        Paragraphs: null
    }
    const autoParagraph = {
        Range: autoRange,
        Format: {},
        OutlineLevel: 3,
        Alignment: 0,
        CharacterUnitLeftIndent: 2,
        LeftIndent: 20,
        CharacterUnitFirstLineIndent: 0
    }
    autoRange.Paragraphs = { Count: 1, Item() { return autoParagraph } }
    const paragraphs = [manualParagraph, autoParagraph]
    const doc = {
        ListTemplates: {
            Count: 0,
            Add(keep, name) {
                const template = { Name: name, ListLevels: { Item() { return listLevel } } }
                templates.push(template)
                return template
            }
        },
        Range(start, end) {
            return {
                set Text(value) {
                    const length = end - start
                    manualParagraph.Range.Text = value + manualParagraph.Range.Text.slice(length)
                }
            }
        }
    }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { trailingNone: 2 },
            FONTS: {
                title1: { name: '黑体', size: 16, bold: false, italic: false },
                title2: { name: '楷体', size: 16, bold: false, italic: false },
                title3: { name: '仿宋_GB2312', size: 15, bold: false, italic: false }
            },
            getDocument() { return doc },
            getApp() { return app },
            getSelection() {
                return { Paragraphs: { Count: paragraphs.length, Item(index) { return paragraphs[index - 1] } } }
            },
            withBulk(name, action) { action() },
            setRangeFont(font, value) {
                font.Name = value.name
                font.NameFarEast = value.name
                font.Size = value.size
                font.Bold = value.bold ? 1 : 0
                font.Italic = value.italic ? 1 : 0
            }
        }
    })
    loadScript(sandbox, 'js/commands/heading.js')

    sandbox.GwHeading.demote()

    assert.equal(manualParagraph.Range.Text, '（一）手工标题\r')
    assert.equal(manualFont.Name, '楷体')
    assert.equal(manualParagraph.OutlineLevel, 3)

    assert.equal(autoFont.Name, '仿宋_GB2312')
    assert.equal(autoFont.Size, 15)
    assert.equal(autoParagraph.OutlineLevel, 4)
    assert.equal(listLevel.NumberFormat, '%1.')
    assert.equal(applied.length, 1)
    assert.equal(applied[0].template.Name, 'XKL_GW_HEADING_L3')
    assert.equal(applied[0].continueList, false)
})

test('标题升级降级：到达最高或最低级别时统一提示', () => {
    const levelOne = {
        Range: { Text: '一、标题\r', Start: 100 },
        Format: {},
        OutlineLevel: 2
    }
    const levelFour = {
        Range: {
            Text: '标题\r',
            Start: 200,
            ListFormat: { ListString: '', ListType: 1, RemoveNumbers() { } }
        },
        Format: {},
        OutlineLevel: 5
    }
    const selection = { Paragraphs: { Count: 1, Item() { return levelOne } } }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { trailingNone: 2 },
            FONTS: { title1: { name: '黑体', size: 16 }, title4: { name: '仿宋', size: 16 } },
            getDocument() { return {} },
            getApp() { return app },
            getSelection() { return selection },
            withBulk(name, action) { action() }
        }
    })
    loadScript(sandbox, 'js/commands/heading.js')

    sandbox.GwHeading.promote()
    assert.equal(app.StatusBar, '当前已是1级标题')

    app.StatusBar = ''
    selection.Paragraphs = { Count: 1, Item() { return levelFour } }
    sandbox.GwHeading.demote()
    assert.equal(app.StatusBar, '当前已是4级标题')
})

test('编号互转：圆圈编号转回括号编号', () => {
    const texts = ['①测试', '第⑳项', '没有编号', '（1）已有']
    const paragraphs = texts.map(function (text, index) {
        return { Range: { Text: text, Start: index * 100 } }
    })
    const replacements = []
    const app = { StatusBar: '' }
    const doc = {
        Content: {
            Start: 0,
            End: 1000,
            Paragraphs: { Count: paragraphs.length, Item(index) { return paragraphs[index - 1] } }
        },
        Range(start) {
            return { set Text(value) { replacements.push({ start: start, value: value }) } }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            getSelection() { return { Characters: { Count: 0 } } },
            getDocument() { return doc },
            getApp() { return app },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            withBulk(name, action) { action() }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/commands/insert.js')

    sandbox.GwInsert.convertCircledToBrackets()

    const values = replacements.map(function (item) { return item.value }).sort()
    assert.deepEqual(values, ['（1）', '（20）'])
    assert.equal(app.StatusBar, '')
})

test('清理向导：批量执行只包裹一次并汇总失败', () => {
    const calls = []
    const warnings = []
    let bulkCount = 0
    const sandbox = createSandbox({
        GwApi: {
            withBulk(name, action) { bulkCount++; calls.push(name); action() },
            showError() { }
        },
        console: { log() {}, warn() { warnings.push(true) } }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.removeAllSpaces = function () { calls.push('a') }
    sandbox.GwClean.fail = function () { throw new Error('x') }

    const result = sandbox.GwClean.runBatch(['removeAllSpaces', 'fail', 'notExist'])
    assert.equal(result.done, 1)
    assert.equal(result.failed, 2)
    assert.equal(bulkCount, 1)
    assert.deepEqual(calls, ['批量清理', 'a'])
    assert.equal(warnings.length, 1)
    assert.equal(result.errors.length, 2)
    assert.equal(result.errors[0].name, 'fail')
    assert.equal(result.errors[0].message, 'x')
    assert.equal(result.errors[1].name, 'notExist')
})

test('版记：按国标版心宽156mm、28.5pt行高、上下边线1pt', () => {
    const borders = {}
    const table = {
        PreferredWidth: 0,
        Rows: { Height: 0, RelativeVerticalPosition: 0, VerticalPosition: 0, Alignment: 0 },
        Borders: { Item(type) { borders[type] = {}; return borders[type] } },
        Select() { }
    }
    const selection = {
        Range: {},
        Cells: {},
        PageSetup: { PageWidth: 595.3, LeftMargin: 79.4, RightMargin: 73.7, Gutter: 0 }
    }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { lineStyleSingle: 1, lineWidth100pt: 8, alignCenter: 1 },
            FONTS: { foot: {} },
            getSelection() { return selection },
            getDocument() { return { Tables: { Add() { return table } } } },
            withBulk(name, action) { action() },
            setFont() { }
        }
    })
    loadScript(sandbox, 'js/commands/insert.js')
    sandbox.GwInsert.insertSingleFootTable()

    assert.equal(table.PreferredWidth, 442.2)
    assert.equal(table.Rows.Height, 28.5)
    assert.equal(table.Rows.VerticalPosition, -999997)
    assert.equal(table.Rows.Alignment, 1)
    assert.equal(borders[-1].LineWidth, 8)
    assert.equal(borders[-3].LineWidth, 8)
})

test('版记：非标准页边距时表格随当前版心宽度适配', () => {
    const table = {
        PreferredWidth: 0,
        Rows: { Height: 0, RelativeVerticalPosition: 0, VerticalPosition: 0, Alignment: 0 },
        Borders: { Item() { return {} } },
        Select() { }
    }
    const selection = {
        Range: {},
        Cells: {},
        PageSetup: { PageWidth: 595.3, LeftMargin: 90.7, RightMargin: 90.7, Gutter: 0 }
    }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { lineStyleSingle: 1, lineWidth100pt: 8, alignCenter: 1 },
            FONTS: { foot: {} },
            getSelection() { return selection },
            getDocument() { return { Tables: { Add() { return table } } } },
            withBulk(name, action) { action() },
            setFont() { }
        }
    })
    loadScript(sandbox, 'js/commands/insert.js')
    sandbox.GwInsert.insertSingleFootTable()
    assert.equal(Math.round(table.PreferredWidth * 10) / 10, 413.9)
})

test('对象转换：图片转浮动统计失败数量', () => {
    const shapes = [
        { ConvertToShape() { throw new Error('失败') } },
        { ConvertToShape() { return { WrapFormat: {} } } }
    ]
    const inlineShapes = {
        Count: shapes.length,
        Item(index) { return shapes[index - 1] }
    }
    const app = { StatusBar: '' }
    const sandbox = createSandbox({
        GwApi: {
            getDocument() { return { InlineShapes: inlineShapes } },
            getApp() { return app },
            withBulk(name, action) { action() }
        },
        confirm() { return true },
        console: { warn() { } }
    })
    loadScript(sandbox, 'js/commands/objects.js')
    sandbox.GwObjects.imagesToFloating()

    assert.match(app.StatusBar, /已转换 1 张，1 张失败/)
})

test('清理向导：空段落承载分节符时不删除、不写回', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        '<w:p><w:r><w:t>第一节</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>' +
        '<w:p><w:r><w:t>第二节</w:t></w:r></w:p>' +
        '</w:body></w:document>'
    const writes = []
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: '第一节\r第二节\r',
            InsertXML(xml) { writes.push(xml) }
        },
        Paragraphs: { Count: 200, Item(i) { return { Range: { Text: '' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 2 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.runBatch(['removeEmptyLines'])
    assert.equal(result.viaXml, true)
    assert.equal(writes.length, 0)
})

test('清理向导：只含符号的空段落不删除', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        '<w:p><w:r><w:sym w:font="Wingdings" w:char="F0A8"/></w:r></w:p>' +
        '<w:p><w:r><w:t>正文</w:t></w:r></w:p>' +
        '</w:body></w:document>'
    const writes = []
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: '正文\r',
            InsertXML(xml) { writes.push(xml) }
        },
        Paragraphs: { Count: 200, Item(i) { return { Range: { Text: '' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.runBatch(['removeEmptyLines'])
    assert.equal(result.viaXml, true)
    assert.equal(writes.length, 0)
})

test('标点英转中：单项走 XML 并写回', () => {    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        '<w:p><w:r><w:t>中文,Test.测试</w:t></w:r></w:p>' +
        '</w:body></w:document>'
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: '中文,Test.测试\r',
            InsertXML() { this.Text = '中文，Test。测试\r' }
        },
        Paragraphs: { Count: 200, Item() { return { Range: { Text: '中文，Test。测试\r' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const messages = []
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            notify(message) { messages.push(message) },
            notifyQuick(message) { messages.push(message) },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.punctuationToChinese()
    assert.equal(doc.Content.Text.replace(/\r$/, ''), '中文，Test。测试')
    assert.ok(!messages.some(function (message) { return /已转换/.test(message) }), '结果可见的成功操作不再提示')
})

test('XML 快路径不再按段数分流：单段文档也解析', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        '<w:p><w:r><w:t>小文档</w:t></w:r></w:p>' +
        '</w:body></w:document>'
    const doc = {
        Content: { WordOpenXML: raw, Text: '小文档\r' },
        Paragraphs: { Count: 1 },
        Sections: { Count: 1 }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')

    assert.ok(sandbox.GwDocXml.open())
    assert.equal(sandbox.GwDocXml.SMALL_DOC_THRESHOLD, undefined)
})

test('标点英转中：只有不可转换的 1. 编号时不回退 Find', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        '<w:p><w:r><w:t>1. 标题</w:t></w:r></w:p>' +
        '</w:body></w:document>'
    let inserts = 0
    let findCalls = 0
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: '1. 标题\r',
            InsertXML() { inserts++ },
            Find: { Execute() { findCalls++ } }
        },
        Paragraphs: { Count: 200, Item() { return { Range: { Text: '1. 标题\r' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const messages = []
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            notify(message) { messages.push(message) },
            notifyQuick(message) { messages.push(message) },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.punctuationToChinese()
    assert.equal(inserts, 0)
    assert.equal(findCalls, 0)
    assert.ok(messages.some(function (message) { return /未发现/.test(message) }))
})

test('帮助入口：使用说明、反馈与关于指向对应页面', () => {
    const urls = []
    const sandbox = createSandbox({
        GwApi: {
            openUrl(url) { urls.push(url) }
        }
    })
    loadScript(sandbox, 'js/update.js')
    loadScript(sandbox, 'js/commands/quick.js')

    sandbox.GwQuick.openHelp()
    sandbox.GwQuick.openFeedback()
    sandbox.GwQuick.openAbout()

    assert.equal(urls[0], 'https://github.com/erma0/gw#readme')
    assert.equal(urls[1], 'https://github.com/erma0/gw/issues')
    assert.equal(urls[2], 'https://erma0.github.io/gw/')
})

test('常规设置：打开窗口时传入当前版本号', () => {
    const dialogs = []
    const sandbox = createSandbox({
        GwApi: {
            showDialog(path) { dialogs.push(path) }
        }
    })
    loadScript(sandbox, 'js/update.js')
    loadScript(sandbox, 'js/commands/layout.js')

    sandbox.GwLayout.openGeneralSettings()

    assert.equal(dialogs[0], '/ui/general.html?v=' + encodeURIComponent(sandbox.GwUpdate.version))
})

test('删除空行：分页符、软换行和制表符单独成段时不删除', () => {
    const deleted = []
    const texts = ['正文\r', '\f\r', '\v\r', '\t\r', ' \r', '尾段\r']
    const paragraphs = {
        Count: texts.length,
        Item(index) {
            return {
                Range: {
                    Text: texts[index - 1],
                    Information() { return 0 },
                    InlineShapes: { Count: 0 },
                    Bookmarks: { Count: 0 },
                    Delete() { deleted.push(index) }
                }
            }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { informationInTable: 12 },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            getDocument() { return { Paragraphs: paragraphs } },
            hasSelection() { return false },
            withBulk(name, action) { action() }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.removeEmptyLines()
    assert.deepEqual(deleted, [5], '只删除纯空白段，分页/换行/制表符段保留')
})

test('删除所有空格：保留制表位定义和文本框内制表符', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="420"/></w:tabs></w:pPr>' +
        '<w:r><w:t>标 题</w:t></w:r></w:p>' +
        '<w:p><w:r><w:tab/><w:t>正 文</w:t></w:r></w:p>' +
        '<w:p><w:r><w:drawing><wp:inline xmlns:wp="' + wp + '"><w:txbxContent>' +
        '<w:p><w:r><w:tab/><w:t>框 内</w:t></w:r></w:p>' +
        '</w:txbxContent></wp:inline></w:drawing></w:r></w:p>' +
        '</w:body></w:document>'
    const writes = []
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: '标 题\n正 文\n',
            InsertXML(xml) { writes.push(xml); this.Text = '标题\n正文\n' }
        },
        Paragraphs: {
            Count: 3,
            Item(index) { return { Range: { Text: ['标 题\r', '正 文\r', '\r'][index - 1] } } }
        },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            withBulk(name, action) { action() },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.runBatch(['removeAllSpaces'])
    assert.equal(result.viaXml, true)
    assert.equal(writes.length, 1)
    const out = writes[0]
    assert.match(out, /w:pos="420"/, '制表位定义保留')
    assert.equal((out.match(/<w:tab\/>/g) || []).length, 1, '只保留文本框内的制表符')
    assert.match(out, /w:txbxContent><w:p><w:r><w:tab\/>/, '文本框内制表符不处理')
    assert.match(out, /<w:t>标题<\/w:t>/, '正文空格已删除')
    assert.match(out, /<w:t>框 内<\/w:t>/, '文本框内容不处理')
})

test('清理向导：删除空白页只删无内容分页符，正文分页保留', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const p = function (content) { return '<w:p>' + content + '</w:p>' }
    const br = p('<w:r><w:br w:type="page"/></w:r>')
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        p('<w:r><w:t>第一页</w:t></w:r>') + br +
        p('<w:r><w:t>第二页</w:t></w:r>') + br + br +
        p('<w:r><w:t>第三页</w:t></w:r>') + br + p('') + br + p('') +
        '</w:body></w:document>'
    const writes = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '第一页\r第二页\r第三页\r' },
        Paragraphs: { Count: 10, Item() { return { Range: { Text: '' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    sandbox.GwDocXml.write = function (session) {
        writes.push(sandbox.GwDocXml.serialize(session))
        return {}
    }
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.runBatch(['removeBlankPages'])

    assert.equal(result.viaXml, true)
    assert.equal(writes.length, 1)
    const out = writes[0]
    assert.equal((out.match(/<w:p(?=[\s/>])/g) || []).length, 6)

    const positions = []
    const re = /<w:br[^>]*w:type="page"[^>]*\/>/g
    let match
    while ((match = re.exec(out))) positions.push(match.index)
    assert.equal(positions.length, 2, '只保留正文页前的两个分页符')
    assert.ok(positions[0] > out.indexOf('第一页') && positions[0] < out.indexOf('第二页'))
    assert.ok(positions[1] > out.indexOf('第二页') && positions[1] < out.indexOf('第三页'))
    assert.ok(positions[1] < out.indexOf('第三页'))
})

test('清理向导：单个分页符后仍有正文时不删除', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        '<w:p><w:r><w:t>第一页</w:t></w:r></w:p>' +
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
        '<w:p><w:r><w:t>第二页</w:t></w:r></w:p>' +
        '</w:body></w:document>'
    const writes = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '第一页\r第二页\r' },
        Paragraphs: { Count: 3, Item() { return { Range: { Text: '' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    sandbox.GwDocXml.write = function (session) {
        writes.push(sandbox.GwDocXml.serialize(session))
        return {}
    }
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.runBatch(['removeBlankPages'])

    assert.equal(result.viaXml, true)
    assert.equal(writes.length, 0)
})



test('清理向导：复杂文档删除空白页时退回保守路径，不动分页符', () => {
    const deleted = []
    function paragraph(text) {
        return {
            Range: {
                Text: text,
                InlineShapes: { Count: 0 },
                Information() { return false },
                Delete() { deleted.push(text || 'empty') }
            }
        }
    }
    const doc = {
        Paragraphs: {
            Count: 4,
            Item(i) {
                if (i === 1) return paragraph('正文')
                if (i === 2) return paragraph('\f')
                if (i === 3) return paragraph('')
                return paragraph('末段')
            }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            ENUM: { informationInTable: 12 },
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withBulk(name, action) { action() },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.removeBlankPages()

    assert.deepEqual(deleted, ['empty'])
})

test('清理向导：文档开头的分页符按空白页清理', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const p = function (content) { return '<w:p>' + content + '</w:p>' }
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        p('') + p('<w:r><w:br w:type="page"/></w:r>') +
        p('<w:r><w:t>正文</w:t></w:r>') + p('') +
        '</w:body></w:document>'
    const writes = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '正文\r' },
        Paragraphs: { Count: 4, Item() { return { Range: { Text: '' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    sandbox.GwDocXml.write = function (session) {
        writes.push(sandbox.GwDocXml.serialize(session))
        return {}
    }
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.runBatch(['removeBlankPages'])

    assert.equal(result.viaXml, true)
    assert.equal(writes.length, 1)
    const out = writes[0]
    assert.equal((out.match(/<w:br[^>]*w:type="page"[^>]*\/>/g) || []).length, 0)
    assert.equal((out.match(/<w:p(?=[\s/>])/g) || []).length, 2)
    assert.ok(out.indexOf('正文') >= 0)
})

test('清理向导：文末空段落和多余分页符一起清理', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const p = function (content) { return '<w:p>' + content + '</w:p>' }
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        p('<w:r><w:t>正文</w:t></w:r>') + p('') +
        p('<w:r><w:br w:type="page"/></w:r>') + p('') +
        '</w:body></w:document>'
    const writes = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '正文\r' },
        Paragraphs: { Count: 4, Item() { return { Range: { Text: '' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    sandbox.GwDocXml.write = function (session) {
        writes.push(sandbox.GwDocXml.serialize(session))
        return {}
    }
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.runBatch(['removeBlankPages'])

    assert.equal(result.viaXml, true)
    assert.equal(writes.length, 1)
    const out = writes[0]
    assert.equal((out.match(/<w:br[^>]*w:type="page"[^>]*\/>/g) || []).length, 0)
    assert.equal((out.match(/<w:p(?=[\s/>])/g) || []).length, 2)
    assert.ok(out.indexOf('正文') >= 0)
})

test('清理向导：空白页判断保护空段落里的可见格式和内容控件', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const p = function (content) { return '<w:p>' + content + '</w:p>' }
    const br = p('<w:r><w:br w:type="page"/></w:r>')
    const border = p('<w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr></w:pPr>')
    const control = p('<w:sdt><w:sdtPr><w:alias w:val="空控件"/></w:sdtPr><w:sdtContent></w:sdtContent></w:sdt>')
    const raw = '<w:document xmlns:w="' + W + '"><w:body>' +
        p('<w:r><w:t>正文</w:t></w:r>') + br + border + br +
        p('<w:r><w:t>中间</w:t></w:r>') + br + control + br +
        p('<w:r><w:t>正文二</w:t></w:r>') +
        '</w:body></w:document>'
    const writes = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '正文\r中间\r正文二\r' },
        Paragraphs: { Count: 5, Item() { return { Range: { Text: '' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    sandbox.GwDocXml.write = function (session) {
        writes.push(sandbox.GwDocXml.serialize(session))
        return {}
    }
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.runBatch(['removeBlankPages'])

    assert.equal(result.viaXml, true)
    assert.equal(writes.length, 0)
    assert.equal(result.timings[0].name, 'removeBlankPages')
})

function documentXml(body) {
    return '<w:document xmlns:w="' + W + '"><w:body>' + body + '</w:body></w:document>'
}

function paragraph(inner) {
    return '<w:p>' + inner + '</w:p>'
}

function textRun(text) {
    return '<w:r><w:t>' + text + '</w:t></w:r>'
}

function loadCleanWithXml(raw, options) {
    const opts = options || {}
    const writes = []
    const messages = []
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: opts.text || '',
            InsertXML(xml) { writes.push(xml) }
        },
        Paragraphs: { Count: 200, Item() { return { Range: { Text: '' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return opts.selection || { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return !!opts.selection },
            perfLog() { },
            withUndo(name, action) { action() },
            withBulk(name, action) { action() },
            notify(message) { messages.push(message) }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/commands/clean.js')
    // 批量 XML 测试只关心写回的 XML 与传参，不依赖真实 WPS 的写回校验。
    sandbox.GwDocXml.write = function (session, expected, writeOptions) {
        writes.push({
            xml: sandbox.GwDocXml.serialize(session),
            expected: expected,
            options: writeOptions || {}
        })
        return {}
    }
    return { sandbox: sandbox, doc: doc, writes: writes, messages: messages }
}

test('删除空行：只含 w:cr 的段落不删除', () => {
    const raw = documentXml(
        paragraph('<w:r><w:cr/></w:r>') +
        paragraph(textRun('正文')) +
        paragraph(textRun('尾段'))
    )
    const env = loadCleanWithXml(raw)

    const result = env.sandbox.GwClean.runBatch(['removeEmptyLines'])

    assert.equal(result.viaXml, true)
    assert.equal(env.writes.length, 0)
})

test('删除空白页：只含分栏符、换行符或制表符的段落不判空', () => {
    const raw = documentXml(
        paragraph('<w:r><w:br w:type="page"/></w:r>') +
        paragraph('<w:r><w:br w:type="column"/></w:r>') +
        paragraph('<w:r><w:br w:type="textWrapping"/></w:r>') +
        paragraph('<w:r><w:tab/></w:r>') +
        paragraph(textRun('正文')) +
        paragraph(textRun('尾段'))
    )
    const env = loadCleanWithXml(raw)

    const result = env.sandbox.GwClean.runBatch(['removeBlankPages'])

    assert.equal(result.viaXml, true)
    assert.equal(env.writes.length, 1)
    const out = env.writes[0].xml
    assert.ok(out.indexOf('w:type="column"') >= 0)
    assert.ok(out.indexOf('w:type="textWrapping"') >= 0)
    assert.ok(out.indexOf('<w:tab/>') >= 0)
    assert.equal((out.match(/w:type="page"/g) || []).length, 0)
})

test('删除空白页：COM 保守路径不删含垂直制表符或制表符的段落', () => {
    ['\v\r', '\t\r'].forEach(function (marker) {
        const deleted = []
        function makeParagraph(text) {
            return {
                Range: {
                    Text: text,
                    Information() { return false },
                    InlineShapes: { Count: 0 },
                    Delete() { deleted.push(text || 'empty') }
                }
            }
        }
        const texts = ['正文\r', marker, '尾段\r']
        const doc = {
            Paragraphs: {
                Count: texts.length,
                Item(index) { return makeParagraph(texts[index - 1]) }
            }
        }
        const sandbox = createSandbox({
            GwApi: {
                ENUM: { informationInTable: 12 },
                getDocument() { return doc },
                getSelection() { return { Type: 1, Characters: { Count: 0 } } },
                hasSelection() { return false },
                withBulk(name, action) { action() },
                perfLog() { }
            }
        })
        loadScript(sandbox, 'js/commands/clean.js')

        sandbox.GwClean.removeBlankPages()

        assert.deepEqual(deleted, [])
    })
})

test('删除分页符：与 COM 一致，不删文本框内的分页符', () => {
    const raw = documentXml(
        paragraph(textRun('正文')) +
        paragraph('<w:r><w:br w:type="page"/></w:r>') +
        paragraph('<w:r><w:txbxContent><w:p><w:r><w:br w:type="page"/></w:r></w:p></w:txbxContent></w:r>') +
        paragraph(textRun('尾段'))
    )
    const env = loadCleanWithXml(raw)

    const result = env.sandbox.GwClean.runBatch(['removePageBreaks'])

    assert.equal(result.viaXml, true)
    assert.equal(env.writes.length, 1)
    assert.equal((env.writes[0].xml.match(/w:type="page"/g) || []).length, 1)
    assert.ok(env.writes[0].xml.indexOf('<w:txbxContent>') >= 0)
})

test('自定义替换：规则按顺序在最新文本上生效', () => {
    const calls = []
    const content = {
        Text: 'A',
        Find: {
            ClearFormatting() { },
            Replacement: { ClearFormatting() { } },
            Execute(findText) {
                calls.push(findText)
                if (findText === 'A') content.Text = 'B'
                else if (findText === 'B') content.Text = 'C'
                return true
            }
        }
    }
    const doc = { Content: content }
    const sandbox = createSandbox({
        GwApi: {
            getSettings() { return { replaceRules: ['A => B', 'B => C'] } },
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withBulk(name, action) { action() },
            notify() { }
        }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.autoReplace()

    assert.deepEqual(calls, ['A', 'B'])
    assert.equal(result.hits, 2)
    assert.equal(result.total, 2)
    assert.equal(content.Text, 'C')
})

test('标点英转中：跨 run 句点回退 COM 查找', () => {
    const raw = documentXml(
        paragraph('<w:r><w:t>完成</w:t></w:r><w:r><w:t>.</w:t></w:r>')
    )
    const env = loadCleanWithXml(raw, { text: '完成.' })
    const calls = []
    env.doc.Content.Find = {
        ClearFormatting() { },
        Replacement: { ClearFormatting() { } },
        Execute(findText) {
            calls.push(findText)
            if (findText === '([!0-9])\\.([!0-9])') {
                if (env.doc.Content.Text.indexOf('.') < 0) return false
                env.doc.Content.Text = env.doc.Content.Text.replace('.', '。')
                return true
            }
            return false
        }
    }

    env.sandbox.GwClean.punctuationToChinese()

    assert.ok(calls.indexOf('([!0-9])\\.([!0-9])') >= 0)
    assert.equal(env.doc.Content.Text, '完成。')
    assert.equal(env.writes.length, 0)
})

test('标点英转英：跨 run 省略号回退 COM 查找', () => {
    const raw = documentXml(
        paragraph('<w:r><w:t>…</w:t></w:r><w:r><w:t>…</w:t></w:r>')
    )
    const env = loadCleanWithXml(raw, { text: '……' })
    const calls = []
    env.doc.Content.Find = {
        ClearFormatting() { },
        Replacement: { ClearFormatting() { } },
        Execute(findText) {
            calls.push(findText)
            if (findText === '……') {
                env.doc.Content.Text = '...'
                return true
            }
            return false
        }
    }

    env.sandbox.GwClean.punctuationToEnglish()

    assert.ok(calls.indexOf('……') >= 0)
    assert.equal(env.doc.Content.Text, '...')
    assert.equal(env.writes.length, 0)
})

test('批量清理 XML：仅文本类动作传 formatSample 5，结构类与混合传 0', () => {
    const textOnly = loadCleanWithXml(
        documentXml(paragraph(textRun('中文 A'))),
        { }
    )
    const textResult = textOnly.sandbox.GwClean.runBatch(['removeAllSpaces'])
    assert.equal(textResult.viaXml, true)
    assert.equal(textOnly.writes.length, 1)
    assert.equal(textOnly.writes[0].options.formatSample, 5)

    const structural = loadCleanWithXml(
        documentXml(paragraph(textRun('正文')) + paragraph('') + paragraph(textRun('尾段')))
    )
    const structuralResult = structural.sandbox.GwClean.runBatch(['removeEmptyLines'])
    assert.equal(structuralResult.viaXml, true)
    assert.equal(structural.writes.length, 1)
    assert.equal(structural.writes[0].options.formatSample, 0)

    const mixed = loadCleanWithXml(
        documentXml(paragraph(textRun('中文 A')) + paragraph('') + paragraph(textRun('尾段')))
    )
    const mixedResult = mixed.sandbox.GwClean.runBatch(['removeAllSpaces', 'removeEmptyLines'])
    assert.equal(mixedResult.viaXml, true)
    assert.equal(mixed.writes.length, 1)
    assert.equal(mixed.writes[0].options.formatSample, 0)
})

test('删除段前空格：COM 选区模式只处理选区段落', () => {
    const deleted = []
    const selectedParagraph = { Range: { Text: '  选区段落', Start: 10 } }
    const fullDocumentParagraph = { Range: { Text: '  全文段落', Start: 0 } }
    const selection = {
        Type: 1,
        Characters: { Count: 1 },
        Paragraphs: { Count: 1, Item() { return selectedParagraph } }
    }
    const doc = {
        Paragraphs: { Count: 1, Item() { return fullDocumentParagraph } },
        Range(start, end) {
            return {
                Delete() { deleted.push([start, end]) }
            }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            getDocument() { return doc },
            getSelection() { return selection },
            hasSelection() { return true },
            withBulk(name, action) { action() },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.removeParagraphLeadingSpaces()

    assert.deepEqual(deleted, [[10, 12]])
})

test('中英文加空格：COM 定位跳过域代码并识别表格单元格标记', () => {
    function runCase(text, start, end, fields) {
        const inserted = []
        const doc = {
            Content: { Start: start, End: end, Text: text },
            Fields: {
                Count: fields.length,
                Item(index) { return fields[index - 1] }
            },
            Range(rangeStart, rangeEnd) {
                return {
                    set Text(value) { inserted.push([rangeStart, rangeEnd, value]) }
                }
            }
        }
        const sandbox = createSandbox({
            GwApi: {
                getDocument() { return doc },
                getSelection() { return { Type: 1, Characters: { Count: 0 } } },
                hasSelection() { return false },
                withBulk(name, action) { action() },
                perfLog() { }
            }
        })
        loadScript(sandbox, 'js/commands/clean.js')
        sandbox.GwClean.addSpaceBetweenChineseAndLatin()
        return inserted
    }

    // 表格单元格标记 '\r\x07' 两个字符只占一个文档位置，后面的 B 仍在真实位置 13。
    const table = runCase('中A\r\x07B中', 10, 15, [])
    assert.deepEqual(table, [[14, 14, ' '], [11, 11, ' ']])

    // 域代码与域结束符不在 Range.Text 里：结果首字符前的边界要落在域起始符前。
    const field = runCase('前AB中', 0, 9, [
        { Code: { Start: 2, End: 4 }, Result: { Start: 5, End: 7 } }
    ])
    assert.deepEqual(field, [[8, 8, ' '], [1, 1, ' ']])
})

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
    // 文字替换、Normal 样式与设置保存在同一条撤销记录内
    assert.deepEqual(fallback.state.undoRecords, ['西文字体替换'])
    assert.deepEqual(fallback.state.bulkRecords, ['西文字体替换'])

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
    assert.deepEqual(xmlHit.state.undoRecords, ['西文字体替换'])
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

function compileDocXml(body) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="' + W + '"><w:body>' + body + '</w:body></w:document>'
}

function compileParagraph(text, options) {
    const opts = options || {}
    const pPr = []
    if (opts.align !== undefined) pPr.push('<w:jc w:val="' + opts.align + '"/>')
    if (opts.outline !== undefined) pPr.push('<w:outlineLvl w:val="' + opts.outline + '"/>')
    if (opts.indent !== undefined) pPr.push('<w:ind w:firstLineChars="' + opts.indent + '"/>')
    if (opts.pageBreakBefore) pPr.push('<w:pageBreakBefore/>')
    if (opts.font) {
        const size = Math.round((opts.size || 16) * 2)
        const rPr = '<w:rPr><w:rFonts w:eastAsia="' + opts.font + '"/><w:sz w:val="' + size + '"/></w:rPr>'
        return '<w:p><w:pPr>' + pPr.join('') + rPr + '</w:pPr><w:r>' + rPr + '<w:t>' + text + '</w:t></w:r></w:p>'
    }
    return '<w:p>' + (pPr.length ? '<w:pPr>' + pPr.join('') + '</w:pPr>' : '') + '<w:r><w:t>' + text + '</w:t></w:r></w:p>'
}

function createCompileSandbox(raw, extra) {
    const store = Object.create(null)
    const notices = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '' },
        Paragraphs: { Count: 0 },
        Sections: { Count: 0 }
    }
    const sandbox = createSandbox(Object.assign({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        localStorage: {
            getItem(key) { return Object.prototype.hasOwnProperty.call(store, key) ? store[key] : null },
            setItem(key, value) { store[key] = String(value) },
            removeItem(key) { delete store[key] }
        },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getDocument() { return doc },
            getSelection() { return null },
            notify(text) { notices.push(text) },
            withUndo(name, action) { return action() },
            withUndoAsync(name, action) { return action() },
            applyPageSetup() { }
        },
        GwSettings: undefined,
        GwInsert: {},
        confirm() { return true }
    }, extra || {}))
    loadScript(sandbox, 'js/settings.js')
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/rules.js')
    loadScript(sandbox, 'js/compile.js')
    loadScript(sandbox, 'js/commands/compile.js')
    return { sandbox, doc, notices }
}

function compileMeta(index, text, options) {
    const opts = options || {}
    return {
        index: index,
        text: text,
        outlineLevel: opts.outline !== undefined ? opts.outline : 10,
        alignment: opts.align !== undefined ? opts.align : 3,
        firstLineIndent: opts.indent !== undefined ? opts.indent : 2,
        font: opts.font || { name: '仿宋', size: 16, bold: false, italic: false },
        pageBreakBefore: !!opts.pageBreakBefore,
        pageBreak: !!opts.pageBreak,
        inTable: !!opts.inTable,
        inTextBox: !!opts.inTextBox,
        image: !!opts.image,
        afterImage: false
    }
}

test('汇编核心：大纲 1 标题识别不把新映射二级标题误判为旧版层级', () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('文件甲标题')))
    const meta = [
        compileMeta(1, '文件甲标题', { outline: 1, align: 1, indent: 0, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } }),
        compileMeta(2, '一、总体要求', { outline: 2, align: 3, indent: 2 }),
        compileMeta(3, '正文段落。'),
        compileMeta(4, '文件乙标题', { outline: 1, align: 1, indent: 0, pageBreakBefore: true, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } })
    ]
    const analysis = ctx.sandbox.GwCompileCore.analyze(meta, { rules: ctx.sandbox.GwRules.getRules(), settings: ctx.sandbox.GwSettings.get() })
    assert.deepEqual(JSON.parse(JSON.stringify(analysis.titles.map(function (item) { return item.text + ':' + item.source }))), ['文件甲标题:outline', '文件乙标题:outline'])
    assert.equal(analysis.hasLegacy, false)
    assert.equal(analysis.titles.some(function (item) { return item.legacy }), false)
})

test('汇编核心：附件上下文与图片上下文不跨篇串联，标题和疑似遗漏排除附件标题', () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('文件甲标题')))
    const meta = [
        compileMeta(1, '文件甲标题', { outline: 1, align: 1, indent: 0, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } }),
        compileMeta(2, '附件：材料清单'),
        compileMeta(3, '附件1'),
        compileMeta(4, '材料一'),
        compileMeta(5, '文件乙标题', { outline: 1, align: 1, indent: 0, pageBreakBefore: true, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } }),
        compileMeta(6, '乙篇正文。'),
        compileMeta(7, '乙篇附图标题', { align: 3, indent: 2 })
    ]
    const analysis = ctx.sandbox.GwCompileCore.analyze(meta, { rules: ctx.sandbox.GwRules.getRules(), settings: ctx.sandbox.GwSettings.get() })
    assert.deepEqual(JSON.parse(JSON.stringify(analysis.titles.map(function (item) { return item.text }))), ['文件甲标题', '文件乙标题'])
    assert.equal(analysis.suspects.some(function (item) { return item.text === '材料一' }), false, '附件标题不应出现在疑似遗漏')
})

test('汇编核心：篇间空段带段前分页时，新一篇居中大标题仍视为另起一篇', () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('文件甲标题')))
    const meta = [
        compileMeta(1, '文件甲标题', { outline: 10, align: 1, indent: 0, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } }),
        compileMeta(2, '甲篇正文。'),
        compileMeta(3, '附件：材料清单'),
        compileMeta(4, ''),
        compileMeta(5, '', { pageBreakBefore: true }),
        compileMeta(6, '文件乙标题', { outline: 10, align: 1, indent: 0, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } }),
        compileMeta(7, '乙篇正文。')
    ]
    const analysis = ctx.sandbox.GwCompileCore.analyze(meta, { rules: ctx.sandbox.GwRules.getRules(), settings: ctx.sandbox.GwSettings.get() })
    assert.deepEqual(JSON.parse(JSON.stringify(analysis.titles.map(function (item) { return item.text }))), ['文件甲标题', '文件乙标题'])
})

test('汇编核心：上一段末尾手动分页后，新一篇居中大标题不会被上一篇附件上下文吞掉', () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('文件甲标题')))
    const meta = [
        compileMeta(1, '文件甲标题', { outline: 10, align: 1, indent: 0, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } }),
        compileMeta(2, '甲篇正文。'),
        compileMeta(3, '附件：材料清单'),
        compileMeta(4, '附件1', { pageBreak: true }),
        compileMeta(5, '文件乙标题', { outline: 10, align: 1, indent: 0, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } }),
        compileMeta(6, '乙篇正文。')
    ]
    const analysis = ctx.sandbox.GwCompileCore.analyze(meta, { rules: ctx.sandbox.GwRules.getRules(), settings: ctx.sandbox.GwSettings.get() })
    assert.deepEqual(JSON.parse(JSON.stringify(analysis.titles.map(function (item) { return item.text }))), ['文件甲标题', '文件乙标题'])
})

test('汇编核心：旧版层级段落标记疑似旧版且默认不勾选，无一级大纲时旧标题走自动候选', () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('文件甲标题')))
    const meta = [
        compileMeta(1, '政府工作报告', { outline: 10, align: 1, indent: 0, pageBreakBefore: true, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } }),
        compileMeta(2, '一、第一部分', { outline: 1, align: 3, indent: 2 }),
        compileMeta(3, '文件乙标题', { outline: 10, align: 1, indent: 0, pageBreakBefore: true, font: { name: '方正小标宋简体', size: 22, bold: false, italic: false } }),
        compileMeta(4, '二、第二部分', { outline: 1, align: 3, indent: 2 })
    ]
    const analysis = ctx.sandbox.GwCompileCore.analyze(meta, { rules: ctx.sandbox.GwRules.getRules(), settings: ctx.sandbox.GwSettings.get() })
    assert.equal(analysis.hasLegacy, true)
    assert.equal(analysis.legacyMode, true)
    const legacy = analysis.titles.filter(function (item) { return item.legacy })
    assert.equal(legacy.length, 2)
    assert.equal(legacy.every(function (item) { return item.enabled === false }), true)
    assert.deepEqual(JSON.parse(JSON.stringify(analysis.titles.filter(function (item) { return item.source === 'auto' }).map(function (item) { return item.text }))), ['政府工作报告', '文件乙标题'])
})

test('主一键排版保护：多篇已排版汇编文档识别保护，切模板/停用 title 仍保护，新二级标题不误判旧版', () => {
    const titles = compileParagraph('文件甲标题', { outline: 0, align: 'center', indent: 0, font: '方正小标宋简体', size: 22 }) +
        compileParagraph('一、总体要求', { outline: 1, align: 'left', indent: 200, font: '黑体', size: 16 }) +
        compileParagraph('文件乙标题', { outline: 0, align: 'center', indent: 0, pageBreakBefore: true, font: '方正小标宋简体', size: 22 }) +
        compileParagraph('二、重点工作', { outline: 1, align: 'left', indent: 200, font: '黑体', size: 16 })
    const ctx = createCompileSandbox(compileDocXml(titles))
    const rules = ctx.sandbox.GwRules.getRules()
    const settings = ctx.sandbox.GwSettings.get()
    settings.fonts.title = { name: '方正小标宋简体', size: 22, bold: false, italic: false }
    const detection = ctx.sandbox.GwCompileCore.detectFullFormatContext({
        document: ctx.doc, rules: rules, settings: settings, xml: ctx.sandbox.GwDocXml
    })
    assert.equal(detection.mode, 'protect')
    assert.deepEqual(JSON.parse(JSON.stringify(detection.compile.boundaries)), [1, 3])

    const disabled = rules.map(function (rule) { return rule.id === 'title' ? Object.assign({}, rule, { enabled: false }) : rule })
    const still = ctx.sandbox.GwCompileCore.detectFullFormatContext({
        document: ctx.doc, rules: disabled, settings: settings, xml: ctx.sandbox.GwDocXml
    })
    assert.equal(still.mode, 'protect')

    const switched = Object.assign({}, settings, { fonts: Object.assign({}, settings.fonts, { title: { name: '黑体', size: 16, bold: false, italic: false } }) })
    const switchedResult = ctx.sandbox.GwCompileCore.detectFullFormatContext({
        document: ctx.doc, rules: rules, settings: switched, xml: ctx.sandbox.GwDocXml
    })
    assert.equal(switchedResult.mode, 'protect', '切换模板后居中一致字体的多篇标题仍应保护')
})

test('主一键排版保护：旧版汇编稿识别为 legacy，不自动按启发式分段', () => {
    const old = compileParagraph('政府工作报告', { outline: 9, align: 'center', indent: 0, pageBreakBefore: true, font: '方正小标宋简体', size: 22 }) +
        compileParagraph('一、总体要求', { outline: 0, align: 'left', indent: 200, font: '黑体', size: 16 }) +
        compileParagraph('文件乙标题', { outline: 9, align: 'center', indent: 0, pageBreakBefore: true, font: '方正小标宋简体', size: 22 }) +
        compileParagraph('二、重点工作', { outline: 0, align: 'left', indent: 200, font: '黑体', size: 16 })
    const ctx = createCompileSandbox(compileDocXml(old))
    const detection = ctx.sandbox.GwCompileCore.detectFullFormatContext({
        document: ctx.doc, rules: ctx.sandbox.GwRules.getRules(), settings: ctx.sandbox.GwSettings.get(), xml: ctx.sandbox.GwDocXml
    })
    assert.equal(detection.mode, 'legacy')
    assert.equal(detection.compile, undefined)
})

test('汇编命令：扫描当前文档标题并校验过期/空勾选，禁止空边界排版', async () => {
    const raw = compileDocXml(
        compileParagraph('文件甲标题', { outline: 0, align: 'center', indent: 0, font: '方正小标宋简体', size: 22 }) +
        compileParagraph('甲篇正文。') +
        compileParagraph('文件乙标题', { outline: 0, align: 'center', indent: 0, pageBreakBefore: true, font: '方正小标宋简体', size: 22 }) +
        compileParagraph('乙篇正文。')
    )
    const ctx = createCompileSandbox(raw)
    const settings = ctx.sandbox.GwSettings.get()
    settings.fonts.title = { name: '方正小标宋简体', size: 22, bold: false, italic: false }
    const scanned = ctx.sandbox.GwCompile.scanCurrentTitles()
    assert.deepEqual(JSON.parse(JSON.stringify(scanned.titles.map(function (item) { return item.text }))), ['文件甲标题', '文件乙标题'])

    await assert.rejects(
        ctx.sandbox.GwCompile.formatCurrent({ titles: [{ wpsIndex: 1, text: '文件甲标题', enabled: false }] }),
        /请至少勾选一个文件大标题/
    )
    await assert.rejects(
        ctx.sandbox.GwCompile.formatCurrent({ titles: [{ wpsIndex: 1, text: '已被改掉的标题', enabled: true }] }),
        /文档已变动/
    )
})

test('汇编命令：排版 warning 只拼接一次，手动设标题字体检查取消返回 skipped', async () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('文件甲标题')))
    ctx.sandbox.GwApi.getApp = function () { return { ScreenUpdating: true } }
    ctx.sandbox.GwRules.checkMissingFonts = function () { return true }
    ctx.sandbox.GwRules.fullFormatAsync = async function () {
        return {
            warning: '自动编号可能未按篇重启',
            summary: 'title 1',
            counts: { '文件标题': 1 },
            elapsed: 120,
            total: 1,
            changed: true
        }
    }
    const result = await ctx.sandbox.GwCompile.formatCurrent({
        titles: [{ wpsIndex: 1, text: '文件甲标题', enabled: true }]
    })
    assert.equal(result.warning, '自动编号可能未按篇重启')
    assert.equal(result.elapsed, 120)
    assert.equal(result.counts['文件标题'], 1)
    assert.equal(ctx.notices.some(function (text) { return /汇编排版完成/.test(text) }), false)

    const range = { Text: '待设标题\r', Start: 0, End: 5 }
    const pick = createCompileSandbox(compileDocXml(compileParagraph('待设标题')))
    pick.doc.Paragraphs = {
        Count: 1,
        Item() { return { Range: range } }
    }
    pick.sandbox.GwApi.getSelection = function () {
        return {
            Start: 0,
            End: 5,
            Paragraphs: { Count: 1, Item() { return { Range: range } } }
        }
    }
    pick.sandbox.GwRules.checkMissingFonts = function () { return false }
    const skipped = pick.sandbox.GwCompile.markSelectionAsTitle()
    assert.equal(skipped.ok, false)
    assert.equal(skipped.skipped, true)
})

test('汇编目录：生成失败时清理刚插入的“目 录”标题，不留半成品', () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('占位')))
    let deleted = 0
    const paragraphs = []
    const boundary = {
        Range: {
            Text: '文件甲标题\r',
            Start: 100,
            End: 107,
            Font: {},
            ListFormat: { RemoveNumbers() { } },
            InsertParagraphBefore() {
                const created = {
                    Range: {
                        Text: '\r',
                        Start: 0,
                        End: 1,
                        Font: {},
                        ListFormat: { RemoveNumbers() { } },
                        Delete() {
                            deleted++
                            const at = paragraphs.indexOf(created)
                            if (at >= 0) paragraphs.splice(at, 1)
                        }
                    },
                    Format: {}
                }
                paragraphs.unshift(created)
            }
        },
        Format: {}
    }
    paragraphs.push(boundary)
    const doc = {
        Paragraphs: {
            get Count() { return paragraphs.length },
            Item(i) { return paragraphs[i - 1] }
        },
        TablesOfContents: { Count: 0, Add() { throw new Error('无目录接口') } },
        Fields: { Add() { throw new Error('无域接口') } },
        Range(start, end) { return { Text: '', Start: start, End: end } }
    }
    assert.throws(function () {
        ctx.sandbox.GwCompile.ensureToc(doc, 1, ctx.sandbox.GwSettings.get(), ctx.sandbox.GwRules.getRules())
    }, /不支持生成目录/)
    assert.equal(deleted, 1)
    assert.equal(paragraphs.length, 1)
})

test('汇编设置标题：主一键排版运行中阻止侧栏手动设标题', () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('占位')))
    ctx.sandbox.GwRules.isFormatRunning = function () { return true }
    const result = ctx.sandbox.GwCompile.markSelectionAsTitle()
    assert.equal(result.ok, false)
    assert.match(result.message, /正在排版/)
})

test('汇编设置标题：光标在段落起始边界时按所选段落定位，不误设上一段', () => {
    const ctx = createCompileSandbox(compileDocXml(
        compileParagraph('文档甲标题') + compileParagraph('文档乙标题')
    ))
    ctx.sandbox.GwRules.checkMissingFonts = function () { return true }
    const p1 = { Range: { Text: '文档甲标题\r', Start: 0, End: 6, Font: {}, ListFormat: { RemoveNumbers() { } } }, Format: {} }
    const p2 = { Range: { Text: '文档乙标题\r', Start: 6, End: 12, Font: {}, ListFormat: { RemoveNumbers() { } } }, Format: {} }
    const paragraphs = [p1, p2]
    ctx.doc.Paragraphs = {
        Count: 2,
        Item(i) { return paragraphs[i - 1] }
    }
    ctx.sandbox.GwApi.getSelection = function () {
        return {
            Start: 6,
            End: 6,
            Paragraphs: { Count: 1, Item() { return p2 } }
        }
    }
    const result = ctx.sandbox.GwCompile.markSelectionAsTitle()
    assert.equal(result.ok, true)
    assert.equal(p1.OutlineLevel, undefined)
    assert.equal(p2.OutlineLevel, 1)
})

test('汇编标题读取：已打开文档首段为纯图片时跳过，取下一段标题', async () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('占位')))
    const items = [
        { Range: { Text: '/\r', Information() { return false }, InlineShapes: { Count: 1 } } },
        { Range: { Text: '打开的文件标题\r', Information() { return false }, InlineShapes: { Count: 0 } } }
    ]
    const doc = {
        FullName: 'C:\\docs\\open.docx',
        Paragraphs: { Count: 2, Item(i) { return items[i - 1] } }
    }
    ctx.sandbox.GwApi.getApp = function () {
        return { Documents: { Count: 1, Item() { return doc } } }
    }
    ctx.sandbox.setTimeout = setTimeout
    const results = await ctx.sandbox.GwCompile.readFileTitles(['c:/docs/open.docx'])
    assert.equal(results[0].text, '打开的文件标题')
})

test('汇编标题读取：从 docx XML 跳过空段、表格和文本框，取首个正文段落', () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('占位')))
    const xml = compileDocXml(
        '<w:p/>' +
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表格内文字</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
        '<w:p><w:r><w:drawing/></w:r></w:p>' +
        '<w:p><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>文本框文字</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p>' +
        compileParagraph('关于开展年度安全检查的通知') +
        compileParagraph('第二段不应被读取')
    )
    assert.equal(ctx.sandbox.GwCompileCore.extractDocxTitle(xml), '关于开展年度安全检查的通知')
    assert.equal(ctx.sandbox.GwCompileCore.extractDocxTitle(compileDocXml('<w:p/>')), '')
})

test('汇编合并：清理文末 InsertFile 遗留空段，非空/图片/分节段不动', () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('占位')))
    function paragraph(text, opts) {
        const options = opts || {}
        const range = {
            Text: text,
            InlineShapes: { Count: options.images || 0 },
            ShapeRange: { Count: 0 },
            Fields: { Count: 0 },
            Hyperlinks: { Count: 0 },
            Bookmarks: { Count: 0 },
            Information() { return !!options.inTable },
            Delete() {
                if (options.keep) return
                paragraphs.pop()
            }
        }
        return { Range: range }
    }
    const paragraphs = [
        paragraph('正文一\r'),
        paragraph('正文二\r'),
        paragraph('\r')
    ]
    const doc = {
        Paragraphs: {
            get Count() { return paragraphs.length },
            Item(i) { return paragraphs[i - 1] }
        }
    }
    assert.equal(ctx.sandbox.GwCompile.trimTrailingBlankParagraphs(doc), 1)
    assert.equal(paragraphs.length, 2)

    paragraphs.push(paragraph('\r', { images: 1 }))
    assert.equal(ctx.sandbox.GwCompile.trimTrailingBlankParagraphs(doc), 0, '含图片的末段不能删')
    paragraphs[paragraphs.length - 1] = paragraph('\f\r')
    assert.equal(ctx.sandbox.GwCompile.trimTrailingBlankParagraphs(doc), 0, '含分节符的末段不能删')
    paragraphs[paragraphs.length - 1] = paragraph('\r', { inTable: true })
    assert.equal(ctx.sandbox.GwCompile.trimTrailingBlankParagraphs(doc), 0, '表格内空段不能删')
    paragraphs[paragraphs.length - 1] = paragraph('\r')
    assert.equal(ctx.sandbox.GwCompile.trimTrailingBlankParagraphs(doc), 1)
    assert.equal(paragraphs.length, 2)
})

test('汇编目录收尾：生成目录失败且未移除旧目录时不撤销前序排版', async () => {
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('文件甲标题', { outline: 0, align: 'center', indent: 0 })))
    const settings = ctx.sandbox.GwSettings.get()
    settings.compile.autoToc = true
    let undoCount = 0
    ctx.doc.TablesOfContents = { Count: 0 }
    ctx.doc.Paragraphs = {
        Count: 1,
        Item() {
            return {
                Range: {
                    Text: '文件甲标题\r',
                    InsertParagraphBefore() { throw new Error('boom') },
                    Information() { return 0 }
                }
            }
        }
    }
    ctx.doc.Undo = function () { undoCount++ }

    const result = await ctx.sandbox.GwCompile.finishAutoFormatToc({ tocRanges: [] })
    assert.equal(result.changed, false)
    assert.match(result.warning, /目录未生成：boom/)
    assert.equal(undoCount, 0)
})

test('汇编目录收尾：篇首存在非受控目录时先确认，取消后不改文档', async () => {
    let confirmText = ''
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('文件甲标题', { outline: 0, align: 'center', indent: 0 })), {
        confirm(message) { confirmText = String(message || ''); return false }
    })
    const settings = ctx.sandbox.GwSettings.get()
    settings.compile.autoToc = true
    let undoCount = 0
    ctx.doc.TablesOfContents = { Count: 1 }
    ctx.doc.Paragraphs = { Count: 1, Item() { return { Range: { Text: '文件甲标题\r' } } } }
    ctx.doc.Undo = function () { undoCount++ }

    const result = await ctx.sandbox.GwCompile.finishAutoFormatToc({ tocRanges: [] })
    assert.match(confirmText, /非受控目录/)
    assert.equal(result.warning, '未自动生成目录')
    assert.equal(result.changed, false)
    assert.equal(undoCount, 0)
})

test('汇编标题读取：docx 用 JSZip 本地解析，不调用 Documents.Open', async () => {
    const JSZip = require('jszip')
    const zip = new JSZip()
    zip.file('word/document.xml', compileDocXml(
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表头</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
        compileParagraph('文件甲标题')
    ))
    const bytes = await zip.generateAsync({ type: 'nodebuffer' })
    const arrayBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('当前文档')))
    let openCalled = 0
    ctx.sandbox.setTimeout = setTimeout
    loadScript(ctx.sandbox, 'js/vendor/jszip.min.js')
    ctx.sandbox.GwApi.getApp = function () {
        return {
            Documents: { Count: 0, Open() { openCalled++; throw new Error('不应打开文档') } },
            FileSystem: {
                stat() { return { size: bytes.length, mtimeMs: 1 } },
                ReadFileAsArrayBuffer() { return arrayBuffer }
            }
        }
    }
    const results = await ctx.sandbox.GwCompile.readFileTitles(['C:\\docs\\01.docx'])
    assert.equal(openCalled, 0)
    assert.deepEqual(JSON.parse(JSON.stringify(results)), [
        { path: 'C:\\docs\\01.docx', text: '文件甲标题', error: '' }
    ])
    const bad = await ctx.sandbox.GwCompile.readFileTitles(['C:\\docs\\old.doc'])
    assert.equal(bad[0].text, '')
    assert.ok(bad[0].error.indexOf('.doc') >= 0)
})

test('汇编侧栏：忽略遗留的本地面板 ID，不误复用其它侧栏的面板', () => {
    const localStore = { gwCompilePaneId: '1' }
    const pluginStore = {}
    const wrongPane = { ID: 1, Visible: false }
    const created = []
    const wps = {
        PluginStorage: {
            getItem(key) { return Object.prototype.hasOwnProperty.call(pluginStore, key) ? pluginStore[key] : null },
            setItem(key, value) { pluginStore[key] = String(value) },
            removeItem(key) { delete pluginStore[key] }
        },
        GetTaskPane(id) { return Number(id) === 1 ? wrongPane : null },
        CreateTaskPane(url, title) {
            const pane = { ID: 2, Visible: false }
            created.push({ url, title, pane })
            return pane
        }
    }
    const ctx = createCompileSandbox(compileDocXml(compileParagraph('文件甲标题')), {
        GW_MAIN_PAGE: true,
        wps,
        localStorage: {
            getItem(key) { return Object.prototype.hasOwnProperty.call(localStore, key) ? localStore[key] : null },
            setItem(key, value) { localStore[key] = String(value) },
            removeItem(key) { delete localStore[key] }
        }
    })
    ctx.sandbox.GwApi.getUrlPath = function () { return 'http://127.0.0.1:3889' }
    assert.equal(ctx.sandbox.GwCompile.open('current'), true)
    assert.equal(created.length, 1)
    assert.equal(created[0].title, '汇编排版')
    assert.equal(wrongPane.Visible, false)
    assert.equal(created[0].pane.Visible, true)
    assert.equal(pluginStore.gwCompilePaneId, '2')
    assert.equal(pluginStore['gwPaneOwner:2'], 'compile')
})

test('表格转文本：非表格选区不扩到全文，有表只处理选区，成功不额外通知', () => {
    const changes = [], messages = [], prompts = []
    function tables(ids) {
        return { Count: ids.length, Item: i => ({ ConvertToText: separator => changes.push([ids[i - 1], separator]) }) }
    }
    const selection = { Tables: tables([]) }
    let selected = true
    const sandbox = createSandbox({
        confirm: text => { prompts.push(text); return true },
        GwApi: {
            getSelection: () => selection, hasSelection: () => selected,
            getDocument: () => ({ Tables: tables([1, 2]) }),
            withBulk: (name, fn) => fn(), notify: text => messages.push(text)
        }
    })
    loadScript(sandbox, 'js/commands/objects.js')
    sandbox.GwObjects.tablesToText()
    assert.deepEqual(changes, [])
    assert.deepEqual(prompts, [])
    assert.match(messages[0], /选区/)
    selection.Tables = tables([2])
    sandbox.GwObjects.tablesToText()
    assert.deepEqual(changes, [[2, '\t']])
    assert.match(prompts[0], /选区/)
    selected = false
    sandbox.GwObjects.tablesToText()
    assert.match(prompts[1], /全文/)
    assert.deepEqual(changes.slice(1), [[2, '\t'], [1, '\t']])
    assert.equal(messages.length, 1)
})

test('表格转文本：单字符选区、读取失败和取消都不能修改全文', () => {
    const selection = { Start: 2, End: 3, Tables: { Count: 0 } }
    const notices = []
    const sandbox = createSandbox({
        confirm: () => false,
        GwApi: {
            getSelection: () => selection, hasSelection: () => false,
            getDocument: () => assert.fail('不应读取全文表格'),
            withBulk: () => assert.fail('不应写入'),
            notify: message => notices.push(message),
            showError: (error, message) => notices.push(message)
        }
    })
    loadScript(sandbox, 'js/commands/objects.js')
    sandbox.GwObjects.tablesToText()
    selection.Tables = { Count: 1, Item: () => ({}) }
    sandbox.GwObjects.tablesToText()
    selection.Tables = { Count: 1, Item() { throw new Error('不可用') } }
    sandbox.GwObjects.tablesToText()
    assert.deepEqual(notices, ['选区中没有可转换的表格', '读取选区表格失败'])
})
