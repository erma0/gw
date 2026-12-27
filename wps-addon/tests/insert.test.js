const test = require('node:test')
const assert = require('node:assert')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function loadInsert(options) {
    const opts = options || {}
    const selection = opts.selection || {
        text: '',
        moved: null,
        date: null,
        TypeText(value) { this.text += value },
        MoveLeft(unit, count) { this.moved = { unit: unit, count: count } },
        InsertDateTime(format, update) { this.date = { format: format, update: update } }
    }
    const app = opts.app === undefined ? {} : opts.app
    const fonts = []
    const sandbox = createSandbox({
        GwApi: {
            FONTS: { body: { name: '仿宋_GB2312', size: 16 } },
            getApp() { return app },
            getSelection() { return selection },
            withBulk(name, action) { return action() },
            setFont(font) { fonts.push(font) }
        }
    })
    loadScript(sandbox, 'js/commands/insert.js')
    return { sandbox: sandbox, selection: selection, fonts: fonts }
}

test('插入：六角括号插入后光标停在括号中间', () => {
    const loaded = loadInsert()
    loaded.sandbox.GwInsert.insertBracketPair()
    assert.equal(loaded.selection.text, '〔〕')
    assert.deepEqual(loaded.selection.moved, { unit: 1, count: 1 })
})

test('插入：选择框和特殊符号写入固定字符', () => {
    const loaded = loadInsert()
    loaded.sandbox.GwInsert.insertCheckbox()
    loaded.sandbox.GwInsert.insertNoteMark()
    assert.equal(loaded.selection.text, '□※')
})

test('插入：日期使用公文日期格式且不自动更新', () => {
    const loaded = loadInsert()
    loaded.sandbox.GwInsert.insertDate()
    assert.deepEqual(loaded.selection.date, { format: 'yyyy年M月d日', update: false })
    assert.equal(loaded.fonts.length, 1)
    assert.equal(loaded.fonts[0].name, '仿宋_GB2312')
})

test('插入：其他符号调用 WPS 原生 SymbolsDialog', () => {
    const calls = []
    const loaded = loadInsert({
        app: {
            CommandBars: {
                ExecuteMso(id) { calls.push(id) }
            }
        }
    })
    loaded.sandbox.GwInsert.openSymbolsDialog()
    assert.deepEqual(calls, ['SymbolsDialog'])
})

test('插入：不支持 CommandBars 时给出明确错误', () => {
    const loaded = loadInsert({ app: {} })
    assert.throws(
        function () { loaded.sandbox.GwInsert.openSymbolsDialog() },
        /当前 WPS 不支持打开符号对话框/
    )
})

test('插入：选择框默认按文件名排序，preserveOrder 保持返回顺序', () => {
    const selected = ['C:\\文件\\乙.docx', 'C:\\文件\\甲.docx']
    const dialog = {
        Show() { return -1 },
        SelectedItems: { Count: selected.length, Item(i) { return selected[i - 1] } },
        Filters: { Clear() { }, Add() { } }
    }
    const loaded = loadInsert({ app: { FileDialog() { return dialog } } })
    const sorted = loaded.sandbox.GwInsert.pickFiles('标题', 'Word', '*.docx')
    const original = loaded.sandbox.GwInsert.pickFiles('标题', 'Word', '*.docx', { preserveOrder: true })
    assert.deepEqual(JSON.parse(JSON.stringify(sorted)), ['C:\\文件\\甲.docx', 'C:\\文件\\乙.docx'])
    assert.deepEqual(JSON.parse(JSON.stringify(original)), selected)
})

function createHeaderParagraph() {
    const own = {}
    return {
        Text: '',
        LineSpacingRule: null,
        LineSpacing: null,
        Alignment: null,
        SpaceBefore: null,
        SpaceAfter: null,
        CharacterUnitFirstLineIndent: null,
        Range: { Font: {}, ParagraphFormat: {} },
        Format: {
            Borders: {
                Item(type) {
                    own[type] = own[type] || {}
                    return own[type]
                }
            }
        }
    }
}

function createHeaderTextRange() {
    return {
        Text: '',
        Font: {},
        ParagraphFormat: {}
    }
}

function createHeaderFrame() {
    return {
        VerticalAnchor: null,
        WordWrap: null,
        MarginLeft: null,
        MarginRight: null,
        MarginTop: null,
        MarginBottom: null,
        TextRange: createHeaderTextRange()
    }
}

function createPartsLoader(options) {
    const opts = options || {}
    const borders = {}
    function border(type) {
        borders[type] = borders[type] || {}
        return borders[type]
    }
    const paragraphs = []

    // 段落 Range 的 End/Text 供 appendDocNumber 判断“下一段是不是正文”
    function newParagraph(text) {
        const paragraph = createHeaderParagraph()
        paragraph.Text = text || ''
        Object.defineProperty(paragraph.Range, 'Start', { get() { return paragraphs.indexOf(paragraph) } })
        Object.defineProperty(paragraph.Range, 'End', { get() { return paragraphs.indexOf(paragraph) + 1 } })
        Object.defineProperty(paragraph.Range, 'Text', { get() { return paragraph.Text } })
        return paragraph
    }
    paragraphs.push(newParagraph(opts.bodyText))
    const shapes = []
    const grouped = []
    const groups = []
    const typed = []
    let cursor = 0
    let selectedText = opts.selectionText || ''

    const selection = {
        Type: 1,
        Start: 0,
        End: 0,
        Text: selectedText,
        Font: {},
        Range: {
            Start: 0,
            End: 0,
            ParagraphFormat: { Borders: { Item(type) { return border(type) } } }
        },
        // 默认按国标版心：A4 595.3 - 左边距 28mm - 右边距 26mm = 442.2pt（156mm）
        PageSetup: opts.pageSetup || { PageWidth: 595.3, LeftMargin: 79.4, RightMargin: 73.7, Gutter: 0 },
        Paragraphs: {
            get Count() { return paragraphs.length },
            Item() { return paragraphs[cursor] }
        },
        ParagraphFormat: { Borders: { Item(type) { return border(type) } } },
        Cells: { VerticalAlignment: null },
        Tables: {
            get Count() { return table ? 1 : 0 },
            Item() { return table }
        },
        Collapse() { },
        Delete() {
            selectedText = ''
            selection.Text = ''
        },
        TypeText(value) {
            typed.push(value)
            if (value === '\r') {
                paragraphs.splice(cursor + 1, 0, newParagraph())
                cursor++
            } else {
                paragraphs[cursor].Text += value
            }
        }
    }

    function createLine(width, height) {
        return {
            Name: 'Line ' + (shapes.length + 1),
            Width: width,
            Height: height,
            Left: null,
            Top: null,
            RelativeHorizontalPosition: null,
            RelativeVerticalPosition: null,
            Line: { Weight: null, DashStyle: null, ForeColor: {} },
            WrapFormat: {},
            Delete() { this.deleted = true }
        }
    }

    const documentShapes = {
        get Count() { return shapes.length },
        Item(i) { return shapes[i - 1] },
        AddTextbox(orient, left, top, width, height, anchor) {
            const box = {
                Name: 'TextBox ' + (shapes.length + 1),
                Width: width,
                Height: height,
                Left: left,
                Top: top,
                RelativeHorizontalPosition: null,
                RelativeVerticalPosition: null,
                WrapFormat: {},
                Fill: { Visible: null, ForeColor: {} },
                Line: { Visible: null },
                TextFrame: createHeaderFrame(),
                Delete() { this.deleted = true },
                anchor: anchor
            }
            shapes.push(box)
            return box
        },
        AddLine(x1, y1, x2, y2, anchor) {
            if (opts.failAt === shapes.length) throw new Error('画线失败')
            const line = createLine(x2, y2)
            line.anchor = anchor
            shapes.push(line)
            return line
        },
        Range(names) {
            if (opts.noGroup) return null
            return {
                Group() {
                    grouped.push(names)
                    const group = {
                        Name: 'Group ' + (groups.length + 1),
                        WrapFormat: {},
                        Delete() { this.deleted = true }
                    }
                    groups.push(group)
                    return group
                }
            }
        }
    }

    let table = null
    let tableEndIndex = 0
    const doc = {
        Range(start, end) {
            let index = typeof start === 'number' ? start : 0
            // 表格的 Range.End 在 mock 里固定为 999，映射到表后第一段
            if (start >= 999) index = tableEndIndex + (start - 999)
            if (!paragraphs[index]) index = paragraphs.length - 1
            return {
                InsertParagraphBefore() {
                    paragraphs.splice(index, 0, newParagraph())
                },
                Paragraphs: { Item() { return paragraphs[index] } },
                Select() {
                    cursor = paragraphs[index] ? index : paragraphs.length - 1
                }
            }
        },
        Tables: {
            Add(anchor, rows, columns) {
                const cells = { 1: { Range: createHeaderTextRange(), VerticalAlignment: null }, 2: { Range: createHeaderTextRange(), VerticalAlignment: null } }
                table = {
                    Rows: { Count: rows || 1, Alignment: null, HeightRule: null, Height: null },
                    Columns: { Count: columns, Item(index) { return table.columns[index - 1] } },
                    columns: [{ Width: null }, { Width: null }],
                    Borders: { OutsideLineStyle: null, InsideLineStyle: null, Item() { return {} } },
                    Select() { },
                    LeftPadding: null,
                    RightPadding: null,
                    Cell(row, column) {
                        if (row > 1) {
                            const key = row + '-' + column
                            if (!cells[key]) cells[key] = { Range: createHeaderTextRange(), VerticalAlignment: null }
                            return cells[key]
                        }
                        return cells[column]
                    },
                    Range: { End: 999 }
                }
                paragraphs.push(newParagraph())
                tableEndIndex = paragraphs.length - 1
                return table
            }
        },
        Shapes: documentShapes,
        Content: { get End() { return paragraphs.length } }
    }

    const sandbox = createSandbox({
        GwApi: {
            ENUM: {
                alignLeft: 0,
                alignCenter: 1,
                alignJustify: 3,
                alignDistribute: 4,
                lineStyleNone: 0,
                lineStyleSingle: 1,
                lineWidth225pt: 18,
                colorRed: 255,
                lineSpaceExactly: 4,
                collapseEnd: 0
            },
            getSelection() { return selection },
            getDocument() { return doc },
            FONTS: { body: { name: '仿宋', size: 16 }, foot: { name: '仿宋', size: 14 } },
            getSettings() {
                return {
                    general: { redHeaderNumber: opts.redHeaderNumber === undefined ? true : opts.redHeaderNumber },
                    org: opts.org,
                    fonts: {
                        title: { name: '方正小标宋简体', size: 22 },
                        body: { name: '仿宋', size: 16 },
                        foot: { name: '仿宋', size: 14 }
                    }
                }
            },
            hasSelection() { return selectedText.length > 0 },
            withBulk(name, action) { return action() },
            setFont() { },
            setRangeFont(font, value) {
                if (font && value) {
                    font.Name = value.name
                    font.Size = value.size
                }
            },
            notify() { }
        }
    })
    loadScript(sandbox, 'js/commands/insert.js')

    return {
        sandbox: sandbox,
        selection: selection,
        paragraphs: paragraphs,
        shapes: shapes,
        grouped: grouped,
        groups: groups,
        typed: typed,
        borders: borders,
        getTable() { return table }
    }
}

test('公文部件：单行发文机关按版心宽插入，锚点和下一段给文号留两行', () => {
    const loaded = createPartsLoader()
    loaded.sandbox.GwInsert.insertRedHeaderSingle()
    assert.equal(loaded.paragraphs.length, 7)
    for (const paragraph of loaded.paragraphs) {
        assert.equal(paragraph.LineSpacing, 28)
        assert.equal(paragraph.LineSpacingRule, 4)
    }
    const number = loaded.paragraphs[5]
    assert.equal(number.SpaceAfter, 65)
    assert.equal(number.Text, '××××〔20××〕×号')
    assert.equal(number.Alignment, 1)
    const numberLine = loaded.shapes[1]
    assert.equal(numberLine.Width, 442.2)
    assert.equal(numberLine.Left, 0)
    assert.equal(numberLine.Line.Weight, 2.25)
    assert.equal(numberLine.Line.ForeColor.RGB, 255)
    // 正文段不继承红线
    assert.notEqual(loaded.paragraphs[6].Format.Borders.Item(-3).LineStyle, 1)

    const box = loaded.shapes[0]
    assert.equal(loaded.shapes.length, 2)
    assert.equal(box.Width, 442.2)
    assert.equal(box.Height, 56.7)
    assert.equal(box.Top, 3)
    assert.equal(box.RelativeHorizontalPosition, 0)
    assert.equal(box.RelativeVerticalPosition, 3)
    assert.equal(box.WrapFormat.Type, 4)
    assert.equal(box.Fill.Visible, -1)
    assert.equal(box.Line.Visible, 0)
    assert.equal(box.Left, 0)
    assert.equal(box.TextFrame.TextRange.Text, '请在此输入发文单位的名称')
    assert.equal(box.TextFrame.TextRange.Font.Size, 36)
    assert.equal(box.TextFrame.TextRange.Font.Color, 255)
    assert.equal(box.TextFrame.TextRange.Font.Name, '方正小标宋简体')
    assert.equal(box.TextFrame.TextRange.ParagraphFormat.Alignment, 4)
    // 交给 WPS 的「调整宽度」撑满版心（156mm），不再按字数估算缩放
    assert.equal(box.TextFrame.TextRange.FitTextWidth, 442)
})

test('公文部件：窄版心模板上版头跟着版心收窄', () => {
    // 天鹏现行模板 A4 左右各 32mm，版心 146mm，比国标窄 1cm
    const loaded = createPartsLoader({
        pageSetup: { PageWidth: 595.3, LeftMargin: 90.7, RightMargin: 90.7, Gutter: 0 }
    })
    loaded.sandbox.GwInsert.insertRedHeaderSingle()

    const box = loaded.shapes[0]
    assert.equal(Math.round(box.Width * 10) / 10, 413.9)
    assert.equal(box.Left, 0)
    assert.equal(box.TextFrame.TextRange.FitTextWidth, 413)
})

test('公文部件：装订线从版心宽度里扣掉，版头起点不重复偏移', () => {
    const loaded = createPartsLoader({
        pageSetup: { PageWidth: 595.3, LeftMargin: 79.4, RightMargin: 73.7, Gutter: 28.35 }
    })
    loaded.sandbox.GwInsert.insertRedHeaderSingle()

    assert.equal(loaded.shapes[0].TextFrame.TextRange.FitTextWidth, 413)
    // WPS 的页边距参照系已经包含装订线，Left 再加 Gutter 会偏进版心
    assert.equal(loaded.shapes[0].Left, 0)
})

test('公文部件：多节文档取不到版心时按国标 156mm 兜底', () => {
    // 多节文档里 PageSetup 会返回 9999999 这类哨兵值
    const loaded = createPartsLoader({
        pageSetup: { PageWidth: 9999999, LeftMargin: 9999999, RightMargin: 9999999, Gutter: 0 }
    })
    loaded.sandbox.GwInsert.insertRedHeaderSingle()

    assert.equal(Math.round(loaded.shapes[0].Width * 10) / 10, 442.2)
    assert.equal(loaded.shapes[0].TextFrame.TextRange.FitTextWidth, 442)
})

test('公文部件：在正文中间插入版头，原段落格式一行都不动', () => {
    const loaded = createPartsLoader({ bodyText: '这是文档里已经写好的正文段落。' })
    loaded.sandbox.GwInsert.insertRedHeaderSingle()

    assert.equal(loaded.paragraphs.length, 7)
    const body = loaded.paragraphs[6]
    assert.equal(body.Text, '这是文档里已经写好的正文段落。')
    assert.equal(body.LineSpacingRule, null)
    assert.equal(body.LineSpacing, null)
    assert.equal(body.Alignment, null)
    assert.equal(body.CharacterUnitFirstLineIndent, null)
    assert.equal(body.SpaceBefore, null)
    assert.equal(body.SpaceAfter, null)
})

test('公文部件：关掉文号开关只留原版版头', () => {
    const loaded = createPartsLoader({ redHeaderNumber: false })
    loaded.sandbox.GwInsert.insertRedHeaderSingle()

    assert.equal(loaded.paragraphs.length, 6)
    assert.equal(loaded.typed.indexOf('××××〔20××〕×号'), -1)
})

test('公文部件：选中文字直接填进单行文本框并从正文删掉', () => {
    const loaded = createPartsLoader({ selectionText: '中国共产党某某市委员会文件' })
    loaded.sandbox.GwInsert.insertRedHeaderSingle()

    assert.equal(loaded.shapes[0].TextFrame.TextRange.Text, '中国共产党某某市委员会文件')
    assert.equal(loaded.selection.Text, '')
    // 13 个字超过版心宽，由 WPS 的「调整宽度」压到一行，字号仍是 36pt
    assert.equal(loaded.shapes[0].TextFrame.TextRange.FitTextWidth, 442)
    assert.equal(loaded.shapes[0].TextFrame.TextRange.Font.Size, 36)
})

test('公文部件：简洁版红头插单位名和版心宽红线，不带文件字样和空行文号', () => {
    const loaded = createPartsLoader({ bodyText: '正文第一行' })
    const body = loaded.paragraphs[0]
    loaded.sandbox.GwInsert.insertSimpleRedHeader()

    assert.equal(loaded.paragraphs.length, 2)
    assert.equal(loaded.typed.indexOf('\r'), -1)
    const header = loaded.paragraphs[0]
    assert.equal(header.Text, '请在此输入发文单位的名称')
    assert.equal(header.Alignment, 1)
    assert.equal(header.LineSpacingRule, 4)
    assert.equal(header.LineSpacing, 42)
    assert.equal(header.SpaceBefore, 0)
    assert.equal(header.SpaceAfter, 22)
    assert.equal(header.CharacterUnitFirstLineIndent, 0)
    assert.equal(header.Range.Font.Name, '方正小标宋简体')
    assert.equal(header.Range.Font.Size, 36)
    assert.equal(header.Range.Font.Color, 255)
    assert.equal(loaded.shapes.length, 1)
    const line = loaded.shapes[0]
    assert.equal(line.Width, 442.2)
    assert.equal(line.Height, 0)
    assert.equal(line.Left, 0)
    assert.equal(line.Top, 50.865)
    assert.equal(line.RelativeHorizontalPosition, 0)
    assert.equal(line.RelativeVerticalPosition, 2)
    assert.equal(line.Line.Weight, 2.25)
    assert.equal(line.Line.ForeColor.RGB, 255)
    assert.equal(loaded.groups.length, 0)
    // 原正文段不受影响，也没有继承红线
    assert.equal(loaded.paragraphs[1], body)
    assert.equal(body.Text, '正文第一行')
    assert.equal(body.LineSpacingRule, null)
    assert.equal(body.Format.Borders.Item(-3).LineStyle, undefined)
})

test('公文部件：简洁版红头按单位名预览，忽略机关标志中的文件字样', () => {
    const asked = []
    const loaded = createPartsLoader({
        org: { name: 'XX市应急管理局', mark: '文件' }
    })
    loaded.sandbox.confirm = function (message) { asked.push(message); return false }
    loaded.sandbox.GwInsert.insertSimpleRedHeader()

    assert.equal(loaded.paragraphs.length, 1)
    assert.ok(asked.length === 1)
    assert.match(asked[0], /XX市应急管理局/)
    assert.doesNotMatch(asked[0], /XX市应急管理局文件/)
    assert.match(asked[0], /版心宽 2\.25pt 红色分隔线/)
})

test('公文部件：简洁版红头取单位信息，长名称用调整宽度压成一行', () => {
    const loaded = createPartsLoader({
        org: { name: '中国共产党某某市人民政府办公室', mark: '文件' }
    })
    loaded.sandbox.confirm = function () { return true }
    loaded.sandbox.GwInsert.insertSimpleRedHeader()

    const header = loaded.paragraphs[0]
    assert.equal(header.Text, '中国共产党某某市人民政府办公室')
    assert.equal(header.Range.Font.Size, 36)
    assert.equal(header.Range.FitTextWidth, 442)
    assert.equal(loaded.shapes[0].Width, 442.2)
})

test('公文部件：简洁版红头支持选中文字且去除尾部文件字样', () => {
    const loaded = createPartsLoader({ selectionText: 'XX市应急管理局文件' })
    loaded.sandbox.GwInsert.insertSimpleRedHeader()

    const header = loaded.paragraphs[0]
    assert.equal(header.Text, 'XX市应急管理局')
    assert.equal(header.Range.Font.Size, 36)
    assert.equal(header.Range.FitTextWidth, undefined)
    assert.equal(loaded.selection.Text, '')
})

// 组合内坐标是局部坐标。按组和子线的相对位置核对最终几何，避免只检查传给 AddLine 的参数。
function checkLetterPair(loaded, index, top, upper, vertical, left = 56.7) {
    const group = loaded.groups[index]
    const lines = loaded.grouped[index].map(name => loaded.shapes.find(shape => shape.Name === name))
    lines.sort((a, b) => a.Top - b.Top)
    assert.equal(group.RelativeHorizontalPosition, 1)
    assert.equal(group.RelativeVerticalPosition, vertical)
    assert.ok(Math.abs(group.Top - top) < 0.001)
    assert.equal(group.Left, left)
    assert.equal(group.WrapFormat.Type, 3)
    for (const [i, line] of lines.entries()) {
        assert.equal(line.Width, 481.9)
        assert.equal(line.Height, 0)
        assert.equal(line.Left, 0)
        assert.equal(line.Top, i * 2.6)
        assert.equal(line.Line.Weight, (i === 0) === upper ? 2 : 0.75)
        assert.equal(line.Line.ForeColor.RGB, 255)
    }
}

test('公文部件：信函首页保留正文和段前分页，重复插入不叠加', () => {
    const loaded = createPartsLoader({
        bodyText: '正文第一行',
        selectionText: '正文',
        org: { name: 'XX市应急管理局文件', mark: '文件' }
    })
    let previews = 0
    loaded.sandbox.confirm = function () { previews++; return true }
    const body = loaded.paragraphs[0]
    body.PageBreakBefore = -1
    loaded.sandbox.GwInsert.insertLetterFormat()
    loaded.sandbox.GwInsert.insertLetterFormat()

    assert.equal(previews, 1)
    assert.equal(loaded.paragraphs.length, 1)
    assert.equal(loaded.paragraphs[0], body)
    assert.equal(body.Text, '正文第一行')
    assert.equal(body.PageBreakBefore, -1)
    assert.equal(body.LineSpacingRule, null)
    assert.equal(loaded.shapes.length, 5)
    const header = loaded.shapes[0]
    assert.equal(header.Left, 76.55)
    assert.equal(header.Top + 3.4, 85.05)
    assert.equal(header.TextFrame.TextRange.FitTextWidth, undefined)
    assert.equal(header.Width, 442.2)
    assert.equal(header.Height, 56.7)
    assert.equal(header.RelativeHorizontalPosition, 1)
    assert.equal(header.RelativeVerticalPosition, 1)
    assert.equal(header.WrapFormat.Type, 4)
    assert.equal(header.Fill.Visible, 0)
    assert.equal(header.Line.Visible, 0)
    assert.equal(header.TextFrame.TextRange.Text, 'XX市应急管理局')
    assert.equal(header.TextFrame.TextRange.Font.Size, 36)
    assert.equal(header.TextFrame.TextRange.Font.Color, 255)
    assert.equal(header.TextFrame.TextRange.ParagraphFormat.Alignment, 1)
    assert.equal(header.TextFrame.TextRange.ParagraphFormat.LineSpacing, 42)

    assert.equal(loaded.grouped.length, 2)
    checkLetterPair(loaded, 0, 132.39, true, 1)
    checkLetterPair(loaded, 1, 781.6, false, 1)
    assert.ok(header.Top + header.Height + header.WrapFormat.DistanceBottom > 135)
})

test('公文部件：信函长名称压到一行，非标准纸张以页面为基准，双线仍长 170mm', () => {
    const pageSetup = { PageWidth: 612, PageHeight: 792, LeftMargin: 72, RightMargin: 90 }
    const loaded = createPartsLoader({ pageSetup, org: { name: '某某市应急管理局安全生产委员会办公室' } })
    loaded.sandbox.confirm = () => true
    loaded.sandbox.GwInsert.insertLetterFormat()
    assert.equal(loaded.shapes[0].TextFrame.TextRange.FitTextWidth, 442)
    assert.equal(loaded.shapes[0].Left, 84.9)
    checkLetterPair(loaded, 0, 132.39, true, 1, 65.05)
    checkLetterPair(loaded, 1, 731.7, false, 1, 65.05)
    assert.equal(pageSetup.LeftMargin, 72)
})

test('公文部件：组合不可用时独立线条仍按页面定位', () => {
    const loaded = createPartsLoader({ noGroup: true })
    loaded.sandbox.confirm = () => true
    loaded.sandbox.GwInsert.insertLetterFormat()
    const lines = loaded.shapes.slice(1).sort((a, b) => a.Top - b.Top)
    assert.deepEqual(lines.map(line => +line.Top.toFixed(2)), [132.39, 134.99, 781.6, 784.2])
    assert.deepEqual(lines.map(line => line.Line.Weight), [2, 0.75, 0.75, 2])
    assert.ok(lines.every(line => line.Left === 56.7 && line.RelativeVerticalPosition === 1))
})

test('公文部件：下双线创建中断时清理红头、上双线组合和未完成的线', () => {
    const loaded = createPartsLoader({ failAt: 4 })
    loaded.sandbox.confirm = () => true
    assert.throws(() => loaded.sandbox.GwInsert.insertLetterFormat(), /画线失败/)
    assert.equal(loaded.shapes[0].deleted, true)
    assert.equal(loaded.groups[0].deleted, true)
    assert.equal(loaded.shapes[3].deleted, true)
    assert.equal(loaded.paragraphs.length, 1)
})

test('公文部件：简洁版红头不删除跨段选区', () => {
    const loaded = createPartsLoader({ selectionText: '公司名称\r正文' })
    loaded.sandbox.GwInsert.insertSimpleRedHeader()
    assert.equal(loaded.selection.Text, '公司名称\r正文')
    assert.equal(loaded.shapes.length, 0)
})

test('公文部件：信函格式预览取消时不插入版头或线条', () => {
    const loaded = createPartsLoader({ org: { name: 'XX市应急管理局' } })
    loaded.sandbox.confirm = function () { return false }
    loaded.sandbox.GwInsert.insertLetterFormat()
    assert.equal(loaded.paragraphs.length, 1)
    assert.equal(loaded.shapes.length, 0)
})

test('公文部件：联合发文机关用 2 列表格，表后保留 2 个空段', () => {
    const loaded = createPartsLoader()
    loaded.sandbox.GwInsert.insertRedHeaderMulti()

    const table = loaded.getTable()
    assert.equal(table.Rows.Alignment, 1)
    assert.equal(table.Rows.Height, 96.3)
    assert.equal(table.Rows.HeightRule, 1)
    assert.equal(table.Columns.Item(1).Width, 357.15)
    assert.equal(table.Columns.Item(2).Width, 85.05)
    assert.equal(table.Borders.OutsideLineStyle, 0)
    assert.equal(table.Borders.InsideLineStyle, 0)

    const agency = table.Cell(1, 1)
    assert.equal(agency.Range.Text, '此处输入单位名称\r多个发文机关请回车')
    assert.equal(agency.Range.Font.Size, 36)
    assert.equal(agency.Range.Font.Color, 255)
    assert.equal(agency.Range.ParagraphFormat.Alignment, 4)
    assert.equal(agency.Range.FitTextWidth, 357)
    assert.equal(agency.VerticalAlignment, 1)
    assert.equal(table.Cell(1, 2).Range.Text, '文件')
    // 原版「文件」是 20pt，靠分散对齐铺满右侧单元格，不设调整宽度
    assert.equal(table.Cell(1, 2).Range.Font.Size, 20)
    assert.equal(table.Cell(1, 2).Range.FitTextWidth, undefined)

    assert.equal(agency.Range.ParagraphFormat.LineSpacing, 42)
    assert.equal(loaded.paragraphs[2].SpaceAfter, 5.8)
    assert.equal(loaded.paragraphs.length, 9)
    ;[0, 1, 2, 5, 6].forEach(function (index) {
        assert.equal(loaded.paragraphs[index].LineSpacing, 28)
        assert.equal(loaded.paragraphs[index].LineSpacingRule, 4)
    })
    assert.equal(loaded.paragraphs[7].Text, '××××〔20××〕×号')
    // 光标所在的原段落不能被改写
    assert.equal(loaded.paragraphs[4].LineSpacingRule, null)
})

test('公文部件：联合发文机关可用两行选中文字替换占位', () => {
    const loaded = createPartsLoader({ selectionText: '某某市人民政府\r某某市教育局' })
    loaded.sandbox.GwInsert.insertRedHeaderMulti()

    assert.equal(loaded.getTable().Cell(1, 1).Range.Text, '某某市人民政府\r某某市教育局')
})

test('公文部件：函线上沿水平居中，放在当前段落文字下约 4mm，粗线在上', () => {
    const loaded = createPartsLoader()
    loaded.sandbox.GwInsert.insertTopLetterLine()

    assert.equal(loaded.shapes.length, 2)
    checkLetterPair(loaded, 0, 28.94, true, 2)
})

test('公文部件：函线上沿跟随红头段落的固定行距，放在字下约 4mm', () => {
    // 小标宋字下留白约 3.6pt，4mm 净空之外再补粗线半宽。
    const loaded = createPartsLoader({ bodyText: 'XX市应急管理局文件' })
    const header = loaded.paragraphs[0]
    header.LineSpacingRule = 4
    header.LineSpacing = 42
    header.Range.Font.Size = 36
    loaded.sandbox.GwInsert.insertTopLetterLine()

    checkLetterPair(loaded, 0, 50.74, true, 2)
    assert.equal(loaded.paragraphs.length, 1)
})

test('公文部件：函线上沿覆盖末段多行高度，混合字号哨兵值回退到安全字号', () => {
    const loaded = createPartsLoader({ bodyText: '一段较长的多行红头文字' })
    const header = loaded.paragraphs[0]
    header.LineSpacingRule = 4
    header.LineSpacing = 42
    header.Range.Font.Size = 36
    header.Range.ComputeStatistics = function () { return 2 }
    loaded.sandbox.GwInsert.insertTopLetterLine()
    checkLetterPair(loaded, 0, 92.74, true, 2)

    const sentinel = createPartsLoader({ bodyText: '机关名称' })
    const sentinelHeader = sentinel.paragraphs[0]
    sentinelHeader.LineSpacingRule = 4
    sentinelHeader.LineSpacing = 30
    sentinelHeader.Range.Font.Size = -9999999
    sentinel.sandbox.GwInsert.insertTopLetterLine()
    checkLetterPair(sentinel, 0, 38.14, true, 2)
})

test('公文部件：窄边距模板上函线仍按页面居中，上下沿不错位', () => {
    const loaded = createPartsLoader({
        pageSetup: { PageWidth: 595.3, PageHeight: 841.9, LeftMargin: 90.7, RightMargin: 90.7, Gutter: 0 }
    })
    loaded.sandbox.GwInsert.insertTopLetterLine()
    loaded.sandbox.GwInsert.insertBottomLetterLine()
    checkLetterPair(loaded, 0, 28.94, true, 2)
    checkLetterPair(loaded, 1, 781.6, false, 1)
})

test('公文部件：函线下沿距下页边 20mm，细线在上', () => {
    const loaded = createPartsLoader({
        pageSetup: { PageWidth: 595.3, PageHeight: 841.9, LeftMargin: 79.4, RightMargin: 73.7, Gutter: 0 }
    })
    loaded.sandbox.GwInsert.insertBottomLetterLine()

    checkLetterPair(loaded, 0, 781.6, false, 1)
})

test('公文部件：装订标记长 10mm，外订眼距上下页边 70mm', () => {
    const loaded = createPartsLoader()
    loaded.sandbox.GwInsert.insertBindLine()
    const group = loaded.groups[0]
    const [bottom, top] = loaded.shapes
    assert.equal(group.Left, 14.2)
    assert.equal(group.Top, 198.45)
    assert.equal(top.Top, 0)
    assert.ok(Math.abs(group.Top + bottom.Top + bottom.Height - (841.9 - 198.45)) < 0.001)
    for (const line of [top, bottom]) {
        assert.equal(line.Height, 28.35)
        assert.equal(line.Width, 0)
        assert.equal(line.Line.Weight, 0.5)
        assert.equal(line.Line.DashStyle, 5)
        assert.equal(line.Line.ForeColor.RGB, 0)
    }
    assert.equal(group.RelativeHorizontalPosition, 1)
    assert.equal(group.RelativeVerticalPosition, 1)
})

test('公文部件：装订线和函线挂在当前段落，不新增空段也不改写段落格式', () => {
    const loaded = createPartsLoader({ bodyText: '正文第一行' })
    const body = loaded.paragraphs[0]
    loaded.sandbox.GwInsert.insertBindLine()
    loaded.sandbox.GwInsert.insertTopLetterLine()
    loaded.sandbox.GwInsert.insertBottomLetterLine()

    assert.equal(loaded.paragraphs.length, 1)
    assert.equal(loaded.paragraphs[0], body)
    assert.equal(body.LineSpacingRule, null)
    assert.equal(body.LineSpacing, null)
    assert.equal(body.Alignment, null)
    assert.equal(body.SpaceBefore, null)
    assert.equal(body.SpaceAfter, null)
    assert.equal(loaded.typed.length, 0)
})

test('公文部件：间隔线与版心等宽，放在当前段落下约4mm且不改段落边框', () => {
    const loaded = createPartsLoader()
    const before = loaded.paragraphs.length
    loaded.sandbox.GwInsert.insertIntervalLine()

    assert.equal(loaded.paragraphs.length, before)
    assert.equal(loaded.typed.length, 0)
    assert.equal(loaded.shapes.length, 1)
    assert.equal(loaded.shapes[0].Width, 442.2)
    assert.equal(loaded.shapes[0].Left, 0)
    assert.equal(loaded.shapes[0].Top, 28.94)
    assert.equal(loaded.shapes[0].Line.Weight, 2.25)
    assert.equal(loaded.shapes[0].Line.ForeColor.RGB, 255)
    assert.equal(loaded.shapes[0].RelativeHorizontalPosition, 0)
    assert.equal(loaded.shapes[0].RelativeVerticalPosition, 2)
    assert.equal(loaded.borders[-3], undefined)
})

test('公文部件：间隔线宽度扣除装订线，起点仍贴文本区左边界', () => {
    const loaded = createPartsLoader({
        pageSetup: { PageWidth: 595.3, LeftMargin: 79.4, RightMargin: 73.7, Gutter: 28.35 }
    })
    loaded.sandbox.GwInsert.insertIntervalLine()
    // 相对页边距的坐标原点已经包含装订线，不能再加一次 Gutter
    assert.equal(loaded.shapes[0].Left, 0)
    assert.ok(Math.abs(loaded.shapes[0].Width - 413.85) < 0.001)
})

test('单位信息：红头只按配置填充，文号保留占位，不自动生成年份', () => {
    const loaded = createPartsLoader({
        org: {
            name: 'XX市应急管理局',
            mark: '文件',
            code: '×应急',
            year: '',
            seq: ''
        }
    })
    loaded.sandbox.GwInsert.insertRedHeaderSingle()
    assert.equal(loaded.shapes[0].TextFrame.TextRange.Text, 'XX市应急管理局文件')
    const number = loaded.typed.find(function (text) { return text.indexOf('号') >= 0 })
    assert.equal(number, '×应急〔20××〕×号', '年份与顺序号为空时保留占位')
})

test('单位信息：联合发文机关按配置多行填入，超过两行先确认', () => {
    const asked = []
    const loaded = createPartsLoader({
        org: {
            joint: ['XX市应急管理局', 'XX市教育局', 'XX市财政局'],
            mark: '函'
        }
    })
    loaded.sandbox.confirm = function (message) {
        asked.push(message)
        return true
    }
    loaded.sandbox.GwInsert.insertRedHeaderMulti()
    assert.ok(asked.some(function (message) { return message.indexOf('3 行') >= 0 }), '超过两行需要提示')
    assert.ok(asked.some(function (message) { return message.indexOf('确认插入') >= 0 }), '写入前预览')
    const table = loaded.getTable()
    assert.equal(table.Cell(1, 1).Range.Text, 'XX市应急管理局\rXX市教育局\rXX市财政局')
    assert.equal(table.Cell(1, 2).Range.Text, '函')
})

test('单位信息：版记默认空表，填版记按配置预览后写入抄送与印发', () => {
    const asked = []
    const loaded = createPartsLoader({
        org: {
            cc: 'XX市委办公室\nXX市人大常委会办公室',
            printer: 'XX市人民政府办公室',
            issueDate: '2026年12月25日'
        }
    })
    loaded.sandbox.confirm = function (message) { asked.push(message); return true }
    loaded.sandbox.GwInsert.insertDoubleFootTable()
    assert.equal(loaded.getTable().Cell(1, 1).Range.Text, '', '插入版记默认仍是空表')
    loaded.sandbox.GwInsert.fillFootTable()
    assert.ok(asked[0].indexOf('抄送：XX市委办公室、XX市人大常委会办公室。') >= 0)
    assert.ok(asked[0].indexOf('XX市人民政府办公室 2026年12月25日印发') >= 0)
    assert.equal(loaded.getTable().Cell(1, 1).Range.Text, '抄送：XX市委办公室、XX市人大常委会办公室。')
    assert.equal(loaded.getTable().Cell(2, 1).Range.Text, 'XX市人民政府办公室 2026年12月25日印发')
})

test('单位信息：印发日期不自动取当天，未配置时不写入版记', () => {
    const asked = []
    const loaded = createPartsLoader({
        org: { cc: 'XX市委办公室', printer: 'XX市人民政府办公室', useCurrentDate: false }
    })
    loaded.sandbox.confirm = function (message) { asked.push(message); return true }
    loaded.sandbox.GwInsert.insertDoubleFootTable()
    loaded.sandbox.GwInsert.fillFootTable()
    assert.equal(loaded.getTable().Cell(2, 1).Range.Text, 'XX市人民政府办公室印发', '未填写日期时留空')

    const empty = createPartsLoader({ org: {} })
    let notified = ''
    empty.sandbox.GwApi.notify = function (message) { notified = message }
    empty.sandbox.GwInsert.insertDoubleFootTable()
    empty.sandbox.GwInsert.fillFootTable()
    assert.equal(empty.getTable().Cell(1, 1).Range.Text, '', '未配置时不写入')
    assert.match(notified, /单位信息/)
})

test('单位信息：勾选使用当前日期时先预览确认，取消不写入', () => {
    const asked = []
    const loaded = createPartsLoader({
        org: { name: 'XX市应急管理局', code: '×应急', seq: '5', useCurrentDate: true }
    })
    loaded.sandbox.confirm = function (message) { asked.push(message); return false }
    loaded.sandbox.GwInsert.insertRedHeaderSingle()
    assert.equal(loaded.shapes.length, 0, '取消预览时不写入')
    const year = new Date().getFullYear()
    assert.ok(asked.some(function (message) { return message.indexOf('×应急〔' + year + '〕5号') >= 0 }),
        '预览包含当年年份与顺序号')
})

test('单位信息：联合发文机关标志为无时预览明确且不留右侧空栏', () => {
    const loaded = createPartsLoader({ org: { mark: '无', joint: ['甲单位', '乙单位'] } })
    let preview = ''
    loaded.sandbox.confirm = message => { preview = message; return true }
    loaded.sandbox.GwInsert.insertRedHeaderMulti()
    assert.match(preview, /机关标志：无/)
    assert.equal(loaded.getTable().Columns.Count, 1)
    assert.equal(loaded.getTable().Cell(1, 1).Range.Text, '甲单位\r乙单位')
})

test('单位信息：单行版记明确预览所用行，取消不改原文，两项均有时提示省略印发', () => {
    for (const cc of ['', '甲单位']) {
        const loaded = createPartsLoader({ org: { cc, printer: '乙办公室' } })
        loaded.sandbox.GwInsert.insertSingleFootTable()
        const cell = loaded.getTable().Cell(1, 1)
        cell.Range.Text = '原文'
        let preview = ''
        loaded.sandbox.confirm = message => { preview = message; return false }
        loaded.sandbox.GwInsert.fillFootTable()
        assert.equal(cell.Range.Text, '原文')
        assert.match(preview, cc ? /单行版记只填抄送行/ : /第 1 行作为印发行/)
        loaded.sandbox.confirm = () => true
        loaded.sandbox.GwInsert.fillFootTable()
        assert.equal(cell.Range.Text, cc ? '抄送：甲单位。' : '乙办公室印发')
    }
})

test('填版记：仅配置印发时双行版记保留抄送，非版记结构拒绝写入', () => {
    const loaded = createPartsLoader({ org: { printer: '甲办公室' } })
    loaded.sandbox.GwInsert.insertDoubleFootTable()
    const table = loaded.getTable()
    table.Cell(1, 1).Range.Text = '保留'
    let preview = ''
    loaded.sandbox.confirm = message => { preview = message; return true }
    loaded.sandbox.GwInsert.fillFootTable()
    assert.match(preview, /第 2 行：甲办公室印发/)
    assert.equal(table.Cell(1, 1).Range.Text, '保留')
    assert.equal(table.Cell(2, 1).Range.Text, '甲办公室印发')
    table.Columns.Count = 2
    table.Cell(2, 1).Range.Text = '原内容'
    loaded.sandbox.GwApi.notify = message => { assert.match(message, /一列/) }
    loaded.sandbox.confirm = () => assert.fail('不应提示写入其他表格')
    loaded.sandbox.GwInsert.fillFootTable()
    assert.equal(table.Cell(2, 1).Range.Text, '原内容')
})

