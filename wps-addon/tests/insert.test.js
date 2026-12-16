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
            Delete() { }
        }
    }

    const documentShapes = {
        get Count() { return shapes.length },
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
                anchor: anchor
            }
            shapes.push(box)
            return box
        },
        AddLine(x1, y1, x2, y2, anchor) {
            const line = createLine(x2, y2)
            line.anchor = anchor
            shapes.push(line)
            return line
        },
        Range(names) {
            return {
                Group() {
                    grouped.push(names)
                    const group = { Name: 'Group 1' }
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
            Add() {
                const cells = { 1: { Range: createHeaderTextRange(), VerticalAlignment: null }, 2: { Range: createHeaderTextRange(), VerticalAlignment: null } }
                table = {
                    Rows: { Alignment: null, HeightRule: null, Height: null },
                    Columns: { Item(index) { return table.columns[index - 1] } },
                    columns: [{ Width: null }, { Width: null }],
                    Borders: { OutsideLineStyle: null, InsideLineStyle: null, Item() { return {} } },
                    LeftPadding: null,
                    RightPadding: null,
                    Cell(row, column) { return cells[column] },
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
            getSettings() {
                return {
                    general: { redHeaderNumber: opts.redHeaderNumber === undefined ? true : opts.redHeaderNumber },
                    fonts: {
                        title: { name: '方正小标宋简体', size: 22 },
                        body: { name: '仿宋', size: 16 }
                    }
                }
            },
            hasSelection() { return selectedText.length > 0 },
            withBulk(name, action) { return action() },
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

test('公文部件：单行发文机关用版心宽×20mm 文本框，前后各 3 个 28pt 空段', () => {
    const loaded = createPartsLoader()
    loaded.sandbox.GwInsert.insertRedHeaderSingle()

    // 3 个 28pt 空段 + 锚点 + 3 个单倍空段 + 文号 + 正文段（复用原段落）
    assert.equal(loaded.paragraphs.length, 9)
    ;[0, 1, 2, 7, 8].forEach(function (index) {
        assert.equal(loaded.paragraphs[index].LineSpacing, 28)
        assert.equal(loaded.paragraphs[index].LineSpacingRule, 4)
    })
    // 第 4 段是文本框锚点，必须单倍行距才不会压住图形
    assert.equal(loaded.paragraphs[3].LineSpacingRule, 0)
    // 版头后面原版是 3 个单倍行距空段，不是 28pt
    ;[4, 5, 6].forEach(function (index) {
        assert.equal(loaded.paragraphs[index].LineSpacingRule, 0)
    })

    const number = loaded.paragraphs[7]
    assert.equal(number.Text, '××××〔20××〕×号')
    assert.equal(number.Alignment, 1)
    assert.equal(number.Format.Borders.Item(-3).LineWidth, 18)
    assert.equal(number.Format.Borders.Item(-3).Color, 255)
    // 正文段不继承红线
    assert.notEqual(loaded.paragraphs[8].Format.Borders.Item(-3).LineStyle, 1)

    const box = loaded.shapes[0]
    assert.equal(loaded.shapes.length, 1)
    assert.equal(box.Width, 442.2)
    assert.equal(box.Height, 56.7)
    assert.equal(box.Top, 0)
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

test('公文部件：装订线从版心宽度里扣掉', () => {
    const loaded = createPartsLoader({
        pageSetup: { PageWidth: 595.3, LeftMargin: 79.4, RightMargin: 73.7, Gutter: 28.35 }
    })
    loaded.sandbox.GwInsert.insertRedHeaderSingle()

    assert.equal(loaded.shapes[0].TextFrame.TextRange.FitTextWidth, 413)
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

    assert.equal(loaded.paragraphs.length, 9)
    const body = loaded.paragraphs[8]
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

    assert.equal(loaded.paragraphs.length, 8)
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

test('公文部件：联合发文机关用 2 列表格，表后保留 3 个空段', () => {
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

    // 前 3 个空段 + 锚点 + 表后 3 个空段 + 文号 + 正文段（复用原段落）
    assert.equal(loaded.paragraphs.length, 10)
    ;[0, 1, 2, 5, 6, 7].forEach(function (index) {
        assert.equal(loaded.paragraphs[index].LineSpacing, 28)
        assert.equal(loaded.paragraphs[index].LineSpacingRule, 4)
    })
    assert.equal(loaded.paragraphs[8].Text, '××××〔20××〕×号')
    // 光标所在的原段落不能被改写
    assert.equal(loaded.paragraphs[4].LineSpacingRule, null)
})

test('公文部件：联合发文机关可用两行选中文字替换占位', () => {
    const loaded = createPartsLoader({ selectionText: '某某市人民政府\r某某市教育局' })
    loaded.sandbox.GwInsert.insertRedHeaderMulti()

    assert.equal(loaded.getTable().Cell(1, 1).Range.Text, '某某市人民政府\r某某市教育局')
})

test('公文部件：函线上沿两条红线左 -22.65pt、粗线在上', () => {
    const loaded = createPartsLoader()
    loaded.sandbox.GwInsert.insertTopLetterLine()

    assert.equal(loaded.shapes.length, 2)
    const thick = loaded.shapes[0]
    const thin = loaded.shapes[1]
    assert.equal(thick.Left, -22.65)
    assert.equal(thick.Top, 94.15)
    assert.equal(thick.Width, 481.9)
    assert.equal(thick.Line.Weight, 2)
    assert.ok(Math.abs(thin.Top - 96.75) < 0.01)
    assert.equal(thin.Line.Weight, 0.75)
    assert.equal(thick.Line.ForeColor.RGB, 255)
    assert.equal(thick.RelativeHorizontalPosition, 2)
    assert.equal(thick.RelativeVerticalPosition, 2)
    assert.equal(loaded.grouped.length, 1)
    assert.deepEqual(loaded.grouped[0], ['Line 1', 'Line 2'])
})

test('公文部件：函线下沿锚定页面、距顶 270mm，细线在上', () => {
    const loaded = createPartsLoader()
    loaded.sandbox.GwInsert.insertBottomLetterLine()

    const thin = loaded.shapes[0]
    const thick = loaded.shapes[1]
    assert.equal(thin.Left, 56.7)
    assert.equal(thin.Top, 765.45)
    assert.equal(thin.Line.Weight, 0.75)
    assert.ok(Math.abs(thick.Top - 768.05) < 0.01)
    assert.equal(thick.Line.Weight, 2)
    assert.equal(thin.RelativeHorizontalPosition, 1)
    assert.equal(thin.RelativeVerticalPosition, 1)
    assert.equal(loaded.grouped.length, 1)
    // 组合后要把页面锚点钉回去，否则线条会跟着段落上下跑
    const group = loaded.groups[0]
    assert.equal(group.RelativeHorizontalPosition, 1)
    assert.equal(group.RelativeVerticalPosition, 1)
    assert.equal(group.Left, 56.7)
    assert.equal(group.Top, 765.45)
})

test('公文部件：装订线两段 10mm 点划线，位置 5mm / 70mm 与 215mm', () => {
    const loaded = createPartsLoader()
    loaded.sandbox.GwInsert.insertBindLine()

    const top = loaded.shapes[0]
    const bottom = loaded.shapes[1]
    assert.equal(top.Left, 14.2)
    assert.equal(top.Top, 198.45)
    assert.equal(bottom.Top, 609.42)
    assert.equal(top.Height, 28.35)
    assert.equal(top.Width, 0)
    assert.equal(top.Line.Weight, 0.5)
    assert.equal(top.Line.DashStyle, 5)
    assert.equal(top.Line.ForeColor.RGB, 0)
    assert.equal(top.RelativeHorizontalPosition, 1)
    assert.equal(top.RelativeVerticalPosition, 1)
    assert.equal(loaded.grouped.length, 1)
    assert.equal(loaded.groups[0].Left, 14.2)
    assert.equal(loaded.groups[0].Top, 198.45)
})

test('公文部件：间隔线只给当前段落加 2.25pt 红色底边线，不新增段落', () => {
    const loaded = createPartsLoader()
    const before = loaded.paragraphs.length
    loaded.sandbox.GwInsert.insertIntervalLine()

    assert.equal(loaded.paragraphs.length, before)
    assert.equal(loaded.typed.length, 0)
    assert.equal(loaded.borders[-3].LineStyle, 1)
    assert.equal(loaded.borders[-3].LineWidth, 18)
    assert.equal(loaded.borders[-3].Color, 255)
})

