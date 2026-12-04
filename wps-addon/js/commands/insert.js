(function (global) {
    const api = global.GwApi

    const SYMBOLS = ['㎡', 'm³', '‰', '℃', '·', '……', '、', '——', '～', '〔〕', '《》', '〈〉',
        '×', '÷', '＋', '－', '①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧', '⑨', '⑩', '□', '★']

    function insertDate() {
        api.withUndo('插入日期', function () {
            api.setFont(api.FONTS.body)
            const selection = api.getSelection()
            selection.InsertDateTime('YYYY年M月D日', false)
            selection.InsertParagraphAfter()
        })
    }

    function insertRedLine() {
        api.withUndo('插入红色间隔线', function () {
            const app = api.getApp()
            const border = api.getSelection().ParagraphFormat.Borders.Item(-3)
            app.ScreenUpdating = false
            try {
                border.LineStyle = api.ENUM.lineStyleSingle
                border.LineWidth = api.ENUM.lineWidth225pt
                border.Color = api.ENUM.colorRed
            } finally {
                app.ScreenUpdating = true
            }
        })
    }

    function insertFootTable(rows) {
        api.withUndo(rows > 1 ? '插入双行版记' : '插入单行版记', function () {
            const doc = api.getDocument()
            const table = doc.Tables.Add(api.getSelection().Range, rows, 1)

            table.Rows.RelativeVerticalPosition = 0
            table.Rows.VerticalPosition = -999997
            table.PreferredWidth = 443
            table.Rows.Height = 28.5
            table.Rows.Alignment = 0

            const top = table.Borders.Item(-1)
            top.LineStyle = api.ENUM.lineStyleSingle
            top.LineWidth = api.ENUM.lineWidth100pt

            const bottom = table.Borders.Item(-3)
            bottom.LineStyle = api.ENUM.lineStyleSingle
            bottom.LineWidth = api.ENUM.lineWidth100pt

            if (rows > 1) {
                const horizontal = table.Borders.Item(-5)
                horizontal.LineStyle = api.ENUM.lineStyleSingle
                horizontal.LineWidth = 6
            }

            table.Select()
            api.getSelection().Cells.VerticalAlignment = 1
            api.setFont(api.FONTS.foot)
        })
    }

    function insertSingleFootTable() {
        insertFootTable(1)
    }

    function insertDoubleFootTable() {
        insertFootTable(2)
    }

    function insertText(text) {
        if (!text) return
        api.withUndo('插入符号', function () {
            api.getSelection().TypeText(text)
        })
    }

    function openSymbolsDialog() {
        const dpr = global.devicePixelRatio || 1
        api.getApp().ShowDialog(
            api.getUrlPath() + '/ui/symbols.html',
            '公文符号',
            Math.round(520 * dpr),
            Math.round(430 * dpr),
            true
        )
    }

    function convertSymbolBrackets() {
        const doc = api.getDocument()
        api.withUndo('转换年份括号', function () {
            const find = doc.Content.Find
            find.ClearFormatting()
            find.Replacement.ClearFormatting()
            find.Execute('\\[([0-9]{1,4})\\]', false, false, true, false, false, true, 1, false, '〔\\1〕', 2)
            find.Execute('【([0-9]{1,4})】', false, false, true, false, false, true, 1, false, '〔\\1〕', 2)
        })
        api.getApp().StatusBar = '年份括号已转换为〔〕'
    }

    function insertCircledNumber() {
        const circled = '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'
        const selection = api.getSelection()
        const selectedText = selection.Type === 2 ? selection.Text.replace(/[\s\r\a]/g, '') : ''
        let number = 1
        let replaceSelection = false

        if (/^\d{1,2}$/.test(selectedText)) {
            number = Number(selectedText)
            replaceSelection = true
        }

        if (!(number >= 1 && number <= 20)) {
            api.getApp().StatusBar = '带圈序号仅支持 1-20'
            return
        }

        if (!replaceSelection) {
            insertText(circled.charAt(number - 1))
            api.getApp().StatusBar = '已插入①；选中数字后点击可直接转换为对应带圈序号'
            return
        }

        api.withUndo('带圈序号', function () {
            try {
                const template = api.getDocument().ListTemplates.Add(false)
                const level = template.ListLevels.Item(1)
                level.NumberFormat = '%1'
                level.NumberStyle = 18
                level.TrailingCharacter = 2
                level.TextPosition = 0
                level.NumberPosition = 0
                level.StartAt = number
                selection.Range.ListFormat.ApplyListTemplate(template)
            } catch (e) {
                console.warn('带圈列表失败，改用字符', e)
                selection.Range.Text = circled.charAt(number - 1)
            }
        })
    }

    function insertRedHeader(multiLine) {
        const selection = api.getSelection()
        const selected = selection.Type === 2
            ? selection.Text.replace(/[\r\a]/g, '').trim()
            : ''
        const placeholder = multiLine ? ['××××××文件', '××××××文件'] : ['××××××文件']
        const lines = selected
            ? selected.split(/[\r\n|]/).map(function (line) { return line.trim() }).filter(Boolean)
            : placeholder
        const text = lines.join('\r')
        const docNumber = '××××〔20××〕×号'

        api.withUndo('插入红头', function () {
            const doc = api.getDocument()
            const selection = api.getSelection()
            const start = selection.Range.Start
            selection.TypeText(text)

            const range = doc.Range(start, selection.Range.End)
            const titleFont = api.getSettings().fonts.title
            range.Font.Name = titleFont.name
            range.Font.NameFarEast = titleFont.name
            range.Font.Size = 36
            range.Font.Bold = 1
            range.Font.Color = api.ENUM.colorRed
            range.ParagraphFormat.Alignment = api.ENUM.alignCenter
            range.ParagraphFormat.CharacterUnitFirstLineIndent = 0
            range.ParagraphFormat.SpaceAfter = 6

            let lineParagraph = range.Paragraphs.Item(range.Paragraphs.Count)

            if (docNumber.trim()) {
                selection.TypeText('\r')
                const numberStart = selection.Range.Start
                selection.TypeText(docNumber.trim())
                const numberRange = doc.Range(numberStart, selection.Range.End)
                const bodyFont = api.getSettings().fonts.body
                numberRange.Font.Name = bodyFont.name
                numberRange.Font.NameFarEast = bodyFont.name
                numberRange.Font.Size = bodyFont.size
                numberRange.Font.Bold = 0
                numberRange.Font.Color = 0
                numberRange.ParagraphFormat.Alignment = api.ENUM.alignCenter
                numberRange.ParagraphFormat.CharacterUnitFirstLineIndent = 0
                numberRange.ParagraphFormat.SpaceAfter = 6
                lineParagraph = numberRange.Paragraphs.Item(numberRange.Paragraphs.Count)
            }

            const border = lineParagraph.Format.Borders.Item(-3)
            border.LineStyle = api.ENUM.lineStyleSingle
            border.LineWidth = api.ENUM.lineWidth225pt
            border.Color = api.ENUM.colorRed

            selection.TypeText('\r')
        })
        api.getApp().StatusBar = '已插入红头占位，可直接修改文字'
    }

    function insertRedHeaderSingle() {
        insertRedHeader(false)
    }

    function insertRedHeaderMulti() {
        insertRedHeader(true)
    }

    function insertLetterLine(isTop) {
        api.withUndo(isTop ? '插入上函线' : '插入下函线', function () {
            const selection = api.getSelection()
            selection.TypeText('\r')
            const paragraph = selection.Paragraphs.Item(1)
            const border = paragraph.Format.Borders.Item(isTop ? -1 : -3)
            border.LineStyle = api.ENUM.lineStyleSingle
            border.LineWidth = api.ENUM.lineWidth225pt
            border.Color = api.ENUM.colorRed
        })
    }

    function insertTopLetterLine() {
        insertLetterLine(true)
    }

    function insertBottomLetterLine() {
        insertLetterLine(false)
    }

    function processTail() {
        const doc = api.getDocument()
        const pages = doc.ComputeStatistics(2)
        if (pages % 2 === 0) {
            alert('当前页数为偶数，无需补空白页')
            return
        }
        if (!confirm('当前页数为奇数，将补一页并添加“（此页无正文）”，是否继续？')) return

        api.withUndo('处理公文尾部', function () {
            const range = doc.Content
            range.Collapse(0)
            range.Select()

            const selection = api.getSelection()
            selection.InsertBreak(7)
            api.setFont(api.FONTS.body)
            selection.TypeText('（此页无正文）\r')
            selection.ParagraphFormat.Alignment = api.ENUM.alignCenter
            selection.ParagraphFormat.CharacterUnitFirstLineIndent = 0

            selection.TypeText('\r')
            const first = selection.Paragraphs.Item(1)
            const firstBorder = first.Format.Borders.Item(-3)
            firstBorder.LineStyle = api.ENUM.lineStyleSingle
            firstBorder.LineWidth = api.ENUM.lineWidth100pt

            selection.TypeText('\r')
            const second = selection.Paragraphs.Item(1)
            const secondBorder = second.Format.Borders.Item(-3)
            secondBorder.LineStyle = api.ENUM.lineStyleSingle
            secondBorder.LineWidth = api.ENUM.lineWidth225pt
        })
        api.getApp().StatusBar = '已处理公文尾部'
    }

    global.GwInsert = {
        symbols: SYMBOLS,
        insertDate: insertDate,
        insertRedLine: insertRedLine,
        insertSingleFootTable: insertSingleFootTable,
        insertDoubleFootTable: insertDoubleFootTable,
        insertText: insertText,
        openSymbolsDialog: openSymbolsDialog,
        convertSymbolBrackets: convertSymbolBrackets,
        insertCircledNumber: insertCircledNumber,
        insertRedHeaderSingle: insertRedHeaderSingle,
        insertRedHeaderMulti: insertRedHeaderMulti,
        insertTopLetterLine: insertTopLetterLine,
        insertBottomLetterLine: insertBottomLetterLine,
        processTail: processTail
    }
})(window)
