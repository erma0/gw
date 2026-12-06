(function (global) {
    const api = global.GwApi
    const CIRCLED_NUMBERS = '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'

    function insertDate() {
        api.withBulk('插入日期', function () {
            api.setFont(api.FONTS.body)
            api.getSelection().InsertDateTime('yyyy年M月d日', false)
        })
    }

    function insertBracketPair() {
        insertText('〔〕')
        try { api.getSelection().MoveLeft(1, 1) } catch (e) { }
    }

    function insertCheckbox() {
        insertText('□')
    }

    function insertFootTable(rows) {
        api.withBulk(rows > 1 ? '插入双行版记' : '插入单行版记', function () {
            const doc = api.getDocument()
            const table = doc.Tables.Add(api.getSelection().Range, rows, 1)

            table.Rows.RelativeVerticalPosition = 0
            table.Rows.VerticalPosition = -999997
            let width = 443
            try {
                const page = api.getSelection().Sections.Item(1).PageSetup
                width = page.PageWidth - page.LeftMargin - page.RightMargin
            } catch (e) { }
            table.PreferredWidth = width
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

    function pickFiles(title, description, extensions) {
        try {
            const dialog = api.getApp().FileDialog(3)
            dialog.Title = title
            dialog.AllowMultiSelect = true
            dialog.Filters.Clear()
            dialog.Filters.Add(description, extensions)
            if (dialog.Show() === 0) return []
            const items = dialog.SelectedItems
            const files = []
            for (let i = 1; i <= items.Count; i++) files.push(items.Item(i))
            files.sort(function (a, b) { return a.localeCompare(b, 'zh-CN') })
            return files
        } catch (e) {
            console.warn('打开文件对话框失败', e)
            const path = prompt('请输入文件完整路径：', '') || ''
            return path ? [path] : []
        }
    }

    function insertWordFiles() {
        const files = pickFiles('选择 Word 文件', 'Word 文件', '*.docx;*.doc')
        if (!files.length) return

        let failed = 0
        function work() {
            api.withBulk('插入 Word 文件', function () {
                const selection = api.getSelection()
                for (let i = 0; i < files.length; i++) {
                    try {
                        if (i > 0) {
                            try { selection.Collapse(0) } catch (e) { }
                            selection.InsertBreak(api.ENUM.pageBreak)
                        }
                        if (typeof selection.Range.InsertFile === 'function') {
                            selection.Range.InsertFile(files[i], undefined, false, false, false)
                        } else {
                            selection.InsertFile(files[i], undefined, false, false, false)
                        }
                    } catch (e) {
                        failed++
                        console.warn('插入 Word 文件失败：' + files[i], e)
                    }
                }
            })
            return {
                summary: '已插入 ' + (files.length - failed) + ' 个文件' +
                    (failed ? '，失败 ' + failed + ' 个' : '')
            }
        }

        if (typeof api.runTask === 'function' && files.length >= 2) {
            return api.runTask({
                title: '插入 Word 文件',
                total: files.length,
                delay: 0,
                cancelable: false,
                doneText: '插入完成',
                work: work
            })
        }
        work()
        if (failed) api.notify('有 ' + failed + ' 个 Word 文件插入失败')
    }

    function insertText(text) {
        if (!text) return
        api.withBulk('插入符号', function () {
            api.getSelection().TypeText(text)
        })
    }

    function convertBracketsToCircled() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !confirm('您未选定范围，将转换全文中的括号编号。\n继续执行？')) return

        const doc = api.getDocument()
        const target = selectionOnly ? selection.Range : doc.Content
        const scopeStart = target.Start
        const scopeEnd = target.End
        const regex = /[（(【\[](\d{1,2})[）)】\]]/g
        const paragraphs = target.Paragraphs
        let count = 0

        api.withBulk('括号转带圈编号', function () {
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                const start = paragraph.Range.Start
                const text = paragraph.Range.Text
                const matches = []
                let match
                while ((match = regex.exec(text))) {
                    matches.push({ start: match.index, length: match[0].length, value: Number(match[1]) })
                }

                for (let j = matches.length - 1; j >= 0; j--) {
                    const item = matches[j]
                    if (item.value < 1 || item.value > 20) continue
                    const from = start + item.start
                    if (from < scopeStart || from + item.length > scopeEnd) continue
                    doc.Range(from, from + item.length).Text = CIRCLED_NUMBERS.charAt(item.value - 1)
                    count++
                }
            }
        })

        if (!count) {
            api.notify('未找到可转换的括号编号')
        }
    }

    function convertCircledToBrackets() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !confirm('您未选定范围，将转换全文中的圆圈编号。\n继续执行？')) return

        const doc = api.getDocument()
        const target = selectionOnly ? selection.Range : doc.Content
        const scopeStart = target.Start
        const scopeEnd = target.End
        const regex = /[\u2460-\u2473]/g
        const paragraphs = target.Paragraphs
        let count = 0

        api.withBulk('圆圈转括号编号', function () {
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                const start = paragraph.Range.Start
                const text = paragraph.Range.Text
                const matches = []
                let match
                while ((match = regex.exec(text))) {
                    matches.push({
                        start: match.index,
                        length: match[0].length,
                        value: match[0].charCodeAt(0) - 0x2460 + 1
                    })
                }

                for (let j = matches.length - 1; j >= 0; j--) {
                    const item = matches[j]
                    const from = start + item.start
                    if (from < scopeStart || from + item.length > scopeEnd) continue
                    doc.Range(from, from + item.length).Text = '（' + item.value + '）'
                    count++
                }
            }
        })

        if (!count) {
            api.notify('未找到可转换的圆圈编号')
        }
    }

    function insertRedHeader(multiLine) {
        const selection = api.getSelection()
        const selected = api.hasSelection(selection)
            ? selection.Text.replace(/[\r\a]/g, '').trim()
            : ''
        const placeholder = multiLine ? ['××××××文件', '××××××文件'] : ['××××××文件']
        const lines = selected
            ? selected.split(/[\r\n|]/).map(function (line) { return line.trim() }).filter(Boolean)
            : placeholder
        const text = lines.join('\r')
        const docNumber = api.getSettings().general.redHeaderNumber === false ? '' : '××××〔20××〕×号'

        api.withBulk('插入红头', function () {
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
    }

    function insertRedHeaderSingle() {
        insertRedHeader(false)
    }

    function insertRedHeaderMulti() {
        insertRedHeader(true)
    }

    function insertLetterLine(isTop) {
        api.withBulk(isTop ? '插入上函线' : '插入下函线', function () {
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

        api.withBulk('处理公文尾部', function () {
            const range = doc.Content
            range.Collapse(0)
            range.Select()

            const selection = api.getSelection()
            selection.InsertBreak(api.ENUM.pageBreak)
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
    }

    global.GwInsert = {
        insertDate: insertDate,
        insertBracketPair: insertBracketPair,
        insertCheckbox: insertCheckbox,
        insertWordFiles: insertWordFiles,
        insertSingleFootTable: insertSingleFootTable,
        insertDoubleFootTable: insertDoubleFootTable,
        insertText: insertText,
        convertBracketsToCircled: convertBracketsToCircled,
        convertCircledToBrackets: convertCircledToBrackets,
        insertRedHeaderSingle: insertRedHeaderSingle,
        insertRedHeaderMulti: insertRedHeaderMulti,
        insertTopLetterLine: insertTopLetterLine,
        insertBottomLetterLine: insertBottomLetterLine,
        processTail: processTail
    }
})(window)
