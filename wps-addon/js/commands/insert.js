(function (global) {
    const api = global.GwApi
    const CIRCLED_NUMBERS = '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'

    function tryBracketXml(name, planner) {
        const xml = global.GwDocXml
        if (!xml || typeof xml.open !== 'function' || typeof xml.rewriteRuns !== 'function') return null
        if (api.hasSelection(api.getSelection())) return null
        try {
            const doc = api.getDocument()
            if (doc.TrackRevisions === true) return null
            const session = xml.open()
            if (xml.hasRiskyMarkup(session, { allowComments: true, allowDrawings: true })) return null
            const result = xml.rewriteRuns(session, planner)
            if (result.crossRun) return null
            if (!result.count) return 0
            const expected = xml.fullText(session.documentNode)
            xml.markDirty(session)
            api.withBulk(name, function () {
                xml.write(session, expected, { formatSample: 5 })
            })
            if (api.perfLog) api.perfLog('编号互转XML', 0, name + '=' + result.count)
            return result.count
        } catch (e) {
            if (e && e.fatal) throw e
            if (api.perfLog) api.perfLog('编号互转XML回退', 0, 'exception:' + ((e && e.message) || e))
            return null
        }
    }

    function bracketToCircledEdits(text) {
        const regex = /[（(【\[](\d{1,2})[）)】\]]/g
        const edits = []
        let match
        while ((match = regex.exec(text))) {
            const value = Number(match[1])
            if (value < 1 || value > 20) continue
            edits.push({
                start: match.index,
                end: match.index + match[0].length,
                text: CIRCLED_NUMBERS.charAt(value - 1)
            })
        }
        return edits
    }

    function circledToBracketEdits(text) {
        const regex = /[\u2460-\u2473]/g
        const edits = []
        let match
        while ((match = regex.exec(text))) {
            edits.push({
                start: match.index,
                end: match.index + 1,
                text: '（' + (match[0].charCodeAt(0) - 0x2460 + 1) + '）'
            })
        }
        return edits
    }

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

    function insertNoteMark() {
        insertText('※')
    }

    function openSymbolsDialog() {
        const app = api.getApp()
        if (!app || !app.CommandBars || typeof app.CommandBars.ExecuteMso !== 'function') {
            throw new Error('当前 WPS 不支持打开符号对话框')
        }
        app.CommandBars.ExecuteMso('SymbolsDialog')
    }

    function insertIntervalLine() {
        api.withBulk('插入间隔线', function () {
            const selection = api.getSelection()
            selection.TypeText('\r')
            const paragraph = selection.Paragraphs.Item(1)
            const border = paragraph.Format.Borders.Item(-3)
            border.LineStyle = api.ENUM.lineStyleSingle
            border.LineWidth = api.ENUM.lineWidth225pt
            border.Color = api.ENUM.colorRed
        })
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

    function baseName(path) {
        return String(path).replace(/^.*[\\\/]/, '').replace(/\.[^.]+$/, '')
    }

    function fitShapeWidth(shape, selection) {
        try {
            const page = selection.PageSetup
            const maxWidth = page.PageWidth - page.LeftMargin - page.RightMargin
            if (shape.Width > maxWidth) {
                const ratio = maxWidth / shape.Width
                shape.Width = maxWidth
                shape.Height = shape.Height * ratio
            }
        } catch (e) { }
    }

    function insertExcelFile() {
        const files = pickFiles('选择 Excel 文件', 'Excel 工作簿', '*.xlsx;*.xls')
        if (!files.length) return

        let failed = 0
        api.withBulk('插入 Excel 文件', function () {
            const selection = api.getSelection()
            for (let i = 0; i < files.length; i++) {
                try {
                    if (i > 0) {
                        try { selection.Collapse(0) } catch (e) { }
                        selection.TypeText('\r')
                    }
                    const classType = /\.xls$/i.test(files[i]) ? 'Excel.Sheet.8' : 'Excel.Sheet.12'
                    const label = baseName(files[i])
                    let shape = null
                    try {
                        if (selection.InlineShapes && typeof selection.InlineShapes.AddOLEObject === 'function') {
                            shape = selection.InlineShapes.AddOLEObject(classType, files[i], false, false, '', 0, label)
                        }
                    } catch (e) {
                        console.warn('InlineShapes 嵌入 Excel 失败，改用浮动对象', e)
                    }
                    if (!shape) {
                        shape = api.getDocument().Shapes.AddOLEObject(classType, files[i], false, false, '', 0, label)
                    }
                    if (!shape) {
                        // 最后回退为普通插入：部分 WPS 版本不支持 Excel OLE，会退化成表格
                        selection.Range.InsertFile(files[i], undefined, false, false, false)
                    } else {
                        fitShapeWidth(shape, selection)
                    }
                } catch (e) {
                    failed++
                    console.warn('插入 Excel 文件失败：' + files[i], e)
                }
            }
        })
        if (failed) {
            api.notify('有 ' + failed + ' 个 Excel 文件嵌入失败，可用“插入 → 对象”手动插入')
        }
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

        const xmlCount = tryBracketXml('括号转带圈编号', bracketToCircledEdits)
        if (xmlCount !== null) {
            if (!xmlCount) api.notify('未找到可转换的括号编号')
            return
        }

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

        const xmlCount = tryBracketXml('圆圈转括号编号', circledToBracketEdits)
        if (xmlCount !== null) {
            if (!xmlCount) api.notify('未找到可转换的圆圈编号')
            return
        }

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
            ? selection.Text.replace(/\u0007/g, '').trim()
            : ''
        const placeholder = multiLine ? ['××××××文件', '××××××文件'] : ['××××××文件']
        const lines = selected
            ? selected.split(/[\r\n|]/).map(function (line) { return line.trim() }).filter(Boolean)
            : placeholder
        const docNumber = api.getSettings().general.redHeaderNumber === false ? '' : '××××〔20××〕×号'

        api.withBulk('插入红头', function () {
            const doc = api.getDocument()
            const selection = api.getSelection()
            const start = selection.Range.Start
            // WPS 的 TypeText 会把字符串里的 \r 当成普通换行甚至吞掉，
            // 多行红头必须逐行输入并用 TypeText('\r') 分段。
            for (let i = 0; i < lines.length; i++) {
                if (i > 0) selection.TypeText('\r')
                selection.TypeText(lines[i])
            }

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

    const REL_H_PAGE = 1
    const REL_H_COLUMN = 2
    const REL_V_PAGE = 1
    const REL_V_PARAGRAPH = 2

    function addShapeLine(left, top, width, height, weight, color, dash, hPos, vPos) {
        const selection = api.getSelection()
        const shapes = api.getDocument().Shapes
        const line = shapes.AddLine(0, 0, width, height, selection.Range)
        try { line.RelativeHorizontalPosition = hPos } catch (e) { }
        try { line.RelativeVerticalPosition = vPos } catch (e) { }
        try { line.Left = left } catch (e) { }
        try { line.Top = top } catch (e) { }
        try { line.Line.Weight = weight } catch (e) { }
        try { line.Line.ForeColor.RGB = color } catch (e) { }
        try { line.Line.DashStyle = dash } catch (e) { }
        return line
    }

    function groupShapeLines(lines) {
        if (!lines || lines.length < 2) return null
        try {
            const shapes = api.getDocument().Shapes
            const names = lines.map(function (line) { return line.Name }).join(',')
            const range = shapes.Range(names)
            if (range && typeof range.Group === 'function') return range.Group()
        } catch (e) {
            console.warn('函线组合失败，保留独立线条', e)
        }
        return null
    }

    function deleteShapeLines(lines) {
        ;(lines || []).forEach(function (line) {
            try { line.Delete() } catch (e) { }
        })
    }

    function insertBindLine() {
        api.withBulk('插入装订线', function () {
            // 原版：页面左边缘 5mm，两段各 10mm，上段 70–80mm、下段 215–225mm
            const x = 14.17
            const y1 = 198.43
            const y2 = 609.45
            const length = 28.35
            const lines = []
            try {
                lines.push(addShapeLine(x, y1, 0, length, 0.5, 0, 5, REL_H_PAGE, REL_V_PAGE))
                lines.push(addShapeLine(x, y2, 0, length, 0.5, 0, 5, REL_H_PAGE, REL_V_PAGE))
                groupShapeLines(lines)
            } catch (e) {
                deleteShapeLines(lines)
                throw e
            }
        })
    }

    function insertLetterLineBorder(isTop) {
        const selection = api.getSelection()
        selection.TypeText('\r')
        const paragraph = selection.Paragraphs.Item(1)
        const border = paragraph.Format.Borders.Item(isTop ? -1 : -3)
        border.LineStyle = api.ENUM.lineStyleSingle
        border.LineWidth = api.ENUM.lineWidth225pt
        border.Color = api.ENUM.colorRed
    }

    function insertLetterLine(isTop) {
        const name = isTop ? '插入函线（上沿）' : '插入函线（下沿）'
        api.withBulk(name, function () {
            const width = 481.9
            const gap = 2.6
            const lines = []
            try {
                // 原版：170mm 宽，粗 2pt + 细 0.75pt，间隔 2.6pt
                if (isTop) {
                    // 上沿锚定栏、段落；水平 -2.27pt，垂直 9.41pt
                    lines.push(addShapeLine(-2.27, 9.41, width, 0, 2, api.ENUM.colorRed, 1, REL_H_COLUMN, REL_V_PARAGRAPH))
                    lines.push(addShapeLine(-2.27, 9.41 + gap, width, 0, 0.75, api.ENUM.colorRed, 1, REL_H_COLUMN, REL_V_PARAGRAPH))
                } else {
                    // 下沿锚定页面；水平 2mm、垂直 270mm
                    lines.push(addShapeLine(5.67, 765.35, width, 0, 2, api.ENUM.colorRed, 1, REL_H_PAGE, REL_V_PAGE))
                    lines.push(addShapeLine(5.67, 765.35 + gap, width, 0, 0.75, api.ENUM.colorRed, 1, REL_H_PAGE, REL_V_PAGE))
                }
                groupShapeLines(lines)
            } catch (e) {
                deleteShapeLines(lines)
                console.warn('图形函线失败，退化为段落边框', e)
                insertLetterLineBorder(isTop)
                api.notify('当前 WPS 不支持图形函线，已退化为段落边框')
            }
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
        insertNoteMark: insertNoteMark,
        openSymbolsDialog: openSymbolsDialog,
        insertIntervalLine: insertIntervalLine,
        insertBindLine: insertBindLine,
        insertWordFiles: insertWordFiles,
        insertExcelFile: insertExcelFile,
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
