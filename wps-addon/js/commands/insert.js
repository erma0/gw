(function (global) {
    const api = global.GwApi
    const CIRCLED_NUMBERS = '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'
    const PLACEHOLDERS = {
        redHeader: '请在此输入发文单位的名称',
        redHeaderMulti: '此处输入单位名称\r多个发文机关请回车',
        mark: '文件',
        docNumber: '××××〔20××〕×号',
        tailNote: '（此页无正文）'
    }

    function settingsOrg() {
        try {
            const settings = api.getSettings() || {}
            return settings.org || {}
        } catch (e) {
            return {}
        }
    }

    // 单位信息未配置时逐字回到现有占位（单测只加载 insert.js 时同样兼容）
    function resolveOrg(part, options) {
        if (global.GwOrg && typeof global.GwOrg.resolve === 'function') {
            return global.GwOrg.resolve(part, settingsOrg(), options || {})
        }
        return { text: PLACEHOLDERS[part] || '', placeholder: true, lines: [] }
    }

    function previewInsert(parts) {
        const lines = parts.filter(function (line) { return !!line })
        if (!lines.length) return true
        return confirm('将插入：\n' + lines.join('\n') + '\n\n确认插入？')
    }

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
            // 公文红色分隔线按版心宽度，挂在当前段落下约 4mm，不改段落边框或缩进。
            const selection = api.getSelection()
            const paragraph = shapeAnchorParagraph(selection)
            // WPS 的页边距参照系已经包含装订线，Left 设为 0 才落在文本区左边界。
            addShapeLine(0, topLetterLineOffset(paragraph), textColumnWidth(selection), 0,
                2.25, api.ENUM.colorRed, 1, REL_H_MARGIN, REL_V_PARAGRAPH)
        })
    }

    function insertFootTable(rows) {
        api.withBulk(rows > 1 ? '插入双行版记' : '插入单行版记', function () {
            const doc = api.getDocument()
            const selection = api.getSelection()
            const table = doc.Tables.Add(selection.Range, rows, 1)

            table.Rows.RelativeVerticalPosition = 0
            table.Rows.VerticalPosition = -999997
            // 版记按当前版心宽度，国标 A4 版心为 156mm（442.2pt）。
            table.PreferredWidth = textColumnWidth(selection)
            table.Rows.Height = 28.5
            // 左对齐会把单元格默认内边距算到版心外，整表偏左约 5.4pt。
            table.Rows.Alignment = api.ENUM.alignCenter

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

    function pickFiles(title, description, extensions, options) {
        const opts = options || {}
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
            // 默认保持原「插入 Word」按文件名排序；汇编按用户选择返回顺序排列
            if (!opts.preserveOrder) files.sort(function (a, b) { return a.localeCompare(b, 'zh-CN') })
            return files
        } catch (e) {
            console.warn('打开文件对话框失败', e)
            const path = prompt('请输入文件完整路径：', '') || ''
            return path ? [path] : []
        }
    }

    function pickWordFiles(options) {
        return pickFiles('选择 Word 文件', 'Word 文件', '*.docx;*.doc', options)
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

    // 线型和间距参考原版 公文部件.dotx，位置按 GB/T 9704—2012 调整。
    // WPS 的 Shape.Left / Top / Width / Height 单位是磅，1pt = 12700 EMU。
    // 版头文本框按当前文档版心宽度适配，便于沿用单位模板；A4 国标页边距下为 156mm。
    // 信函格式双线另按国标固定为 170mm，不跟随版心收缩。
    const HEADER_BOX_HEIGHT = 56.7         // 720000 EMU，20mm
    const HEADER_BLANK_LINE = 28           // 560 twips，28pt 固定行距
    const HEADER_DOCUMENT_COLUMN = 85.05   // 1701 twips，联合发文右侧「文件」列
    // 原版联合表里「文件」是两个 20pt 的字（sz 40），不是 36pt，字号大了会把表格撑歪
    const HEADER_MARK_SIZE = 20
    const HEADER_ROW_HEIGHT = 96.3         // 1926 twips
    const STANDARD_COLUMN_WIDTH = 442.2     // 取不到页面设置时按国标版心 156mm
    const A4_PAGE_WIDTH = 595.3            // 210mm
    const A4_PAGE_HEIGHT = 841.9           // 297mm
    const LETTER_LINE_WIDTH = 481.9        // 170mm
    const LETTER_LINE_GAP = 2.6            // 原版两条线的中心距
    const LETTER_THICK = 2
    const LETTER_THIN = 0.75
    const LETTER_BOTTOM_MARGIN = 56.7      // 20mm
    const LETTER_TEXT_GAP = 11.34          // 4mm
    const LETTER_HEADER_TOP = 85.05        // 30mm
    const HEADER_FONT_SIZE = 36
    const HEADER_LINE_SPACING = 42
    // 方正小标宋简体 36pt、固定行距 42pt，在 WPS 中字面距行顶约 3.4pt，距行底约 3.6pt。
    const HEADER_INSET_TOP = 3.4
    const HEADER_INSET_BOTTOM = 3.6
    const LETTER_SHAPE_PREFIX = 'GwLetterFirstPage_'
    const BIND_LINE_LEFT = 14.2            // 5mm
    const BIND_LINE_TOP = 198.45           // 外订眼距上页边 70mm
    const BIND_LINE_LENGTH = 28.35         // 向内延伸 10mm
    const REL_H_MARGIN = 0
    const REL_H_PAGE = 1
    const REL_V_PAGE = 1
    const REL_V_PARAGRAPH = 2
    const REL_V_LINE = 3
    const WRAP_TOP_AND_BOTTOM = 4
    const WRAP_NONE = 3

    function safe(fn) {
        try { fn() } catch (e) { }
    }

    function textColumnWidth(selection) {
        try {
            const page = selection.PageSetup
            const gutter = Number(page.Gutter) || 0
            const width = page.PageWidth - page.LeftMargin - page.RightMargin - gutter
            // 多节文档里 PageSetup 会返回 9999999 这类哨兵值，按国标版心兜底
            return width > 100 && width < 1000 ? width : STANDARD_COLUMN_WIDTH
        } catch (e) {
            return STANDARD_COLUMN_WIDTH
        }
    }

    function pageWidthOf(selection) {
        try {
            const width = Number(selection.PageSetup.PageWidth)
            return width > 100 && width < 1000 ? width : A4_PAGE_WIDTH
        } catch (e) {
            return A4_PAGE_WIDTH
        }
    }

    function pageHeightOf(selection) {
        try {
            const height = Number(selection.PageSetup.PageHeight)
            return height > 100 && height < 1000 ? height : A4_PAGE_HEIGHT
        } catch (e) {
            return A4_PAGE_HEIGHT
        }
    }

    // 原版 3 个空段都是 28pt 固定行距、左对齐；WPS 回车会继承上一段格式，
    // 所以每生成一段都要重设。
    function formatHeaderGap(paragraph) {
        paragraph.LineSpacingRule = api.ENUM.lineSpaceExactly
        paragraph.LineSpacing = HEADER_BLANK_LINE
        paragraph.Alignment = api.ENUM.alignLeft
        paragraph.SpaceBefore = 0
        paragraph.SpaceAfter = 0
        safe(function () { paragraph.CharacterUnitFirstLineIndent = 0 })
    }

    // 版头要插在光标之前：直接往当前段落打字会套用 28pt 行距，把用户正文的
    // 段落格式改掉。这里改为在当前段落前插入 3 个空段 + 1 个锚点段，正文段落
    // 原样保留在下面。
    function insertHeaderBlankLines(selection, joint) {
        const doc = api.getDocument()
        const start = selection.Paragraphs.Item(1).Range.Start
        for (let i = 0; i < 4; i++) {
            doc.Range(start, start).InsertParagraphBefore()
        }
        for (let i = 0; i < 3; i++) {
            formatHeaderGap(doc.Range(start + i, start + i).Paragraphs.Item(1))
        }
        // 联合版头两行字在 96.3pt 高的表格中居中。补上余量，使字面上缘距版心上沿约 35mm。
        if (joint) doc.Range(start + 2, start + 2).Paragraphs.Item(1).SpaceAfter = 5.8
        // 添加浮动文本框前先恢复锚点的单倍行距。
        const anchor = doc.Range(start + 3, start + 3).Paragraphs.Item(1)
        anchor.LineSpacingRule = 0
        anchor.SpaceBefore = 0
        anchor.SpaceAfter = 0
        safe(function () { anchor.CharacterUnitFirstLineIndent = 0 })
        doc.Range(start + 3, start + 3).Select()
    }

    // 原版文字是 36pt 分散对齐（铺满版头宽度）。WPS 的分散对齐在文字超出框宽时
    // 不会像 Word 那样自动压缩字距，而是折行后被文本框裁掉；这里改用 WPS 自带的
    // 「调整宽度」（Range.FitTextWidth，单位磅）：给定宽度由 WPS 自己排版，
    // 短名称撑满、长名称自动压缩，不用按字数估算。
    // width 传 0 表示不设宽度，交给分散对齐自己铺满（原版联合表右侧「文件」就是这样）。
    function styleHeaderText(range, width, size) {
        const titleFont = api.getSettings().fonts.title
        range.Font.Name = titleFont.name
        range.Font.NameFarEast = titleFont.name
        range.Font.Size = size || 36
        range.Font.Bold = 0
        range.Font.Color = api.ENUM.colorRed
        if (width > 0) {
            // Single 类型但只接受整数磅，向下取整留一点余量，避免压线
            safe(function () { range.FitTextWidth = Math.floor(width) })
        }
        range.ParagraphFormat.Alignment = api.ENUM.alignDistribute
        range.ParagraphFormat.CharacterUnitFirstLineIndent = 0
        range.ParagraphFormat.LineSpacingRule = 0
        range.ParagraphFormat.SpaceBefore = 0
        range.ParagraphFormat.SpaceAfter = 0
    }

    // 老版本“红头带文号”的便利保留：原版版头本身不含文号，
    // 勾选后（默认）在版头空段之后补一行发文字号占位和红色间隔线。
    function appendDocNumber(selection, reuseAnchor) {
        if (api.getSettings().general.redHeaderNumber === false) return
        const doc = api.getDocument()
        const bodyFont = api.getSettings().fonts.body
        if (!reuseAnchor) selection.TypeText('\r')
        const paragraph = selection.Paragraphs.Item(1)
        formatHeaderGap(paragraph)
        // 28pt 文号行下方约 9pt 处是分隔线，线下再空两行放标题。
        paragraph.SpaceAfter = 9 + 2 * HEADER_BLANK_LINE
        paragraph.Alignment = api.ENUM.alignCenter
        selection.Font.Name = bodyFont.name
        selection.Font.NameFarEast = bodyFont.name
        selection.Font.Size = bodyFont.size
        selection.Font.Bold = 0
        selection.Font.Color = 0
        selection.TypeText(resolveOrg('docNumber', { now: new Date() }).text || PLACEHOLDERS.docNumber)
        addShapeLine(0, topLetterLineOffset(paragraph), textColumnWidth(selection), 0,
            2.25, api.ENUM.colorRed, 1, REL_H_MARGIN, REL_V_PARAGRAPH)
        // 正文直接用下面那一段（插入前光标所在的原段落），不再多插一个空段：
        // 原段落有内容就原样保留，是空段才补上正文的行距。
        const nextStart = paragraph.Range.End
        if (nextStart < doc.Content.End) {
            const next = doc.Range(nextStart, nextStart).Paragraphs.Item(1)
            if (!String(next.Range.Text).replace(/[\r\u0007]/g, '').trim()) formatHeaderGap(next)
            doc.Range(nextStart, nextStart).Select()
        } else {
            selection.TypeText('\r')
            const body = selection.Paragraphs.Item(1)
            formatHeaderGap(body)
            body.Format.Borders.Item(-3).LineStyle = api.ENUM.lineStyleNone
        }
    }

    // 选中文字直接套用：单行取第一行，联合取全部行（max 为 0 时不限行数）
    function takeSelectedLines(selection, max, remove) {
        if (!api.hasSelection(selection)) return []
        const text = (selection.Text || '').replace(/\u0007/g, '').trim()
        if (!text) return []
        const lines = text.split(/[\r\n|]/).map(function (line) { return line.trim() }).filter(Boolean)
        if (!lines.length) return []
        if (remove !== false) selection.Delete()
        return max > 0 ? lines.slice(0, max) : lines
    }

    function insertRedHeaderSingle() {
        const selection = api.getSelection()
        // 先读取选区做预览，确认后才删除原文，取消预览不能破坏选区内容。
        const picked = takeSelectedLines(selection, 1, false)
        const redHeader = resolveOrg('redHeader')
        const docNumber = api.getSettings().general.redHeaderNumber === false
            ? null : resolveOrg('docNumber', { now: new Date() })
        const docNumberPreview = !!docNumber && (!docNumber.placeholder || settingsOrg().useCurrentDate === true)
        let headerText = picked[0]
        if (!headerText) {
            headerText = redHeader.text || PLACEHOLDERS.redHeader
        }
        const needPreview = docNumberPreview || (!picked[0] && !redHeader.placeholder)
        if (needPreview && !previewInsert([
            '发文机关：' + headerText,
            docNumberPreview ? '发文字号：' + docNumber.text : ''
        ])) return
        api.withBulk('插入单行发文机关', function () {
            if (picked.length) selection.Delete()
            insertHeaderBlankLines(selection)

            const width = textColumnWidth(selection)
            const box = api.getDocument().Shapes.AddTextbox(
                1, 0, 0, width, HEADER_BOX_HEIGHT, selection.Range
            )
            box.WrapFormat.Type = WRAP_TOP_AND_BOTTOM
            // 三个 28pt 空段加框内留白，补 3pt 后字面上缘距版心上沿约 35mm。
            // 相对页边距定位时 Left 为 0，WPS 已把装订线计入版心起点。
            positionShape(box, REL_H_MARGIN, REL_V_LINE, 0, 3)
            // 原版文本框左右各留 9pt 环绕距离
            safe(function () { box.WrapFormat.DistanceLeft = 9 })
            safe(function () { box.WrapFormat.DistanceRight = 9 })
            safe(function () { box.Fill.Visible = -1 })
            safe(function () { box.Fill.ForeColor.RGB = 0xFFFFFF })
            safe(function () { box.Line.Visible = 0 })
            const frame = box.TextFrame
            safe(function () { frame.VerticalAnchor = 3 })
            // WPS 里 WordWrap 关掉会按文字宽度回缩图形，必须保持换行
            safe(function () { frame.WordWrap = -1 })
            safe(function () { frame.MarginLeft = 0 })
            safe(function () { frame.MarginRight = 0 })
            safe(function () { frame.MarginTop = 0 })
            safe(function () { frame.MarginBottom = 0 })
            frame.TextRange.Text = headerText
            styleHeaderText(frame.TextRange, width)

            // 上下型环绕已将锚点段排到框下，锚点本身计入文号上方的两行留白。
            formatHeaderGap(selection.Paragraphs.Item(1))
            selection.TypeText('\r')
            formatHeaderGap(selection.Paragraphs.Item(1))
            appendDocNumber(selection)
        })
    }

    // 简洁版红头只放单位名称和一条与版心等宽的红色分隔线，不带“文件”、
    // 空段和发文字号，供内部简版使用；需要完整信函双线时用「信函格式首页」。
    function estimateLineWidth(text, size) {
        let units = 0
        for (let i = 0; i < text.length; i++) {
            units += text.charCodeAt(i) > 255 ? 1 : 0.55
        }
        return units * size
    }

    function unitName(value) {
        return String(value || '').replace(/\s*文件\s*$/, '').trim()
    }

    function configuredUnitName() {
        const org = settingsOrg()
        return unitName(org.name) || unitName(org.shortName)
    }

    function insertSimpleRedHeader() {
        const selection = api.getSelection()
        const picked = takeSelectedLines(selection, 1, false)
        const orgName = configuredUnitName()
        const pickedName = unitName(picked[0])
        if (picked.length && (!pickedName || /[\r\n|\u0007]/.test(String(selection.Text).trim()))) {
            api.notify('请只选中一行单位名称，或取消选区后使用单位信息')
            return
        }
        const text = pickedName || orgName || PLACEHOLDERS.redHeader
        if (!pickedName && orgName && !previewInsert([
            '发文机关：' + text,
            '版式：居中红字 + 版心宽 2.25pt 红色分隔线（不带“文件”和空段、文号）'
        ])) return

        api.withBulk('插入简洁版红头', function () {
            const doc = api.getDocument()
            if (picked.length) selection.Delete()
            const current = api.getSelection()
            const start = current.Paragraphs.Item(1).Range.Start
            doc.Range(start, start).InsertParagraphBefore()
            doc.Range(start, start).Select()

            const active = api.getSelection()
            active.TypeText(text)
            const paragraph = active.Paragraphs.Item(1)
            paragraph.Alignment = api.ENUM.alignCenter
            paragraph.LineSpacingRule = api.ENUM.lineSpaceExactly
            paragraph.LineSpacing = HEADER_LINE_SPACING
            paragraph.SpaceBefore = 0
            safe(function () { paragraph.CharacterUnitFirstLineIndent = 0 })
            safe(function () { paragraph.CharacterUnitLeftIndent = 0 })
            safe(function () { paragraph.CharacterUnitRightIndent = 0 })
            safe(function () { paragraph.FirstLineIndent = 0 })
            safe(function () { paragraph.LeftIndent = 0 })
            safe(function () { paragraph.RightIndent = 0 })

            const titleFont = api.getSettings().fonts.title
            const range = paragraph.Range
            range.Font.Name = titleFont.name
            range.Font.NameFarEast = titleFont.name
            range.Font.Size = HEADER_FONT_SIZE
            range.Font.Bold = 0
            range.Font.Color = api.ENUM.colorRed
            const columnWidth = textColumnWidth(active)
            if (estimateLineWidth(text, HEADER_FONT_SIZE) > columnWidth - 4) {
                safe(function () { range.FitTextWidth = Math.floor(columnWidth) })
            }

            // 给红线和后续正文留出空隙，不改原正文行距；单红线按线宽中心再下移半线宽。
            paragraph.SpaceAfter = 22
            safe(function () { paragraph.KeepWithNext = -1 })
            addShapeLine(0, headerLineOffset(2.25), columnWidth, 0,
                2.25, api.ENUM.colorRed, 1, REL_H_MARGIN, REL_V_PARAGRAPH)

            // 光标落到原正文段落，后续继续输入不会粘在红头上
            const nextStart = paragraph.Range.End
            if (nextStart < doc.Content.End) doc.Range(nextStart, nextStart).Select()
        })
    }

    function headerLineOffset(weight) {
        const lineWeight = Number(weight) || LETTER_THICK
        return Math.round((HEADER_LINE_SPACING - HEADER_INSET_BOTTOM + LETTER_TEXT_GAP + lineWeight / 2) * 1000) / 1000
    }

    function hasLetterHeader(shapes) {
        for (let i = 1; i <= shapes.Count; i++) {
            if (String(shapes.Item(i).Name).indexOf(LETTER_SHAPE_PREFIX) === 0) return true
        }
        return false
    }

    function insertLetterFormat() {
        const doc = api.getDocument()
        if (hasLetterHeader(doc.Shapes)) {
            api.notify('已有信函首页部件，请直接编辑红头，或移除原部件后重新插入')
            return
        }
        const text = configuredUnitName() || PLACEHOLDERS.redHeader
        if (!previewInsert([
            '信函格式首页：' + text,
            '红头距页顶约 30 mm，上双线距红头约 4 mm，下双线距页底 20 mm。两组双线均长 170 mm。',
            '保留现有纸张、页边距、正文及页码。发文字号、标题和版记请按需另排。'
        ])) return

        api.withBulk('插入信函格式首页', function () {
            // 挂到首页首段，用上下型环绕留出正文区。插入额外锚点段会触发原首段的段前分页。
            doc.Range(0, 0).Select()
            const active = api.getSelection()
            const pageWidth = pageWidthOf(active)
            if (pageWidth < LETTER_LINE_WIDTH) throw new Error('当前纸张宽度不足 170 mm，无法放置信函双线')
            const left = centeredLeft(pageWidth, STANDARD_COLUMN_WIDTH)
            const top = LETTER_HEADER_TOP - HEADER_INSET_TOP
            const created = []
            try {
                const box = doc.Shapes.AddTextbox(1, 0, 0, STANDARD_COLUMN_WIDTH, HEADER_BOX_HEIGHT, active.Range)
                created.push(box)
                box.WrapFormat.Type = WRAP_TOP_AND_BOTTOM
                box.WrapFormat.DistanceBottom = 12
                positionShape(box, REL_H_PAGE, REL_V_PAGE, left, top)
                box.Fill.Visible = 0
                box.Line.Visible = 0
                const frame = box.TextFrame
                frame.VerticalAnchor = 1
                frame.WordWrap = -1
                frame.MarginLeft = frame.MarginRight = frame.MarginTop = frame.MarginBottom = 0
                frame.TextRange.Text = text
                // 156mm 是容纳名称的宽度，短名称保持自然字距。
                const fitWidth = estimateLineWidth(text, HEADER_FONT_SIZE) > STANDARD_COLUMN_WIDTH - 4
                    ? STANDARD_COLUMN_WIDTH : 0
                styleHeaderText(frame.TextRange, fitWidth, HEADER_FONT_SIZE)
                const format = frame.TextRange.ParagraphFormat
                format.Alignment = api.ENUM.alignCenter
                format.LineSpacingRule = api.ENUM.lineSpaceExactly
                format.LineSpacing = HEADER_LINE_SPACING
                created.push(...drawLetterPair(active, top + headerLineOffset(), REL_V_PAGE, true))
                created.push(...drawLetterPair(active, bottomLetterTop(active), REL_V_PAGE, false))
                created.forEach(function (shape, i) { shape.Name = LETTER_SHAPE_PREFIX + i })
                doc.Range(0, 0).Select()
            } catch (e) {
                deleteShapes(created)
                throw e
            }
        })
    }

    function insertRedHeaderMulti() {
        const selection = api.getSelection()
        // 先读取选区做预览，确认后才删除原文，取消预览不能破坏选区内容。
        const picked = takeSelectedLines(selection, 0, false)
        const resolved = resolveOrg('redHeaderMulti')
        const markResolved = resolveOrg('mark')
        const markText = markResolved.placeholder ? PLACEHOLDERS.mark : markResolved.text
        let lines = picked
        const docNumber = api.getSettings().general.redHeaderNumber === false
            ? null : resolveOrg('docNumber', { now: new Date() })
        const docNumberPreview = !!docNumber && (!docNumber.placeholder || settingsOrg().useCurrentDate === true)
        let needPreview = docNumberPreview || !markText
        if (!lines.length) {
            lines = resolved.lines && resolved.lines.length ? resolved.lines.slice() : []
            if (lines.length) needPreview = true
        }
        if (lines.length > 2 && !confirm('联合发文机关共 ' + lines.length + ' 行，超过版头两行容量，可能超出高度。\n是否继续？')) return
        if (needPreview && !previewInsert([
            '联合发文机关：' + (lines.length ? lines.join('、') : (resolved.text || PLACEHOLDERS.redHeaderMulti)),
            '机关标志：' + (markText || '无'),
            docNumberPreview ? '发文字号：' + docNumber.text : ''
        ])) return
        api.withBulk('插入联合发文机关', function () {
            if (picked.length) selection.Delete()
            insertHeaderBlankLines(selection, true)

            const doc = api.getDocument()
            const width = textColumnWidth(selection)
            const agencyWidth = markText ? width - HEADER_DOCUMENT_COLUMN : width
            const table = doc.Tables.Add(selection.Range, 1, markText ? 2 : 1)
            table.Rows.Alignment = api.ENUM.alignCenter
            table.Rows.HeightRule = 1
            table.Rows.Height = HEADER_ROW_HEIGHT
            table.Columns.Item(1).Width = agencyWidth
            if (markText) table.Columns.Item(2).Width = HEADER_DOCUMENT_COLUMN
            table.Borders.OutsideLineStyle = api.ENUM.lineStyleNone
            table.Borders.InsideLineStyle = api.ENUM.lineStyleNone
            safe(function () { table.LeftPadding = 0 })
            safe(function () { table.RightPadding = 0 })

            const agency = table.Cell(1, 1)
            agency.Range.Text = lines.length ? lines.join('\r')
                : (resolved.text || PLACEHOLDERS.redHeaderMulti)
            agency.VerticalAlignment = 1
            // 原版两个单元格都是白色底纹
            safe(function () { agency.Shading.BackgroundPatternColor = 0xFFFFFF })
            styleHeaderText(agency.Range, agencyWidth)
            agency.Range.ParagraphFormat.LineSpacingRule = api.ENUM.lineSpaceExactly
            agency.Range.ParagraphFormat.LineSpacing = HEADER_LINE_SPACING

            if (markText) {
                const mark = table.Cell(1, 2)
                mark.Range.Text = markText
                mark.VerticalAlignment = 1
                safe(function () { mark.Shading.BackgroundPatternColor = 0xFFFFFF })
                styleHeaderText(mark.Range, 0, HEADER_MARK_SIZE)
            }

            // 表后插两行，文号复用表格留下的锚点空段。若宿主未保留空段，先隔开原正文。
            const end = table.Range.End
            for (let i = 0; i < 2; i++) doc.Range(end, end).InsertParagraphBefore()
            for (let i = 0; i < 2; i++) {
                formatHeaderGap(doc.Range(end + i, end + i).Paragraphs.Item(1))
            }
            const anchor = doc.Range(end + 2, end + 2)
            if (String(anchor.Paragraphs.Item(1).Range.Text).replace(/[\r\u0007]/g, '')) {
                anchor.InsertParagraphBefore()
            }
            doc.Range(end + 2, end + 2).Select()
            appendDocNumber(selection, true)
        })
    }

    function addShapeLine(left, top, width, height, weight, color, dash, hPos, vPos) {
        const selection = api.getSelection()
        const shapes = api.getDocument().Shapes
        const line = shapes.AddLine(0, 0, width, height, selection.Range)
        // WPS 的 AddLine 会把坐标取整到整磅（170mm 存成 481pt），建完再写一次小数尺寸
        if (width) safe(function () { line.Width = width })
        if (height) safe(function () { line.Height = height })
        safe(function () { line.WrapFormat.Type = WRAP_NONE })
        try {
            positionShape(line, hPos, vPos, left, top)
            line.Line.Weight = weight
            line.Line.ForeColor.RGB = color
            line.Line.DashStyle = dash
        } catch (e) {
            deleteShapes([line])
            throw e
        }
        return line
    }

    function groupShapeLines(lines) {
        if (!lines || lines.length < 2) return null
        const shapes = api.getDocument().Shapes
        const names = lines.map(function (line) { return line.Name })
        // WPS 只认数组形态的 Shapes.Range，逗号字符串会报错
        const attempts = [names, names.join(',')]
        for (let i = 0; i < attempts.length; i++) {
            try {
                const range = shapes.Range(attempts[i])
                if (range && typeof range.Group === 'function') return range.Group()
            } catch (e) { }
        }
        console.warn('公文部件图形组合失败，保留独立线条')
        return null
    }

    function deleteShapes(shapes) {
        shapes.forEach(function (shape) {
            try { shape.Delete() } catch (e) { }
        })
    }

    // WPS 第一次设置 Left/Top 时可能把参照系切回栏/段落。先初始化坐标，再指定参照系并定位。
    function positionShape(shape, hPos, vPos, left, top) {
        shape.Left = left
        shape.Top = top
        shape.RelativeHorizontalPosition = hPos
        shape.RelativeVerticalPosition = vPos
        shape.Left = left
        shape.Top = top
    }

    function centeredLeft(pageWidth, width) {
        return Math.round((pageWidth - width) / 2 * 1000) / 1000
    }

    function bottomLetterTop(selection) {
        // Shape.Top 指向线条中心，按粗线外缘计算距下页边的距离。
        return Math.round((pageHeightOf(selection) - LETTER_BOTTOM_MARGIN - LETTER_THICK / 2 - LETTER_LINE_GAP) * 1000) / 1000
    }

    function drawLetterPair(selection, top, vPos, isTop) {
        const left = centeredLeft(pageWidthOf(selection), LETTER_LINE_WIDTH)
        return drawLinePair(left, top, vPos, LETTER_LINE_GAP, LETTER_LINE_WIDTH, 0,
            isTop ? LETTER_THICK : LETTER_THIN, isTop ? LETTER_THIN : LETTER_THICK, api.ENUM.colorRed, 1)
    }

    // WPS 组合时可能把最后创建的线当成局部原点。先画下线，再在 (0,0) 画上线，最后定位整组。
    function drawLinePair(left, top, vPos, gap, width, height, firstWeight, secondWeight, color, dash) {
        const lines = []
        try {
            lines.push(addShapeLine(0, gap, width, height, secondWeight, color, dash, REL_H_PAGE, REL_V_PAGE))
            lines.push(addShapeLine(0, 0, width, height, firstWeight, color, dash, REL_H_PAGE, REL_V_PAGE))
            const group = groupShapeLines(lines)
            if (group) {
                lines.splice(0, 2, group)
                safe(function () { group.WrapFormat.Type = WRAP_NONE })
                positionShape(group, REL_H_PAGE, vPos, left, top)
            } else {
                positionShape(lines[0], REL_H_PAGE, vPos, left, top + gap)
                positionShape(lines[1], REL_H_PAGE, vPos, left, top)
            }
            return lines
        } catch (e) {
            deleteShapes(lines)
            throw e
        }
    }

    // 浮动线条直接挂在光标所在段落上，不再新建空段或改写段落格式：
    // 原版构建基块插入正文时也不增加段落数，插装订线/函线不应把正文顶位。
    function shapeAnchorParagraph(selection) {
        return selection.Paragraphs.Item(1)
    }

    function insertBindLine() {
        api.withBulk('插入装订线', function () {
            const selection = api.getSelection()
            if (api.hasSelection(selection)) selection.Collapse(api.ENUM.collapseEnd)
            shapeAnchorParagraph(selection)
            const gap = pageHeightOf(selection) - 2 * BIND_LINE_TOP - BIND_LINE_LENGTH
            drawLinePair(BIND_LINE_LEFT, BIND_LINE_TOP, REL_V_PAGE, gap, 0, BIND_LINE_LENGTH, 0.5, 0.5, 0, 5)
        })
    }

    function paragraphLineHeight(paragraph, fontSize) {
        // 有下一段时用两段顶部差，能覆盖自动行距、文档网格和多行段落
        try {
            const next = paragraph.Next(1)
            if (next && next.Range) {
                const top = Number(paragraph.Range.Information(6))
                const nextTop = Number(next.Range.Information(6))
                if (top > 0 && nextTop > top && nextTop - top < 400) {
                    const after = Number(paragraph.SpaceAfter) || 0
                    const nextBefore = Number(next.SpaceBefore) || 0
                    return Math.max(fontSize, nextTop - top - after - nextBefore)
                }
            }
        } catch (e) { }
        const rule = Number(paragraph.LineSpacingRule)
        const spacing = Number(paragraph.LineSpacing)
        let lineCount = 1
        try {
            const measured = Number(paragraph.Range.ComputeStatistics(1))
            if (Number.isFinite(measured) && measured > 0 && measured < 100) lineCount = measured
        } catch (e) { }
        const oneLine = rule === api.ENUM.lineSpaceExactly && spacing > 0 ? spacing : fontSize * 1.3
        return oneLine * lineCount
    }

    // 段落行高里含字下留白，按字号扣掉约 0.2 个字高的下沉量，再留 4mm。
    function lineOffset(height, fontSize) {
        return Math.max(0, height - fontSize * 0.2 + LETTER_TEXT_GAP)
    }

    // 上沿函线距当前段落文字底部约 4mm。整套信函格式按 36pt、42pt 固定行距计算。
    function topLetterLineOffset(paragraph) {
        const measuredSize = Number(paragraph.Range.Font.Size)
        const fontSize = Number.isFinite(measuredSize) && measuredSize > 0 && measuredSize < 300
            ? measuredSize : 16
        const height = paragraphLineHeight(paragraph, fontSize)
        const isHeader = fontSize === HEADER_FONT_SIZE && Number(paragraph.LineSpacing) === HEADER_LINE_SPACING &&
            Number(paragraph.LineSpacingRule) === api.ENUM.lineSpaceExactly
        const offset = isHeader ? height - HEADER_LINE_SPACING + headerLineOffset() : lineOffset(height, fontSize)
        return Math.round(offset * 1000) / 1000
    }

    function insertLetterLine(isTop) {
        const name = isTop ? '插入函线（上沿）' : '插入函线（下沿）'
        api.withBulk(name, function () {
            const selection = api.getSelection()
            if (api.hasSelection(selection)) selection.Collapse(api.ENUM.collapseEnd)
            const paragraph = shapeAnchorParagraph(selection)
            const top = isTop ? topLetterLineOffset(paragraph) : bottomLetterTop(selection)
            drawLetterPair(selection, top, isTop ? REL_V_PARAGRAPH : REL_V_PAGE, isTop)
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
            selection.TypeText(resolveOrg('tailNote').text || PLACEHOLDERS.tailNote)
            selection.TypeText('\r')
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

    // 版记默认插入空表；配置抄送/印发机关后，用这个独立入口先预览再填充
    function currentTable() {
        const selection = api.getSelection()
        try {
            if (selection.Tables && Number(selection.Tables.Count) > 0) return selection.Tables.Item(1)
        } catch (e) { }
        try {
            if (selection.Information(api.ENUM.informationInTable)) return selection.Range.Tables.Item(1)
        } catch (e) { }
        return null
    }

    function fillFootTable() {
        const table = currentTable()
        if (!table) {
            api.notify('请将光标放在版记表格内再填充')
            return
        }
        const cc = resolveOrg('ccLine')
        const printer = resolveOrg('printerLine', { now: new Date() })
        const ccText = cc.placeholder ? '' : cc.text
        const printerText = printer.placeholder ? '' : printer.text
        if (!ccText && !printerText) {
            api.notify('请先在「单位信息」中填写抄送机关或印发机关')
            return
        }
        const rows = Number(table.Rows.Count)
        if ((rows !== 1 && rows !== 2) || Number(table.Columns.Count) !== 1) {
            api.notify('请将光标放在一列的单行或双行版记表格内')
            return
        }
        const entries = []
        let warning = ''
        if (ccText) entries.push({ row: 1, text: ccText })
        if (printerText && rows === 1 && ccText) {
            warning = '\n\n单行版记只填抄送行，印发行请改用双行版记。'
        } else if (printerText) {
            entries.push({ row: rows, text: printerText })
            if (rows === 1) warning = '\n\n只配置了印发机关，将把单行版记第 1 行作为印发行。'
        }
        const preview = entries.map(function (entry) {
            return '第 ' + entry.row + ' 行：' + entry.text
        }).join('\n')
        if (!confirm('将填充版记：\n' + preview + warning + '\n\n确认覆盖以上行的原有内容？')) return
        api.withBulk('填充版记', function () {
            entries.forEach(function (entry) {
                const cell = table.Cell(entry.row, 1)
                cell.Range.Text = entry.text
                api.setRangeFont(cell.Range.Font, api.FONTS.foot)
            })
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
        pickFiles: pickFiles,
        pickWordFiles: pickWordFiles,
        insertExcelFile: insertExcelFile,
        insertSingleFootTable: insertSingleFootTable,
        insertDoubleFootTable: insertDoubleFootTable,
        fillFootTable: fillFootTable,
        insertText: insertText,
        convertBracketsToCircled: convertBracketsToCircled,
        convertCircledToBrackets: convertCircledToBrackets,
        insertRedHeaderSingle: insertRedHeaderSingle,
        insertSimpleRedHeader: insertSimpleRedHeader,
        insertLetterFormat: insertLetterFormat,
        insertRedHeaderMulti: insertRedHeaderMulti,
        insertTopLetterLine: insertTopLetterLine,
        insertBottomLetterLine: insertBottomLetterLine,
        processTail: processTail
    }
})(window)
