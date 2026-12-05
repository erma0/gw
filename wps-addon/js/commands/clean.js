(function (global) {
    const api = global.GwApi
    let batchDepth = 0
    let suppressConfirm = false

    function confirmIf(question) {
        return suppressConfirm || confirm(question)
    }

    function bulk(name, action) {
        if (batchDepth > 0) {
            action()
            return
        }
        api.withBulk(name, action)
    }

    function runBatch(actions) {
        if (!actions || !actions.length) {
            return { done: 0, failed: 0, errors: [], timings: [], totalMs: 0 }
        }
        batchDepth++
        suppressConfirm = true
        let done = 0
        const errors = []
        const timings = []
        const started = Date.now()
        try {
            api.withBulk('批量清理', function () {
                actions.forEach(function (name) {
                    const fn = global.GwClean && global.GwClean[name]
                    const itemStart = Date.now()
                    if (typeof fn !== 'function') {
                        errors.push({ name: name, message: '当前版本不支持该清理项' })
                        timings.push({ name: name, ms: 0, failed: true })
                        return
                    }
                    try {
                        fn()
                        done++
                        timings.push({ name: name, ms: Date.now() - itemStart })
                    } catch (e) {
                        console.warn('清理失败', name, e)
                        errors.push({ name: name, message: e && e.message ? e.message : String(e) })
                        timings.push({ name: name, ms: Date.now() - itemStart, failed: true })
                    }
                })
            })
        } finally {
            suppressConfirm = false
            batchDepth--
        }
        const totalMs = Date.now() - started
        if (api.perfLog) {
            api.perfLog('清理向导', totalMs, done + '项成功/' + errors.length + '项失败')
        }
        return { done: done, failed: errors.length, errors: errors, timings: timings, totalMs: totalMs }
    }

    const DEFAULT_RULES = [
        { wildcard: true, find: '\\[([0-9]{1,4})\\]', replace: '〔\\1〕' },
        { wildcard: true, find: '【([0-9]{1,4})】', replace: '〔\\1〕' },
        { wildcard: false, find: '...', replace: '……' },
        { wildcard: false, find: '---', replace: '——' }
    ]

    function hasSelectionOrConfirm(title) {
        const selection = api.getSelection()
        if (api.hasSelection(selection)) return true
        return confirmIf('您未选定范围，将执行全局操作。\n继续执行“' + title + '”？')
    }

    function wordReplace(wildcard, findText, replaceText, selectionOnly) {
        const target = selectionOnly ? api.getSelection() : api.getDocument().Content
        const find = target.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()
        find.Execute(findText, false, false, wildcard, false, false, true, selectionOnly ? 0 : 1, false, replaceText, 2)
    }

    function removeAllSpaces() {
        if (!hasSelectionOrConfirm('删除所有空白')) return
        const selectionOnly = api.hasSelection(api.getSelection())
        bulk('删除所有空白', function () {
            wordReplace(false, '^w', '', selectionOnly)
            wordReplace(false, '　', '', selectionOnly)
        })
        api.getApp().StatusBar = '已删除所有空白'
    }

    function removeEmptyLines() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !confirmIf('您未选定范围，将删除全文空行。\n继续执行？')) return

        let count = 0
        bulk('删除空行', function () {
            const paragraphs = selectionOnly ? selection.Paragraphs : api.getDocument().Paragraphs
            for (let i = paragraphs.Count; i >= 1; i--) {
                if (i === paragraphs.Count) continue
                const paragraph = paragraphs.Item(i)
                if (paragraph.Range.Text.replace(/[\s\u3000]/g, '')) continue
                try {
                    if (paragraph.Range.Information(api.ENUM.informationInTable)) continue
                } catch (e) { }
                if (paragraph.Range.InlineShapes.Count > 0) continue
                paragraph.Range.Delete()
                count++
            }
        })
        api.getApp().StatusBar = '已删除 ' + count + ' 个空行'
    }

    function removeHyperlinks() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !confirmIf('未选定范围，将删除全文超链接（保留页码、目录等其他域）。继续？')) return

        let count = 0
        bulk('删除超链接', function () {
            const doc = api.getDocument()
            const fields = selectionOnly ? selection.Fields : doc.Fields
            for (let i = fields.Count; i >= 1; i--) {
                const field = fields.Item(i)
                if (field.Type !== api.ENUM.fieldHyperlink) continue
                try {
                    field.Unlink()
                    count++
                } catch (e) {
                    try {
                        field.Delete()
                        count++
                    } catch (err) {
                        console.warn('删除超链接域失败', err)
                    }
                }
            }

            const links = selectionOnly ? selection.Range.Hyperlinks : doc.Hyperlinks
            for (let i = links.Count; i >= 1; i--) {
                try {
                    links.Item(i).Delete()
                    count++
                } catch (e) {
                    console.warn('删除超链接失败', e)
                }
            }
        })
        api.getApp().StatusBar = '已删除 ' + count + ' 个超链接'
    }

    function removeGraphics() {
        if (!hasSelectionOrConfirm('删除图片图表')) return
        const selectionOnly = api.hasSelection(api.getSelection())
        bulk('删除图片图表', function () {
            wordReplace(false, '^g', '', selectionOnly)
        })
        api.getApp().StatusBar = '已删除图片图表'
    }

    function punctuationToChinese() {
        if (!hasSelectionOrConfirm('标点符号英转中')) return
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const target = selectionOnly ? selection.Range : api.getDocument().Content
        let text = ''
        try { text = target.Text } catch (e) { }
        if (text && !/[.,;:?~!()\[\]]/.test(text)) {
            api.getApp().StatusBar = '未发现需要转换为中文的标点'
            return
        }

        bulk('标点符号英转中', function () {
            wordReplace(true, '([!0-9])\\.([!0-9])', '\\1。\\2', selectionOnly)
            wordReplace(true, '([!0-9])\\.([!0-9])', '\\1。\\2', selectionOnly)
            const pairs = [
                [',', '，'], [';', '；'], [':', '：'], ['?', '？'], ['!', '！'],
                ['~', '～'], ['(', '（'], [')', '）'], ['[', '［'], [']', '］']
            ]
            pairs.forEach(function (pair) {
                wordReplace(false, pair[0], pair[1], selectionOnly)
            })
        })
        api.getApp().StatusBar = '标点符号已转换为中文'
    }

    function parseCustomRules(text) {
        return String(text || '')
            .split(/\r?\n/)
            .map(function (line) { return line.trim() })
            .filter(function (line) { return line && line.indexOf('=>') > 0 })
            .map(function (line) {
                const index = line.indexOf('=>')
                return {
                    wildcard: false,
                    find: line.substring(0, index).trim(),
                    replace: line.substring(index + 2).trim()
                }
            })
            .filter(function (rule) { return rule.find.length > 0 })
    }

    function removePageBreaks() {
        if (!confirmIf('删除文档中的手动分页符？')) return
        bulk('删除分页符', function () {
            wordReplace(false, '^m', '', false)
        })
        api.getApp().StatusBar = '已删除分页符'
    }

    function removeSectionBreaks() {
        if (!confirmIf('删除分节符会合并前后节，可能影响页眉页脚和页面设置。\n继续执行？')) return
        bulk('删除分节符', function () {
            wordReplace(false, '^b', '', false)
        })
        api.getApp().StatusBar = '已删除分节符'
    }

    function removeBlankPages() {
        if (!confirmIf('将删除手动分页符和文末空白段落，是否继续？')) return
        const doc = api.getDocument()

        bulk('删除空白页', function () {
            wordReplace(false, '^m', '', false)

            const paragraphs = doc.Paragraphs
            for (let i = paragraphs.Count - 1; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                if (paragraph.Range.Text.replace(/[\s\r\a\u3000]/g, '')) break
                if (paragraph.Range.InlineShapes.Count > 0) break
                paragraph.Range.Delete()
            }
        })
        api.getApp().StatusBar = '已清理空白页'
    }

    function removeParagraphLeadingSpaces() {
        const doc = api.getDocument()
        let count = 0

        bulk('删除段前空格', function () {
            const paragraphs = doc.Paragraphs
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                const text = paragraph.Range.Text
                if (!text.replace(/[\s\u3000\r\a]/g, '')) continue
                const match = text.match(/^[ \t\u3000]+/)
                if (!match) continue
                doc.Range(paragraph.Range.Start, paragraph.Range.Start + match[0].length).Delete()
                count++
            }
        })
        api.getApp().StatusBar = '已处理 ' + count + ' 个段前空格'
    }

    function removeTableEmptyRows() {
        if (!confirmIf('将删除全文表格中的空行，是否继续？')) return
        const doc = api.getDocument()
        let count = 0
        let failed = 0

        bulk('删除表中空行', function () {
            const tables = doc.Tables
            for (let t = tables.Count; t >= 1; t--) {
                try {
                    const rows = tables.Item(t).Rows
                    for (let r = rows.Count; r >= 1; r--) {
                        const row = rows.Item(r)
                        let empty = true
                        for (let c = 1; c <= row.Cells.Count; c++) {
                            if (row.Cells.Item(c).Range.Text.replace(/[\s\r\a\u3000]/g, '')) {
                                empty = false
                                break
                            }
                        }
                        if (empty) {
                            row.Delete()
                            count++
                        }
                    }
                } catch (e) {
                    failed++
                    console.warn('跳过无法处理的表格', e)
                }
            }
        })
        api.getApp().StatusBar = failed
            ? '已删除 ' + count + ' 个空行，' + failed + ' 个表格跳过'
            : '已删除 ' + count + ' 个表中空行'
    }

    function removeHeaderWatermark() {
        if (!confirmIf('将删除所有节页眉中的图形（含水印、Logo 等），是否继续？')) return
        const doc = api.getDocument()
        let count = 0

        bulk('删除页眉水印', function () {
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                for (let j = 1; j <= 3; j++) {
                    try {
                        const shapes = sections.Item(i).Headers.Item(j).Shapes
                        for (let s = shapes.Count; s >= 1; s--) {
                            shapes.Item(s).Delete()
                            count++
                        }
                    } catch (e) {
                        console.warn('删除页眉水印失败', e)
                    }
                }
            }
        })
        api.getApp().StatusBar = '已删除 ' + count + ' 个页眉图形'
    }

    function removeMessyFormatting() {
        if (!confirmIf('将清除所选范围（未选中则全文）的直接格式，恢复为样式格式。\n继续执行？')) return
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const range = selectionOnly ? selection.Range : api.getDocument().Content

        bulk('删除混乱格式', function () {
            try { range.Font.Reset() } catch (e) { console.warn('重置字体格式失败', e) }
            try { range.ParagraphFormat.Reset() } catch (e) { console.warn('重置段落格式失败', e) }
        })
        api.getApp().StatusBar = '已清除混乱格式'
    }

    function reflowParagraphs() {
        if (!hasSelectionOrConfirm('断行重排')) return
        const selectionOnly = api.hasSelection(api.getSelection())
        bulk('断行重排', function () {
            wordReplace(true, '([!。：！？])^13@', '\\1', selectionOnly)
        })
        api.getApp().StatusBar = '断行重排完成'
    }

    function removeSelectionSpaces() {
        const selection = api.getSelection()
        if (!api.hasSelection(selection)) {
            alert('请先选定要删除空格的范围')
            return
        }
        bulk('删除选定空格', function () {
            wordReplace(false, ' ', '', true)
        })
        api.getApp().StatusBar = '已删除选定范围内的半角空格'
    }

    function convertLineBreaksToParagraphs() {
        if (!hasSelectionOrConfirm('换行符转回车')) return
        const selectionOnly = api.hasSelection(api.getSelection())
        bulk('换行符转回车', function () {
            wordReplace(false, '^l', '^p', selectionOnly)
        })
        api.getApp().StatusBar = '换行符已转为段落标记'
    }

    function addSpaceBetweenChineseAndLatin() {
        if (!hasSelectionOrConfirm('中英文之间加空格')) return
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const doc = api.getDocument()
        const range = selectionOnly ? selection.Range : doc.Content
        const start = range.Start
        const text = range.Text
        const isChinese = function (ch) {
            return /[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]/.test(ch)
        }
        const isLatin = function (ch) {
            return /[A-Za-z]/.test(ch)
        }

        const positions = []
        for (let i = 0; i < text.length - 1; i++) {
            const current = text.charAt(i)
            const next = text.charAt(i + 1)
            if ((isChinese(current) && isLatin(next)) ||
                (isLatin(current) && isChinese(next))) {
                positions.push(i + 1)
            }
        }
        if (!positions.length) {
            api.getApp().StatusBar = '未发现需要加空格的中英文边界'
            return
        }

        bulk('中英文之间加空格', function () {
            for (let i = positions.length - 1; i >= 0; i--) {
                doc.Range(start + positions[i], start + positions[i]).Text = ' '
            }
        })
        api.getApp().StatusBar = '已在中英文之间补充 ' + positions.length + ' 个空格'
    }

    function removeSpaceBetweenChineseAndLatin() {
        if (!hasSelectionOrConfirm('中英文之间去空格')) return
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const doc = api.getDocument()
        const range = selectionOnly ? selection.Range : doc.Content
        const start = range.Start
        const text = range.Text
        const isChinese = function (ch) {
            return /[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]/.test(ch)
        }
        const isLatin = function (ch) {
            return /[A-Za-z]/.test(ch)
        }
        const isSpace = function (ch) {
            return ch === ' ' || ch === '\u3000'
        }

        const ranges = []
        let removed = 0
        for (let i = 1; i < text.length - 1; i++) {
            if (!isSpace(text.charAt(i))) continue
            let end = i
            while (end < text.length && isSpace(text.charAt(end))) end++
            if (end >= text.length) break
            const prev = text.charAt(i - 1)
            const next = text.charAt(end)
            if ((isChinese(prev) && isLatin(next)) ||
                (isLatin(prev) && isChinese(next))) {
                ranges.push([i, end])
                removed += end - i
            }
            i = end - 1
        }
        if (!ranges.length) {
            api.getApp().StatusBar = '未发现中英文之间的空格'
            return
        }

        bulk('中英文之间去空格', function () {
            for (let i = ranges.length - 1; i >= 0; i--) {
                doc.Range(start + ranges[i][0], start + ranges[i][1]).Text = ''
            }
        })
        api.getApp().StatusBar = '已删除中英文之间的 ' + removed + ' 个空格'
    }

    function punctuationToEnglish() {
        if (!hasSelectionOrConfirm('标点符号中转英')) return
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const target = selectionOnly ? selection.Range : api.getDocument().Content
        let text = ''
        try { text = target.Text } catch (e) { }
        if (text && !/[，。；：？！（）【】［］“”‘’—～、…]/.test(text)) {
            api.getApp().StatusBar = '未发现需要转换为英文的标点'
            return
        }

        bulk('标点符号中转英', function () {
            wordReplace(true, '([0-9])。([0-9])', '\\1.\\2', selectionOnly)
            const pairs = [
                ['，', ','], ['。', '.'], ['；', ';'], ['：', ':'], ['？', '?'], ['！', '!'],
                ['（', '('], ['）', ')'], ['【', '['], ['】', ']'], ['［', '['], ['］', ']'],
                ['“', '"'], ['”', '"'], ['‘', "'"], ['’', "'"],
                ['——', '--'], ['—', '-'], ['……', '...'], ['～', '~'], ['、', ',']
            ]
            pairs.forEach(function (pair) {
                wordReplace(false, pair[0], pair[1], selectionOnly)
            })
        })
        api.getApp().StatusBar = '标点符号已转换为英文'
    }

    function autoReplace() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !confirmIf('您未选定范围，将对全文执行自动替换。\n继续执行？')) return

        const customRules = parseCustomRules((api.getSettings().replaceRules || []).join('\n'))
        const rules = DEFAULT_RULES.concat(customRules)
        const target = selectionOnly ? selection.Range : api.getDocument().Content
        let text = ''
        try { text = target.Text } catch (e) { }
        bulk('自动替换', function () {
            rules.forEach(function (rule) {
                if (!rule.wildcard && text && rule.find && text.indexOf(rule.find) < 0) return
                wordReplace(rule.wildcard, rule.find, rule.replace, selectionOnly)
            })
        })
        api.getApp().StatusBar = '自动替换完成，共 ' + rules.length + ' 条规则'
    }

    function clearHeaderFooter(kind) {
        const doc = api.getDocument()
        const label = kind === 'header' ? '页眉' : '页脚'
        if (!confirmIf('将清空所有节的' + label + '内容（含页码），是否继续？')) return

        let count = 0
        bulk('清空' + label, function () {
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                for (let j = 1; j <= 3; j++) {
                    try {
                        const part = kind === 'header' ? sections.Item(i).Headers.Item(j) : sections.Item(i).Footers.Item(j)
                        part.Range.Text = ''
                        try { part.Range.Borders.Item(-3).LineStyle = api.ENUM.lineStyleNone } catch (e) { }
                        count++
                    } catch (e) {
                        console.warn('清空' + label + '失败', e)
                    }
                }
            }
        })
        api.getApp().StatusBar = '已清空 ' + count + ' 处' + label
    }

    function clearHeaders() {
        clearHeaderFooter('header')
    }

    function clearFooters() {
        clearHeaderFooter('footer')
    }

    function openCleanGuide() {
        api.showDialog('/ui/clean-guide.html', '批量清理', 520, 560)
    }

    global.GwClean = {
        removeAllSpaces: removeAllSpaces,
        removeEmptyLines: removeEmptyLines,
        removeHyperlinks: removeHyperlinks,
        removeGraphics: removeGraphics,
        removePageBreaks: removePageBreaks,
        removeSectionBreaks: removeSectionBreaks,
        removeBlankPages: removeBlankPages,
        removeParagraphLeadingSpaces: removeParagraphLeadingSpaces,
        removeTableEmptyRows: removeTableEmptyRows,
        removeHeaderWatermark: removeHeaderWatermark,
        removeMessyFormatting: removeMessyFormatting,
        reflowParagraphs: reflowParagraphs,
        removeSelectionSpaces: removeSelectionSpaces,
        clearHeaders: clearHeaders,
        clearFooters: clearFooters,
        convertLineBreaksToParagraphs: convertLineBreaksToParagraphs,
        addSpaceBetweenChineseAndLatin: addSpaceBetweenChineseAndLatin,
        removeSpaceBetweenChineseAndLatin: removeSpaceBetweenChineseAndLatin,
        punctuationToChinese: punctuationToChinese,
        punctuationToEnglish: punctuationToEnglish,
        autoReplace: autoReplace,
        runBatch: runBatch,
        openCleanGuide: openCleanGuide
    }
})(window)
