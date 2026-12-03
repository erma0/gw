(function (global) {
    const api = global.GwApi

    const GHOST_CHARS = ['\u200B', '\u200C', '\u200D', '\u200E', '\u200F', '\uFEFF', '\u00AD', '\u2060', '\u180E']

    function setParagraphFont(paragraph, font) {
        const rangeFont = paragraph.Range.Font
        rangeFont.Name = font.name
        rangeFont.NameFarEast = font.name
        rangeFont.Size = font.size
        rangeFont.Bold = font.bold ? 1 : 0
        rangeFont.Italic = font.italic ? 1 : 0
    }

    function headingLevelOf(text) {
        const value = text.trim()
        if (/^[一二三四五六七八九十百零〇两]+、/.test(value)) return 1
        if (/^[（(][一二三四五六七八九十百零〇两]+[）)]/.test(value)) return 2
        if (/^\d+[.．、]/.test(value)) return 3
        if (/^[（(]\d+[）)]/.test(value)) return 4
        return 0
    }

    function isLikelyTitle(text) {
        const value = text.trim()
        if (!value || value.length > 60) return false
        if (/〔\d{4}〕\d+号/.test(value)) return false
        if (/^(密级|机密|秘密|绝密|签发人)/.test(value)) return false
        if (/[。；：]$/.test(value)) return false
        return /关于|通知|通报|报告|请示|批复|意见|函|纪要|决定|公告|通告|命令/.test(value)
    }

    function fullFormat() {
        if (!confirm('将按预设公文格式排版全文，是否继续？')) return
        const autoNumber = confirm('是否为识别到的各级标题自动编号？\n\n点击“是”自动编号，点击“否”只设置字体格式。')

        const app = api.getApp()
        const doc = api.getDocument()
        const settings = api.getSettings()
        app.ScreenUpdating = false

        try {
            api.applyPageSetup()

            api.withUndo('一键全文排版', function () {
                const paragraphs = doc.Paragraphs
                let titleApplied = false

                for (let i = 1; i <= paragraphs.Count; i++) {
                    const paragraph = paragraphs.Item(i)

                    try {
                        if (paragraph.Range.Information(12)) continue
                    } catch (e) { }

                    const text = paragraph.Range.Text.replace(/[\r\a]/g, '').trim()
                    if (!text) continue

                    const level = headingLevelOf(text)
                    if (level > 0) {
                        if (autoNumber) {
                            GwHeading.applyToRange(paragraph.Range, level)
                        } else {
                            setParagraphFont(paragraph, settings.fonts['title' + level])
                            paragraph.OutlineLevel = level
                        }
                        continue
                    }

                    if (!titleApplied && isLikelyTitle(text)) {
                        setParagraphFont(paragraph, settings.fonts.title)
                        paragraph.Alignment = api.ENUM.alignCenter
                        paragraph.CharacterUnitFirstLineIndent = 0
                        paragraph.OutlineLevel = api.ENUM.outlineBodyText
                        titleApplied = true
                        continue
                    }

                    setParagraphFont(paragraph, settings.fonts.body)
                    paragraph.CharacterUnitFirstLineIndent = 2
                    paragraph.OutlineLevel = api.ENUM.outlineBodyText
                    if (settings.page.allowLineSpacing) {
                        paragraph.Format.LineSpacingRule = api.ENUM.lineSpaceExactly
                        paragraph.Format.LineSpacing = settings.page.lineSpacing
                    }
                }
            })

            app.StatusBar = '全文排版完成'
        } finally {
            app.ScreenUpdating = true
        }
    }

    function removeTrailingBlankPage() {
        const doc = api.getDocument()
        const tables = doc.Tables
        if (tables.Count < 1) {
            alert('文档中没有表格')
            return
        }

        const lastTable = tables.Item(tables.Count)
        const tail = doc.Range(lastTable.Range.End, doc.Content.End)
        if (tail.Text.replace(/[\r\s]/g, '')) {
            alert('最后一个表格后面还有正文，未处理')
            return
        }

        api.withUndo('删除表后空白页', function () {
            tail.ParagraphFormat.LineSpacingRule = api.ENUM.lineSpaceExactly
            tail.ParagraphFormat.LineSpacing = 1
            tail.ParagraphFormat.SpaceBefore = 0
            tail.ParagraphFormat.SpaceAfter = 0
            tail.ParagraphFormat.PageBreakBefore = 0
            tail.Font.Size = 1
        })
        api.getApp().StatusBar = '已将表后段落行距设为 1 磅'
    }

    function removeGhostChars() {
        const doc = api.getDocument()
        let count = 0

        api.withUndo('删除幽灵字符', function () {
            const paragraphs = doc.Paragraphs
            for (let p = paragraphs.Count; p >= 1; p--) {
                const paragraph = paragraphs.Item(p)
                const text = paragraph.Range.Text
                for (let i = text.length - 1; i >= 0; i--) {
                    if (GHOST_CHARS.indexOf(text.charAt(i)) >= 0) {
                        const start = paragraph.Range.Start + i
                        doc.Range(start, start + 1).Delete()
                        count++
                    }
                }
            }
        })

        api.getApp().StatusBar = '已删除 ' + count + ' 个幽灵字符'
    }

    function clearHeaderFooter(isHeader) {
        const doc = api.getDocument()
        const name = isHeader ? '页眉' : '页脚'

        api.withUndo('删除' + name, function () {
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const collection = isHeader ? sections.Item(i).Headers : sections.Item(i).Footers
                for (let j = 1; j <= 3; j++) {
                    try {
                        const item = collection.Item(j)
                        item.Range.Text = ''
                        item.Range.Borders.Item(-3).LineStyle = api.ENUM.lineStyleNone
                    } catch (e) {
                        console.warn('删除' + name + '失败', e)
                    }
                }
            }
        })
        api.getApp().StatusBar = '已删除' + name
    }

    function removeHeaders() {
        clearHeaderFooter(true)
    }

    function removeFooters() {
        clearHeaderFooter(false)
    }

    function selectSimilarFormatting() {
        const app = api.getApp()
        const selection = api.getSelection()

        if (typeof selection.SelectSimilarFormatting === 'function') {
            selection.SelectSimilarFormatting()
            app.StatusBar = '已选择格式相似的文本'
            return
        }

        if (selection.Type !== 2) {
            selection.Words.Item(1).Select()
        }

        const find = selection.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()
        find.Text = ''
        find.Font.Name = selection.Font.Name
        find.Font.NameFarEast = selection.Font.NameFarEast
        find.Font.Size = selection.Font.Size
        find.Font.Bold = selection.Font.Bold
        find.Font.Italic = selection.Font.Italic
        try { find.Style = selection.Style } catch (e) { }
        find.Format = true
        find.Forward = true
        find.Wrap = 1

        const found = find.Execute('', false, false, false, false, false, true, 1, true, '', 0)
        app.StatusBar = found ? '已选择下一个同格式文本' : '未找到同格式文本'
    }

    function toggleTaskPane() {
        const app = api.getApp()
        const key = 'xkl_taskpane_id'
        let paneId = app.PluginStorage.getItem(key)

        if (paneId) {
            try {
                const pane = app.GetTaskPane(Number(paneId))
                if (pane) {
                    pane.Visible = !pane.Visible
                    return
                }
            } catch (e) {
                console.warn('读取任务窗格失败，将重新创建', e)
            }
        }

        const pane = app.CreateTaskPane(api.getUrlPath() + '/ui/taskpane.html', '公文助手')
        app.PluginStorage.setItem(key, pane.ID)
        pane.Visible = true
    }

    global.GwQuick = {
        fullFormat: fullFormat,
        removeTrailingBlankPage: removeTrailingBlankPage,
        removeGhostChars: removeGhostChars,
        removeHeaders: removeHeaders,
        removeFooters: removeFooters,
        selectSimilarFormatting: selectSimilarFormatting,
        toggleTaskPane: toggleTaskPane
    }
})(window)
