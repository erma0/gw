(function (global) {
    const api = global.GwApi

    const GHOST_CHARS = ['\u200B', '\u200C', '\u200D', '\u200E', '\u200F', '\uFEFF', '\u00AD', '\u2060', '\u180E']

    function fullFormat() {
        GwRules.fullFormat()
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

    function speakSelection() {
        const synth = global.speechSynthesis
        if (!synth || typeof global.SpeechSynthesisUtterance !== 'function') {
            alert('当前环境不支持语音朗读')
            return
        }

        if (synth.speaking) {
            synth.cancel()
            api.getApp().StatusBar = '已停止朗读'
            return
        }

        const selection = api.getSelection()
        let text = selection.Type === 2 && selection.Text.trim()
            ? selection.Text
            : api.getDocument().Content.Text
        text = text.replace(/[\r\a\v\f\t]+/g, ' ').replace(/ {2,}/g, ' ').trim()

        if (!text) {
            alert('没有可朗读的内容')
            return
        }
        if (text.length > 20000) {
            if (!confirm('内容较长，将只朗读前 20000 个字符。继续？')) return
            text = text.substring(0, 20000)
        }

        const utterance = new global.SpeechSynthesisUtterance(text)
        utterance.lang = 'zh-CN'
        utterance.rate = Number(api.getSettings().general.speakRate) || 1
        utterance.onend = function () {
            try { api.getApp().StatusBar = '朗读结束' } catch (e) { }
        }
        synth.cancel()
        synth.speak(utterance)
        api.getApp().StatusBar = '正在朗读，再次点击可停止'
    }

    function openHelp() {
        api.openUrl('https://gw.xkonglong.com')
    }

    function openFeedback() {
        api.openUrl('https://github.com/erma0/gw/issues')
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
        speakSelection: speakSelection,
        openHelp: openHelp,
        openFeedback: openFeedback,
        toggleTaskPane: toggleTaskPane
    }
})(window)
