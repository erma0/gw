(function (global) {
    const api = global.GwApi
    // 与 docxml 共用小文档阈值，避免三处常量漂移
    const XML_MIN_PARAGRAPHS = (global.GwDocXml && global.GwDocXml.SMALL_DOC_THRESHOLD) || 20

    const GHOST_CHARS = ['\u200B', '\u200C', '\u200D', '\u200E', '\u200F', '\uFEFF', '\u00AD', '\u2060', '\u180E']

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

        api.withBulk('删除表后空白页', function () {
            tail.ParagraphFormat.LineSpacingRule = api.ENUM.lineSpaceExactly
            tail.ParagraphFormat.LineSpacing = 1
            tail.ParagraphFormat.SpaceBefore = 0
            tail.ParagraphFormat.SpaceAfter = 0
            tail.ParagraphFormat.PageBreakBefore = 0
            tail.Font.Size = 1
        })
    }

    function removeGhostCharsXml() {
        if (!global.GwDocXml) return null
        let session = null
        try {
            session = global.GwDocXml.open({ minParagraphs: XML_MIN_PARAGRAPHS })
            if (!session) return null
            // 只改正文 w:t；图形仅意味着可能存在文本框，textNodes 已排除文本框内容
            if (global.GwDocXml.hasRiskyMarkup(session, { allowComments: true, allowDrawings: true })) return null
            const paragraphs = global.GwDocXml.paragraphs(session, true)
            let count = 0
            paragraphs.forEach(function (paragraph) {
                const nodes = global.GwDocXml.textNodes(paragraph)
                nodes.forEach(function (node) {
                    const text = node.textContent || ''
                    let cleaned = ''
                    for (let i = 0; i < text.length; i++) {
                        if (GHOST_CHARS.indexOf(text.charAt(i)) >= 0) count++
                        else cleaned += text.charAt(i)
                    }
                    if (cleaned !== text) node.textContent = cleaned
                })
            })
            if (!count) return 0
            const expected = global.GwDocXml.fullText(session.documentNode)
            global.GwDocXml.markDirty(session)
            api.withUndo('删除幽灵字符', function () {
                global.GwDocXml.write(session, expected, { formatSample: 5 })
            })
            return count
        } catch (e) {
            if (e && e.fatal) throw e
            console.warn('XML 幽灵字符清理失败，回退逐段删除', e)
            return null
        }
    }

    function removeGhostChars() {
        const doc = api.getDocument()
        const xmlCount = removeGhostCharsXml()
        if (xmlCount !== null) {
            if (xmlCount) {
                if (api.notifyQuick) api.notifyQuick('已删除 ' + xmlCount + ' 个幽灵字符')
                else api.notify('已删除 ' + xmlCount + ' 个幽灵字符')
            } else {
                if (api.notifyQuick) api.notifyQuick('未发现幽灵字符')
                else api.notify('未发现幽灵字符')
            }
            return { summary: '已删除 ' + xmlCount + ' 个幽灵字符' }
        }

        const ranges = []
        let count = 0
        const total = doc.Paragraphs.Count || 0

        function work() {
            api.withBulk('删除幽灵字符', function () {
                const paragraphs = doc.Paragraphs
                for (let p = paragraphs.Count; p >= 1; p--) {
                    const range = paragraphs.Item(p).Range
                    const text = range.Text
                    const start = range.Start
                    for (let i = text.length - 1; i >= 0; i--) {
                        if (GHOST_CHARS.indexOf(text.charAt(i)) < 0) continue
                        const pos = start + i
                        const last = ranges[ranges.length - 1]
                        if (last && last.start === pos + 1) {
                            last.start = pos
                        } else {
                            ranges.push({ start: pos, end: pos + 1 })
                        }
                        count++
                    }
                }

                ranges.sort(function (a, b) { return b.start - a.start })
                ranges.forEach(function (item) {
                    doc.Range(item.start, item.end).Delete()
                })
            })
            return { summary: count ? '已删除 ' + count + ' 个幽灵字符' : '未发现幽灵字符' }
        }

        if (api.runTask && total > 200) {
            return api.runTask({
                title: '删除幽灵字符',
                total: total,
                delay: 0,
                cancelable: false,
                doneText: '删除幽灵字符完成',
                work: work
            })
        }

        work()
        if (count) api.notify('已删除 ' + count + ' 个幽灵字符')
    }

    function selectSimilarFormatting() {
        const app = api.getApp()
        const selection = api.getSelection()

        if (typeof selection.SelectSimilarFormatting === 'function') {
            selection.SelectSimilarFormatting()
            return
        }

        try {
            const bars = app.CommandBars
            const enabled = !bars || typeof bars.GetEnabledMso !== 'function' ||
                bars.GetEnabledMso('SelectSimilarFormatting')
            if (bars && typeof bars.ExecuteMso === 'function' && enabled) {
                const before = selection.End - selection.Start
                bars.ExecuteMso('SelectSimilarFormatting')
                if (selection.End - selection.Start > before) {
                    return
                }
            }
        } catch (e) { }

        if (!api.hasSelection(selection)) {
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
        api.notify(found
            ? '当前 WPS 不支持多选，已定位到下一处同格式文本'
            : '未找到同格式文本')
    }

    function speakSelection() {
        const synth = global.speechSynthesis
        if (!synth || typeof global.SpeechSynthesisUtterance !== 'function') {
            alert('当前环境不支持语音朗读')
            return
        }

        if (synth.speaking) {
            synth.cancel()
            api.notify('已停止朗读')
            return
        }

        const selection = api.getSelection()
        const doc = api.getDocument()
        const content = doc.Content
        const isSelection = api.hasSelection(selection)
        const contentLength = Math.max(0, content.End - content.Start)
        const selectionLength = isSelection ? Math.max(0, selection.Range.End - selection.Range.Start) : 0
        const length = isSelection ? selectionLength : contentLength

        if (length > 20000 && !confirm('朗读内容较长，将只朗读前 20000 个字符。继续？')) return

        let text = isSelection
            ? selection.Range.Text
            : doc.Range(content.Start, content.Start + Math.min(contentLength, 20000)).Text
        text = text.replace(/[\r\a\v\f\t]+/g, ' ').replace(/ {2,}/g, ' ').trim()

        if (!text) {
            alert('没有可朗读的内容')
            return
        }
        if (text.length > 20000) text = text.substring(0, 20000)

        const utterance = new global.SpeechSynthesisUtterance(text)
        utterance.lang = 'zh-CN'
        utterance.rate = Number(api.getSettings().general.speakRate) || 1
        synth.cancel()
        synth.speak(utterance)
        api.notify('正在朗读，再次点击可停止')
    }

    function openHelp() {
        api.openUrl('https://gw.xkonglong.com')
    }

    function openFeedback() {
        api.openUrl('https://github.com/erma0/gw/issues')
    }

    global.GwQuick = {
        removeTrailingBlankPage: removeTrailingBlankPage,
        removeGhostChars: removeGhostChars,
        selectSimilarFormatting: selectSimilarFormatting,
        speakSelection: speakSelection,
        openHelp: openHelp,
        openFeedback: openFeedback
    }
})(window)
