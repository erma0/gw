(function (global) {
    const api = global.GwApi

    function textRule(name) {
        return global.GwText && typeof global.GwText[name] === 'function' ? global.GwText[name] : null
    }

    function isCjkContext(text) {
        const fn = textRule('isCjkContext')
        return fn ? fn(text) : false
    }

    function isAmbiguousPunct(ch) {
        const fn = textRule('isAmbiguousPunct')
        return fn ? fn(ch) : false
    }

    function notify(message) {
        if (api.notifyQuick) api.notifyQuick(message)
        else api.notify(message)
    }

    function hasSelectionText() {
        try {
            const selection = api.getSelection()
            return !!(selection && String(selection.Text || '').length > 0)
        } catch (e) {
            return false
        }
    }

    function repairHintXml() {
        const xml = global.GwDocXml
        if (!xml) return null
        try {
            const session = xml.open()
            // 只改 rPr/rFonts，不碰文本、域结果、批注、图形与修订，这些结构放行；OLE 对象保守回退 COM
            if (xml.hasRiskyMarkup(session, {
                allowComments: true,
                allowDrawings: true,
                allowFields: true,
                allowRevisions: true
            })) return null
            const result = xml.repairCjkHint(session)
            if (!result.runs) return 0
            const expected = xml.fullText(session.documentNode)
            api.withUndo('修复引号字体', function () {
                // 这项操作本来就要改字符的字体归属（COM 的 Font.Name 会跟着变），不能做前后格式抽样相等校验
                xml.write(session, expected, {})
            })
            return result.runs
        } catch (e) {
            if (e && e.fatal) throw e
            console.warn('XML 引号字体修复失败，回退逐字符处理', e)
            return null
        }
    }

    function repairHintCom() {
        const doc = api.getDocument()
        const selection = api.getSelection()
        const hasSelection = !!(selection && String(selection.Text || '').length > 0)
        const start = hasSelection ? Number(selection.Start) : Number(doc.Content.Start)
        const end = hasSelection ? Number(selection.End) : Number(doc.Content.End)
        // 选区模式优先只遍历选区段落，选区未暴露 Paragraphs 时再退回全文段落
        const paragraphs = hasSelection && selection && selection.Paragraphs
            ? selection.Paragraphs
            : doc.Paragraphs
        let fixed = 0
        api.withUndo('修复引号字体', function () {
            const count = Number(paragraphs.Count) || 0
            for (let i = 1; i <= count; i++) {
                const paragraph = paragraphs.Item(i)
                const range = paragraph.Range
                if (range.End < start || range.Start > end) continue
                const text = String(range.Text || '')
                if (!isCjkContext(text)) continue
                for (let j = 0; j < text.length; j++) {
                    if (!isAmbiguousPunct(text.charAt(j))) continue
                    const at = range.Start + j
                    if (at < start || at >= end) continue
                    let charRange = null
                    try { charRange = doc.Range(at, at + 1) } catch (e) { continue }
                    const font = charRange.Font
                    let farEast = ''
                    let ascii = ''
                    try { farEast = String(font.NameFarEast || '') } catch (e) { }
                    try { ascii = String(font.NameAscii || '') } catch (e) { }
                    if (!farEast) continue
                    try {
                        // 同时重设 FarEast 与 Ascii 字体名时，WPS 会给所在 run 补上 w:hint="eastAsia"。
                        // 写入的是原值，只改字符的字体归属，不改字体本身。
                        font.NameFarEast = farEast
                        if (ascii) font.NameAscii = ascii
                        fixed++
                    } catch (e) { }
                }
            }
        })
        return fixed
    }

    function repairCjkHint() {
        if (!hasSelectionText()) {
            const xmlCount = repairHintXml()
            if (xmlCount !== null) {
                notify(xmlCount ? '已修复 ' + xmlCount + ' 个中文引号字体' : '未发现需要修复的中文引号')
                return xmlCount
            }
        }
        try {
            const count = repairHintCom()
            notify(count ? '已修复 ' + count + ' 处中文引号字体' : '未发现需要修复的中文引号')
            return count
        } catch (e) {
            api.showError(e, '修复引号字体失败')
            return null
        }
    }

    global.GwQuoteFont = {
        repair: repairCjkHint
    }
})(window)
