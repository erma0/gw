(function (global) {
    const api = global.GwApi

    const DEFAULT_RULES = [
        { wildcard: true, find: '\\[([0-9]{1,4})\\]', replace: '〔\\1〕' },
        { wildcard: true, find: '【([0-9]{1,4})】', replace: '〔\\1〕' },
        { wildcard: false, find: '...', replace: '……' },
        { wildcard: false, find: '---', replace: '——' }
    ]

    function hasSelectionOrConfirm(title) {
        const selection = api.getSelection()
        if (selection.Characters.Count > 1) return true
        return confirm('您未选定范围，将执行全局操作。\n继续执行“' + title + '”？')
    }

    function wordReplace(wildcard, findText, replaceText, selectionOnly) {
        const target = selectionOnly ? api.getSelection() : api.getDocument().Content
        const find = target.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()
        find.Execute(findText, false, false, wildcard, false, false, true, 1, false, replaceText, 2)
    }

    function removeAllSpaces() {
        if (!hasSelectionOrConfirm('删除所有空白')) return
        const selectionOnly = api.getSelection().Characters.Count > 1
        api.withUndo('删除所有空白', function () {
            wordReplace(false, '^w', '', selectionOnly)
            wordReplace(false, '　', '', selectionOnly)
        })
        api.getApp().StatusBar = '已删除所有空白'
    }

    function removeEmptyLines() {
        const selection = api.getSelection()
        const selectionOnly = selection.Characters.Count > 1
        if (!selectionOnly && !confirm('您未选定范围，将删除全文空行。\n继续执行？')) return

        let count = 0
        api.withUndo('删除空行', function () {
            const paragraphs = selectionOnly ? selection.Paragraphs : api.getDocument().Paragraphs
            for (let i = paragraphs.Count; i >= 1; i--) {
                if (!selectionOnly && i === paragraphs.Count) continue
                const paragraph = paragraphs.Item(i)
                if (paragraph.Range.Text.replace(/[\s\u3000]/g, '')) continue
                if (paragraph.Range.InlineShapes.Count > 0) continue
                paragraph.Range.Delete()
                count++
            }
        })
        api.getApp().StatusBar = '已删除 ' + count + ' 个空行'
    }

    function removeHyperlinks() {
        const selection = api.getSelection()
        const selectionOnly = selection.Characters.Count > 1
        api.withUndo('删除超链接', function () {
            const fields = selectionOnly ? selection.Fields : api.getDocument().Fields
            fields.Unlink()
        })
        api.getApp().StatusBar = '已删除超链接'
    }

    function removeGraphics() {
        if (!hasSelectionOrConfirm('删除图片图表')) return
        const selectionOnly = api.getSelection().Characters.Count > 1
        api.withUndo('删除图片图表', function () {
            wordReplace(false, '^g', '', selectionOnly)
        })
        api.getApp().StatusBar = '已删除图片图表'
    }

    function punctuationToChinese() {
        if (!hasSelectionOrConfirm('标点符号英转中')) return
        const selectionOnly = api.getSelection().Characters.Count > 1

        api.withUndo('标点符号英转中', function () {
            wordReplace(true, '([!0-9])\\.([!0-9])', '\\1。\\2', selectionOnly)
            const pairs = [
                [',', '，'], [';', '；'], [':', '：'], ['?', '？'], ['!', '！'],
                ['-', '—'], ['~', '～'], ['(', '（'], [')', '）'], ['[', '［'], [']', '］']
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

    function autoReplace(customText) {
        const selection = api.getSelection()
        const selectionOnly = selection.Characters.Count > 1
        if (!selectionOnly && !confirm('您未选定范围，将对全文执行自动替换。\n继续执行？')) return

        const settings = api.getSettings()
        const customRules = customText === undefined
            ? parseCustomRules((settings.replaceRules || []).join('\n'))
            : parseCustomRules(customText)

        if (customText !== undefined) {
            settings.replaceRules = String(customText || '')
                .split(/\r?\n/)
                .map(function (line) { return line.trim() })
                .filter(function (line) { return line.length > 0 })
            global.GwSettings.save(settings)
        }

        const rules = DEFAULT_RULES.concat(customRules)
        api.withUndo('自动替换', function () {
            rules.forEach(function (rule) {
                wordReplace(rule.wildcard, rule.find, rule.replace, selectionOnly)
            })
        })
        api.getApp().StatusBar = '自动替换完成，共 ' + rules.length + ' 条规则'
    }

    global.GwClean = {
        removeAllSpaces: removeAllSpaces,
        removeEmptyLines: removeEmptyLines,
        removeHyperlinks: removeHyperlinks,
        removeGraphics: removeGraphics,
        punctuationToChinese: punctuationToChinese,
        autoReplace: autoReplace
    }
})(window)
