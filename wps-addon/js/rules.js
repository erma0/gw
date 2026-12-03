(function (global) {
    const api = global.GwApi

    const DEFAULT_RULES = [
        {
            id: 'title', name: '文件标题', builtin: true, enabled: true,
            matchType: 'firstParagraph', pattern: '', fontRole: 'title',
            paragraph: { alignment: 1, firstLineIndent: 0, outlineLevel: 10 }
        },
        {
            id: 'title1', name: '一级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[一二三四五六七八九十百零〇两]+、', fontRole: 'title1',
            paragraph: { alignment: 0, firstLineIndent: 0, outlineLevel: 1 }
        },
        {
            id: 'title2', name: '二级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[（(][一二三四五六七八九十百零〇两]+[）)]', fontRole: 'title2',
            paragraph: { alignment: 0, firstLineIndent: 0, outlineLevel: 2 }
        },
        {
            id: 'title3', name: '三级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^\\d+[.．、]', fontRole: 'title3',
            paragraph: { alignment: 0, firstLineIndent: 0, outlineLevel: 3 }
        },
        {
            id: 'title4', name: '四级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[（(]\\d+[）)]', fontRole: 'title4',
            paragraph: { alignment: 0, firstLineIndent: 0, outlineLevel: 4 }
        },
        {
            id: 'body', name: '正文', builtin: true, enabled: true,
            matchType: 'fallback', pattern: '', fontRole: 'body',
            paragraph: { alignment: 0, firstLineIndent: 2, outlineLevel: 10 }
        }
    ]

    const STYLE_NAMES = {
        title: '公文标题',
        title1: '公文一级标题',
        title2: '公文二级标题',
        title3: '公文三级标题',
        title4: '公文四级标题',
        body: '公文正文'
    }

    function clone(value) {
        return JSON.parse(JSON.stringify(value))
    }

    function defaultsById(id) {
        return DEFAULT_RULES.find(function (rule) { return rule.id === id })
    }

    function normalizeRule(rule) {
        const defaults = rule.id ? defaultsById(rule.id) : null
        const merged = Object.assign({}, defaults || {}, rule)
        merged.paragraph = Object.assign({}, defaults ? defaults.paragraph : {}, rule.paragraph || {})
        merged.enabled = merged.enabled !== false
        merged.builtin = !!(defaults ? defaults.builtin : merged.builtin)
        return merged
    }

    function getRules() {
        const settings = GwSettings.get()
        let changed = false

        if (!Array.isArray(settings.rules) || settings.rules.length === 0) {
            settings.rules = clone(DEFAULT_RULES)
            changed = true
        }

        DEFAULT_RULES.forEach(function (rule) {
            if (!settings.rules.some(function (item) { return item.id === rule.id })) {
                settings.rules.push(clone(rule))
                changed = true
            }
        })

        if (changed) GwSettings.save(settings)
        return settings.rules.map(normalizeRule)
    }

    function saveRules(rules) {
        const settings = GwSettings.get()
        settings.rules = clone(rules)
        GwSettings.save(settings)
    }

    function resetRules() {
        const settings = GwSettings.get()
        settings.rules = clone(DEFAULT_RULES)
        GwSettings.save(settings)
        return settings.rules
    }

    function resolveFont(rule) {
        if (rule.fontRole) return GwSettings.get().fonts[rule.fontRole]
        return rule.font
    }

    function applyRule(rule, paragraph) {
        const font = resolveFont(rule)
        if (font) {
            const rangeFont = paragraph.Range.Font
            rangeFont.Name = font.name
            rangeFont.NameFarEast = font.name
            rangeFont.Size = font.size
            rangeFont.Bold = font.bold ? 1 : 0
            rangeFont.Italic = font.italic ? 1 : 0
        }

        const format = rule.paragraph || {}
        if (typeof format.alignment === 'number') paragraph.Alignment = format.alignment
        if (typeof format.firstLineIndent === 'number') paragraph.CharacterUnitFirstLineIndent = format.firstLineIndent
        if (typeof format.outlineLevel === 'number') paragraph.OutlineLevel = format.outlineLevel
        if (format.lineSpacingRule !== undefined) paragraph.Format.LineSpacingRule = format.lineSpacingRule
        if (format.lineSpacing !== undefined) paragraph.Format.LineSpacing = format.lineSpacing
    }

    function matches(rule, text) {
        if (rule.matchType === 'fallback') return true
        if (rule.matchType !== 'regex' || !rule.pattern) return false
        try {
            return new RegExp(rule.pattern).test(text)
        } catch (e) {
            console.warn('排版规则正则无效：' + rule.name, e)
            return false
        }
    }

    function detectRule(rules, text, isFirstContent, selectionOnly) {
        let matched = null

        if (!selectionOnly && isFirstContent) {
            const titleRule = rules.find(function (rule) { return rule.matchType === 'firstParagraph' })
            const isHeading = rules.some(function (rule) {
                return rule.matchType === 'regex' && matches(rule, text)
            })
            if (titleRule && !isHeading) matched = titleRule
        }
        if (!matched) {
            matched = rules.find(function (rule) {
                return rule.matchType === 'regex' && matches(rule, text)
            })
        }
        if (!matched) {
            matched = rules.find(function (rule) { return rule.matchType === 'fallback' })
        }
        return matched
    }

    function applyBuiltin(id) {
        const rule = getRules().find(function (item) { return item.id === id })
        if (!rule) return

        api.withUndo('套用规则：' + rule.name, function () {
            const paragraphs = api.getSelection().Paragraphs
            for (let i = 1; i <= paragraphs.Count; i++) {
                const paragraph = paragraphs.Item(i)
                applyRule(rule, paragraph)
                if (id === 'body') {
                    try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                }
            }
        })
    }

    function ensureDocumentStyles() {
        const doc = api.getDocument()
        const styles = {}

        getRules().forEach(function (rule) {
            const name = STYLE_NAMES[rule.id]
            if (!name) return

            let style
            try {
                style = doc.Styles.Item(name)
            } catch (e) {
                style = doc.Styles.Add(name, 1)
            }

            const font = resolveFont(rule)
            if (font) {
                style.Font.Name = font.name
                style.Font.NameFarEast = font.name
                style.Font.Size = font.size
                style.Font.Bold = font.bold ? 1 : 0
                style.Font.Italic = font.italic ? 1 : 0
            }

            const paragraph = rule.paragraph || {}
            const format = style.ParagraphFormat
            if (typeof paragraph.alignment === 'number') format.Alignment = paragraph.alignment
            if (typeof paragraph.firstLineIndent === 'number') format.CharacterUnitFirstLineIndent = paragraph.firstLineIndent
            if (typeof paragraph.outlineLevel === 'number') format.OutlineLevel = paragraph.outlineLevel
            if (paragraph.lineSpacingRule !== undefined) format.LineSpacingRule = paragraph.lineSpacingRule
            if (paragraph.lineSpacing !== undefined) format.LineSpacing = paragraph.lineSpacing

            styles[rule.id] = style
        })

        return styles
    }

    function applyDocumentStyles() {
        if (!confirm('将创建或更新“公文标题、公文正文、公文各级标题”样式，并按当前规则套用到全文。是否继续？')) return

        const app = api.getApp()
        const selection = api.getSelection()
        const selectionOnly = selection.Characters.Count > 1
        const paragraphs = selectionOnly ? selection.Paragraphs : api.getDocument().Paragraphs
        const rules = getRules().filter(function (rule) { return rule.enabled !== false })
        const settings = GwSettings.get()
        let firstContentHandled = false
        let count = 0

        app.ScreenUpdating = false
        try {
            api.withUndo('应用公文样式', function () {
                const styles = ensureDocumentStyles()
                for (let i = 1; i <= paragraphs.Count; i++) {
                    const paragraph = paragraphs.Item(i)

                    try {
                        if (paragraph.Range.Information(12)) continue
                    } catch (e) { }

                    const text = paragraph.Range.Text.replace(/[\r\a]/g, '').trim()
                    if (!text) continue

                    const matched = detectRule(rules, text, !firstContentHandled, selectionOnly)
                    firstContentHandled = true
                    if (!matched) continue

                    const style = styles[matched.id]
                    if (style) {
                        paragraph.Style = style
                        count++
                        if (matched.id === 'body') {
                            try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                        }
                    } else {
                        applyRule(matched, paragraph)
                    }

                    if (settings.rulesAutoNumber && /^title[1-4]$/.test(matched.id)) {
                        GwHeading.applyToRange(paragraph.Range, Number(matched.id.slice(-1)))
                    }
                }
            })
            app.StatusBar = '已应用公文样式，共 ' + count + ' 段'
        } finally {
            app.ScreenUpdating = true
        }
    }

    function fullFormat() {
        if (!confirm('将按当前排版规则处理全文，是否继续？')) return

        const app = api.getApp()
        const doc = api.getDocument()
        const selection = api.getSelection()
        const selectionOnly = selection.Characters.Count > 1
        const paragraphs = selectionOnly ? selection.Paragraphs : doc.Paragraphs
        const rules = getRules().filter(function (rule) { return rule.enabled !== false })
        const settings = GwSettings.get()
        let firstContentHandled = false

        app.ScreenUpdating = false
        try {
            api.applyPageSetup()

            api.withUndo('规则化全文排版', function () {
                for (let i = 1; i <= paragraphs.Count; i++) {
                    const paragraph = paragraphs.Item(i)

                    try {
                        if (paragraph.Range.Information(12)) continue
                    } catch (e) { }

                    const text = paragraph.Range.Text.replace(/[\r\a]/g, '').trim()
                    if (!text) continue

                    const matched = detectRule(rules, text, !firstContentHandled, selectionOnly)
                    firstContentHandled = true
                    if (!matched) continue

                    if (settings.rulesAutoNumber && /^title[1-4]$/.test(matched.id)) {
                        GwHeading.applyToRange(paragraph.Range, Number(matched.id.slice(-1)))
                    } else {
                        applyRule(matched, paragraph)
                        if (matched.id === 'body') {
                            try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                        }
                    }
                }
            })

            app.StatusBar = '已按规则完成全文排版'
        } finally {
            app.ScreenUpdating = true
        }
    }

    function openEditor() {
        const dpr = global.devicePixelRatio || 1
        api.getApp().ShowDialog(
            api.getUrlPath() + '/ui/rules.html',
            '排版规则',
            Math.round(760 * dpr),
            Math.round(640 * dpr),
            true
        )
    }

    global.GwRules = {
        DEFAULT_RULES: DEFAULT_RULES,
        getRules: getRules,
        saveRules: saveRules,
        resetRules: resetRules,
        resolveFont: resolveFont,
        applyRule: applyRule,
        applyBuiltin: applyBuiltin,
        applyDocumentStyles: applyDocumentStyles,
        fullFormat: fullFormat,
        openEditor: openEditor
    }
})(window)
