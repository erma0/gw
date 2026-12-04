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
            paragraph: { alignment: 0, firstLineIndent: 2, outlineLevel: 1 }
        },
        {
            id: 'title2', name: '二级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[（(][一二三四五六七八九十百零〇两]+[）)]', fontRole: 'title2',
            paragraph: { alignment: 0, firstLineIndent: 2, outlineLevel: 2 }
        },
        {
            id: 'title3', name: '三级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^\\d+[.．、]', fontRole: 'title3',
            paragraph: { alignment: 0, firstLineIndent: 2, outlineLevel: 3 }
        },
        {
            id: 'title4', name: '四级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[（(]\\d+[）)]', fontRole: 'title4',
            paragraph: { alignment: 0, firstLineIndent: 2, outlineLevel: 4 }
        },
        {
            id: 'body', name: '正文', builtin: true, enabled: true,
            matchType: 'fallback', pattern: '', fontRole: 'body',
            paragraph: { alignment: 0, firstLineIndent: 2, outlineLevel: 10 }
        }
    ]

    const STYLE_NAMES = {
        title: '公文:标题',
        title1: '公文:1级标题',
        title2: '公文:2级标题',
        title3: '公文:3级标题',
        title4: '公文:4级标题',
        body: '公文:正文(缩进)'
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

    const RULES_VERSION = 2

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

        if ((settings.rulesVersion || 1) < RULES_VERSION) {
            settings.rules.forEach(function (rule) {
                if (/^title[1-4]$/.test(rule.id) && rule.paragraph && rule.paragraph.firstLineIndent === 0) {
                    rule.paragraph.firstLineIndent = 2
                }
            })
            settings.rulesVersion = RULES_VERSION
            changed = true
        }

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

    function applyRule(rule, paragraph, paragraphOnly) {
        if (!paragraphOnly) {
            const font = resolveFont(rule)
            if (font) {
                const rangeFont = paragraph.Range.Font
                rangeFont.Name = font.name
                rangeFont.NameFarEast = font.name
                rangeFont.Size = font.size
                rangeFont.Bold = font.bold ? 1 : 0
                rangeFont.Italic = font.italic ? 1 : 0
            }
        }

        const format = rule.paragraph || {}
        if (typeof format.alignment === 'number') paragraph.Alignment = format.alignment
        if (typeof format.alignment === 'number' || typeof format.firstLineIndent === 'number') {
            try {
                paragraph.CharacterUnitLeftIndent = 0
                paragraph.LeftIndent = 0
            } catch (e) { }
        }
        if (typeof format.firstLineIndent === 'number') {
            paragraph.CharacterUnitFirstLineIndent = format.firstLineIndent
            if (format.firstLineIndent === 0) {
                try { paragraph.FirstLineIndent = 0 } catch (e) { }
            }
        }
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

    const HEADING_MAX_LENGTH = 50

    function getParagraphInfo(paragraph) {
        const text = paragraph.Range.Text.replace(/[\r\a]/g, '').trim()
        let listString = ''
        try {
            listString = String(paragraph.Range.ListFormat.ListString || '')
                .replace(/[\r\a\t]/g, '')
                .trim()
        } catch (e) {
            // 非列表段落读取 ListString 可能报错
        }
        return {
            text: text,
            listString: listString,
            full: (listString + text).trim()
        }
    }

    function isHeadingMatch(rule, text) {
        if (!/^title[1-4]$/.test(rule.fontRole || '')) return true
        let plain = text
        if (rule.pattern) {
            try { plain = text.replace(new RegExp(rule.pattern), '') } catch (e) { }
        }
        if (plain.length > HEADING_MAX_LENGTH) return false
        if (plain.indexOf('。') >= 0) return false
        return true
    }

    const CN_ORDINAL = /^[（(]?[一二三四五六七八九十百零〇两]+[）)、]/

    function isTitleCandidate(info) {
        if (CN_ORDINAL.test(info.listString) || CN_ORDINAL.test(info.text)) return false
        if (!info.text || info.text.length > 60) return false
        return !/[。；;，,]$/.test(info.text)
    }

    function detectRule(rules, info, isFirstContent, selectionOnly) {
        let matched = null

        if (!selectionOnly && isFirstContent) {
            const titleRule = rules.find(function (rule) { return rule.matchType === 'firstParagraph' })
            if (titleRule && isTitleCandidate(info)) matched = titleRule
        }
        if (!matched) {
            matched = rules.find(function (rule) {
                return rule.matchType === 'regex' && matches(rule, info.full) && isHeadingMatch(rule, info.full)
            })
        }
        if (!matched) {
            matched = rules.find(function (rule) { return rule.matchType === 'fallback' })
        }
        return matched
    }

    function isWholeDocument(selection, doc) {
        try {
            const content = doc.Content
            return selection.Start <= content.Start + 1 && selection.End >= content.End - 2
        } catch (e) {
            return false
        }
    }

    let fontWarningShown = false

    function checkMissingFonts() {
        if (fontWarningShown) return true

        const fonts = GwSettings.get().fonts || {}
        const names = []
        Object.keys(fonts).forEach(function (key) {
            const name = fonts[key] && fonts[key].name
            if (name && names.indexOf(name) < 0) names.push(name)
        })

        const installed = {}
        try {
            const fontNames = api.getApp().FontNames
            for (let i = 1; i <= fontNames.Count; i++) {
                installed[String(fontNames.Item(i)).toLowerCase()] = true
            }
        } catch (e) {
            return true
        }

        const missing = names.filter(function (name) {
            return !installed[name.toLowerCase()]
        })
        if (!missing.length) {
            fontWarningShown = true
            return true
        }

        const ok = confirm('以下字体未安装，排版后会由系统替代显示：\n' +
            missing.join('、') + '\n\n建议安装后再排版。是否继续？')
        if (ok) fontWarningShown = true
        return ok
    }

    function applyBuiltin(id) {
        const rule = getRules().find(function (item) { return item.id === id })
        if (!rule) return

        api.withUndo('套用规则：' + rule.name, function () {
            const paragraphs = api.getSelection().Paragraphs
            for (let i = 1; i <= paragraphs.Count; i++) {
                const paragraph = paragraphs.Item(i)
                if (id === 'body' || id === 'title') {
                    try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                }
                applyRule(rule, paragraph)
            }
        })
    }

    function getOrCreateStyle(doc, name) {
        try {
            return { style: doc.Styles.Item(name), created: false }
        } catch (e) {
            return { style: doc.Styles.Add(name, 1), created: true }
        }
    }

    function setStyleFont(style, font) {
        if (!font) return
        style.Font.NameFarEast = font.name
        style.Font.Size = font.size
        style.Font.Bold = font.bold ? 1 : 0
        style.Font.Italic = font.italic ? 1 : 0
        try { style.BaseStyle = -1 } catch (e) { }
    }

    function ensureDocumentStyles() {
        const doc = api.getDocument()
        const fonts = api.getSettings().fonts
        const result = {}

        const title = getOrCreateStyle(doc, STYLE_NAMES.title)
        setStyleFont(title.style, fonts.title)
        title.style.ParagraphFormat.Alignment = api.ENUM.alignCenter
        try {
            title.style.ParagraphFormat.CharacterUnitFirstLineIndent = 0
            title.style.ParagraphFormat.CharacterUnitLeftIndent = 0
        } catch (e) { }
        result.title = title.style

        const headings = [
            { id: 'title1', outline: 1, numberStyle: 39, format: '%1、' },
            { id: 'title2', outline: 2, numberStyle: 39, format: '（%1）' },
            { id: 'title3', outline: 3, numberStyle: 0, format: '%1．' },
            { id: 'title4', outline: 4, numberStyle: 0, format: '（%1）' }
        ]

        headings.forEach(function (def) {
            const item = getOrCreateStyle(doc, STYLE_NAMES[def.id])
            setStyleFont(item.style, fonts[def.id])
            item.style.ParagraphFormat.OutlineLevel = def.outline
            item.style.ParagraphFormat.Alignment = 0
            item.style.ParagraphFormat.CharacterUnitFirstLineIndent = 2
            try { item.style.ParagraphFormat.CharacterUnitLeftIndent = 0 } catch (e) { }
            try {
                item.style.ParagraphFormat.SpaceBefore = 0
                item.style.ParagraphFormat.SpaceAfter = 0
            } catch (e) { }

            if (item.created) {
                try {
                    const template = doc.ListTemplates.Add(false)
                    const level = template.ListLevels.Item(1)
                    level.NumberStyle = def.numberStyle
                    level.NumberFormat = def.format
                    level.TrailingCharacter = 2
                    level.TextPosition = 0
                    level.NumberPosition = 0
                    const font = fonts[def.id]
                    if (font) {
                        level.Font.Name = font.name
                        level.Font.NameFarEast = font.name
                        level.Font.Size = font.size
                        level.Font.Bold = font.bold ? 1 : 0
                        level.Font.Italic = font.italic ? 1 : 0
                    }
                    item.style.LinkToListTemplate(template)
                } catch (e) {
                    console.warn('创建样式编号失败：' + STYLE_NAMES[def.id], e)
                }
            }

            result[def.id] = item.style
        })

        const body = getOrCreateStyle(doc, '公文:正文')
        setStyleFont(body.style, fonts.body)
        try { body.style.ParagraphFormat.CharacterUnitFirstLineIndent = 0 } catch (e) { }

        const bodyIndent = getOrCreateStyle(doc, '公文:正文(缩进)')
        setStyleFont(bodyIndent.style, fonts.body)
        bodyIndent.style.ParagraphFormat.CharacterUnitFirstLineIndent = 2
        result.body = bodyIndent.style

        return result
    }

    function createDocumentStyles() {
        if (!confirm('将创建或更新“公文:标题、公文:正文、公文:正文(缩进)、公文:各级标题”样式。是否继续？')) return

        const app = api.getApp()
        app.ScreenUpdating = false
        try {
            api.withUndo('创建公文样式', function () {
                ensureDocumentStyles()
            })
            app.StatusBar = '公文样式已创建或更新，可在样式库中选用'
        } finally {
            app.ScreenUpdating = true
        }
    }

    function fullFormat() {
        const selection = api.getSelection()
        const doc = api.getDocument()
        const selectionOnly = selection.Characters.Count > 1 && !isWholeDocument(selection, doc)
        const scope = selectionOnly ? '所选范围' : '全文（含页面设置）'

        if (!checkMissingFonts()) return
        if (!confirm('将按当前排版规则处理' + scope + '，是否继续？')) return

        const app = api.getApp()
        const paragraphs = selectionOnly ? selection.Paragraphs : doc.Paragraphs
        const rules = getRules().filter(function (rule) { return rule.enabled !== false })
        const settings = GwSettings.get()
        let firstContentHandled = false

        app.ScreenUpdating = false
        try {
            if (!selectionOnly) api.applyPageSetup()

            api.withUndo('规则化排版', function () {
                for (let i = 1; i <= paragraphs.Count; i++) {
                    const paragraph = paragraphs.Item(i)

                    try {
                        if (paragraph.Range.Information(12)) continue
                    } catch (e) { }

                    const info = getParagraphInfo(paragraph)
                    if (!info.text) continue

                    const matched = detectRule(rules, info, !firstContentHandled, selectionOnly)
                    firstContentHandled = true
                    if (!matched) continue

                    if (matched.id === 'title') {
                        try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                    }

                    if (settings.rulesAutoNumber && /^title[1-4]$/.test(matched.id)) {
                        const alreadyNumbered = !!info.listString || matches(matched, info.text)
                        if (alreadyNumbered) {
                            applyRule(matched, paragraph)
                            GwHeading.syncAutoNumberFont(paragraph, Number(matched.id.slice(-1)))
                        } else {
                            GwHeading.applyToRange(paragraph.Range, Number(matched.id.slice(-1)))
                            applyRule(matched, paragraph, true)
                        }
                        try {
                            paragraph.Format.SpaceBefore = 0
                            paragraph.Format.SpaceAfter = 0
                        } catch (e) { }
                    } else {
                        applyRule(matched, paragraph)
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
            Math.round(660 * dpr),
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
        createDocumentStyles: createDocumentStyles,
        fullFormat: fullFormat,
        openEditor: openEditor,
        getParagraphInfo: getParagraphInfo,
        isHeadingMatch: isHeadingMatch,
        isTitleCandidate: isTitleCandidate,
        detectRule: detectRule,
        isWholeDocument: isWholeDocument
    }
})(window)
