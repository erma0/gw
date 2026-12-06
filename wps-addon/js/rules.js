(function (global) {
    const api = global.GwApi

    const DEFAULT_RULES = [
        {
            id: 'title', name: '文件标题', builtin: true, enabled: true,
            matchType: 'firstParagraph', pattern: '', fontRole: 'title',
            paragraph: { alignment: 1, firstLineIndent: 0, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'title1', name: '一级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[一二三四五六七八九十百零〇两]+、', fontRole: 'title1',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 1, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'title2', name: '二级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[（(][一二三四五六七八九十百零〇两]+[）)]', fontRole: 'title2',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 2, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'title3', name: '三级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^\\d+(?:[．](?!\\d)|、|\\.(?!\\d))', fontRole: 'title3',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 3, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'title4', name: '四级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[（(]\\d+[）)]', fontRole: 'title4',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 4, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'body', name: '正文', builtin: true, enabled: true,
            matchType: 'fallback', pattern: '', fontRole: 'body',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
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

    let regexCache = Object.create(null)

    function compileRegex(pattern) {
        if (Object.prototype.hasOwnProperty.call(regexCache, pattern)) return regexCache[pattern]
        const regex = new RegExp(pattern)
        regexCache[pattern] = regex
        return regex
    }

    function defaultsById(id) {
        return DEFAULT_RULES.find(function (rule) { return rule.id === id })
    }

    function normalizeRule(rule) {
        const defaults = rule.id ? defaultsById(rule.id) : null
        const merged = Object.assign({}, defaults || {}, rule)
        merged.paragraph = Object.assign({}, defaults ? defaults.paragraph : {}, rule.paragraph || {})
        if (merged.paragraph.spaceBefore === undefined) merged.paragraph.spaceBefore = 0
        if (merged.paragraph.spaceAfter === undefined) merged.paragraph.spaceAfter = 0
        merged.enabled = merged.enabled !== false
        merged.builtin = !!(defaults ? defaults.builtin : merged.builtin)
        return merged
    }

    const RULES_VERSION = 3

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

        const rulesVersion = settings.rulesVersion || 1
        if (rulesVersion < 2) {
            settings.rules.forEach(function (rule) {
                if (/^title[1-4]$/.test(rule.id) && rule.paragraph && rule.paragraph.firstLineIndent === 0) {
                    rule.paragraph.firstLineIndent = 2
                }
            })
        }
        if (rulesVersion < 3) {
            settings.rules.forEach(function (rule) {
                if (!/^(title[1-4]|body)$/.test(rule.id) || !rule.paragraph) return
                if (rule.paragraph.alignment === 0) rule.paragraph.alignment = 3
                if (rule.paragraph.spaceBefore === undefined) rule.paragraph.spaceBefore = 0
                if (rule.paragraph.spaceAfter === undefined) rule.paragraph.spaceAfter = 0
            })
        }
        if (rulesVersion < RULES_VERSION) {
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
        regexCache = Object.create(null)
        fontWarningShown = false
    }

    function resolveFont(rule) {
        if (rule.fontRole && rule.fontRole !== 'custom') return GwSettings.get().fonts[rule.fontRole]
        return rule.font
    }

    function applyRule(rule, paragraph, paragraphOnly) {
        if (!paragraphOnly) {
            const font = resolveFont(rule)
            if (font) {
                if (api.setRangeFont) {
                    api.setRangeFont(paragraph.Range.Font, font)
                } else {
                    const rangeFont = paragraph.Range.Font
                    rangeFont.Name = font.name
                    rangeFont.NameFarEast = font.name
                    rangeFont.Size = font.size
                    rangeFont.Bold = font.bold ? 1 : 0
                    rangeFont.Italic = font.italic ? 1 : 0
                }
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
        try {
            if (typeof format.spaceBefore === 'number') paragraph.Format.SpaceBefore = format.spaceBefore
            if (typeof format.spaceAfter === 'number') paragraph.Format.SpaceAfter = format.spaceAfter
        } catch (e) { }
        if (format.lineSpacingRule !== undefined) paragraph.Format.LineSpacingRule = format.lineSpacingRule
        if (format.lineSpacing !== undefined) paragraph.Format.LineSpacing = format.lineSpacing
    }

    function matches(rule, text) {
        if (rule.matchType === 'fallback') return true
        if (rule.matchType !== 'regex' || !rule.pattern) return false
        try {
            return compileRegex(rule.pattern).test(text)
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
            try { plain = text.replace(compileRegex(rule.pattern), '') } catch (e) { }
        }
        if (plain.length > HEADING_MAX_LENGTH) return false
        if (plain.indexOf('。') >= 0) return false
        return true
    }

    const CN_ORDINAL = /^[（(]?[一二三四五六七八九十百零〇两]+[）)、]/

    function isTitleCandidate(info) {
        if (CN_ORDINAL.test(info.listString) || CN_ORDINAL.test(info.text)) return false
        if (!info.text || info.text.length > 60) return false
        return !/[。；;，,：:！!？?]$/.test(info.text)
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

    function checkMissingFonts(rules) {
        if (fontWarningShown) return true

        const list = rules || getRules().filter(function (rule) { return rule.enabled !== false })
        const names = []
        list.forEach(function (rule) {
            const font = resolveFont(rule)
            if (font && font.name && names.indexOf(font.name) < 0) names.push(font.name)
        })

        const installed = {}
        try {
            const names = typeof api.getInstalledFonts === 'function' ? api.getInstalledFonts() : null
            if (names) {
                names.forEach(function (name) { installed[name.toLowerCase()] = true })
            } else {
                const fontNames = api.getApp().FontNames
                for (let i = 1; i <= fontNames.Count; i++) {
                    installed[String(fontNames.Item(i)).toLowerCase()] = true
                }
            }
        } catch (e) {
            return true
        }
        if (!Object.keys(installed).length) return true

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
        if (!checkMissingFonts([rule])) return

        api.withBulk('套用规则：' + rule.name, function () {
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
        const general = GwSettings.get().general || {}
        if (general.latinFont) {
            try { style.Font.NameAscii = general.latinFont } catch (e) { }
            try { style.Font.NameOther = general.latinFont } catch (e) { }
        }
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
            { id: 'title3', outline: 3, numberStyle: 0, format: '%1.' },
            { id: 'title4', outline: 4, numberStyle: 0, format: '（%1）' }
        ]

        headings.forEach(function (def) {
            const item = getOrCreateStyle(doc, STYLE_NAMES[def.id])
            setStyleFont(item.style, fonts[def.id])
            item.style.ParagraphFormat.OutlineLevel = def.outline
            item.style.ParagraphFormat.Alignment = api.ENUM.alignJustify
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
        try { body.style.ParagraphFormat.Alignment = api.ENUM.alignJustify } catch (e) { }

        const bodyIndent = getOrCreateStyle(doc, '公文:正文(缩进)')
        setStyleFont(bodyIndent.style, fonts.body)
        bodyIndent.style.ParagraphFormat.CharacterUnitFirstLineIndent = 2
        try { bodyIndent.style.ParagraphFormat.Alignment = api.ENUM.alignJustify } catch (e) { }
        result.body = bodyIndent.style

        return result
    }

    function showStylePane() {
        const app = api.getApp()
        let shown = false
        try {
            const pane = app.TaskPanes.Item(api.ENUM.taskPaneFormatting)
            if (pane) {
                pane.Visible = true
                shown = true
            }
        } catch (e) { }
        if (!shown) {
            try {
                const bars = app.CommandBars
                if (bars && typeof bars.ExecuteMso === 'function') {
                    bars.ExecuteMso('StylesPane')
                }
            } catch (e) { }
        }
        try { app.ShowStylePreviews = true } catch (e) { }
    }

    function createDocumentStyles() {
        api.withBulk('创建公文样式', function () {
            ensureDocumentStyles()
        })
        showStylePane()
    }

    let formatRunning = false

    function writeFormatJob(storage, key, patch) {
        if (!storage) return
        let job = null
        try { job = JSON.parse(storage.getItem(key) || 'null') } catch (e) { }
        job = Object.assign({}, job || {}, patch)
        try { storage.setItem(key, JSON.stringify(job)) } catch (e) { }
    }

    function openFullFormat() {
        if (formatRunning) {
            api.notify('正在排版，请稍候')
            return
        }
        const rules = getRules().filter(function (rule) { return rule.enabled !== false })
        if (!checkMissingFonts(rules)) return

        const storage = global.wps && global.wps.PluginStorage
        const docKey = api.getDocKey()
        const jobId = Date.now() + '-' + Math.random().toString(36).slice(2)
        const jobKey = 'gwFormatJob:' + docKey + ':' + jobId
        const cancelKey = 'gwFormatCancel:' + docKey + ':' + jobId
        writeFormatJob(storage, jobKey, {
            state: 'running',
            done: 0,
            total: 1,
            text: '正在准备排版…',
            started: Date.now()
        })
        if (storage) {
            try { storage.removeItem(cancelKey) } catch (e) { }
        }

        formatRunning = true
        try {
            api.showDialog('/ui/format-progress.html?job=' + encodeURIComponent(jobId) +
                '&doc=' + encodeURIComponent(docKey), '一键排版', 340, 164,
                { modal: false, hasCaption: false })
        } catch (e) {
            formatRunning = false
            api.showError(e, '一键排版失败')
            return
        }
        fullFormatAsync({
            skipFontCheck: true,
            onProgress: function (done, total, text) {
                writeFormatJob(storage, jobKey, {
                    state: 'running',
                    done: done,
                    total: total || 1,
                    text: text || ''
                })
            },
            shouldCancel: function () {
                if (!storage) return false
                try { return storage.getItem(cancelKey) === '1' } catch (e) { return false }
            }
        }).then(function (result) {
            formatRunning = false
            const elapsed = result && result.elapsed ? result.elapsed : 0
            let state = 'done'
            let text = '排版完成'
            if (result && result.skipped) {
                state = 'skipped'
                text = ''
            } else if (result && result.cancelled) {
                state = 'cancelled'
                text = '排版已取消'
            } else if (result && result.aborted) {
                state = 'aborted'
                text = '排版已中止：文档内容发生变化'
            }
            writeFormatJob(storage, jobKey, {
                state: state,
                done: state === 'done' ? (result && result.total) || 1 : 0,
                total: (result && result.total) || 1,
                text: text,
                summary: (result && result.summary) || '',
                doneText: '排版完成',
                cancelText: state === 'cancelled' ? text : '',
                elapsed: elapsed,
                finished: Date.now()
            })
            if (storage) {
                try { storage.removeItem(cancelKey) } catch (e) { }
                setTimeout(function () {
                    try { storage.removeItem(jobKey) } catch (e) { }
                    try { storage.removeItem(cancelKey) } catch (e) { }
                }, 10000)
            }
        }).catch(function (err) {
            formatRunning = false
            const message = (err && err.message) || String(err)
            if (storage) {
                writeFormatJob(storage, jobKey, {
                    state: 'error',
                    text: message,
                    finished: Date.now()
                })
                try { storage.removeItem(cancelKey) } catch (e) { }
                setTimeout(function () {
                    try { storage.removeItem(jobKey) } catch (e) { }
                }, 60000)
            } else {
                api.showError(err, '一键排版失败')
            }
        })
    }

    async function fullFormatAsync(options) {
        const opts = options || {}
        const onProgress = typeof opts.onProgress === 'function' ? opts.onProgress : null
        const shouldCancel = typeof opts.shouldCancel === 'function' ? opts.shouldCancel : null
        const perfStart = Date.now()
        const selection = api.getSelection()
        const doc = api.getDocument()
        const selectionOnly = api.hasSelection(selection) && !isWholeDocument(selection, doc)
        const rules = getRules().filter(function (rule) { return rule.enabled !== false })
        if (!opts.skipFontCheck && !checkMissingFonts(rules)) return { summary: '', skipped: true }

        const app = api.getApp()
        const paragraphs = selectionOnly ? selection.Paragraphs : doc.Paragraphs
        const total = paragraphs.Count
        const settings = GwSettings.get()
        const includeTables = settings.rulesIncludeTables === true
        const counts = {}
        let firstContentHandled = false
        let lastProgressAt = 0
        let progressDone = 0
        let screenUpdating = true
        try { screenUpdating = app.ScreenUpdating } catch (e) { }
        function notify(done, doneTotal, text) {
            progressDone = done
            if (onProgress) {
                try { onProgress(done, doneTotal, text) } catch (e) { }
            }
        }

        app.ScreenUpdating = false
        notify(0, total, '正在准备排版…')
        let aborted = false
        let cancelled = false
        try {
            if (!selectionOnly) api.applyPageSetup()

            await api.withUndoAsync('规则化排版', async function () {
                for (let i = 1; i <= total; i++) {
                    if (shouldCancel && (i === 1 || i % 10 === 0) && shouldCancel()) {
                        cancelled = true
                        break
                    }
                    const now = Date.now()
                    if (i === total || now - lastProgressAt >= 300) {
                        lastProgressAt = now
                        notify(i, total, '正在排版第 ' + i + ' / ' + total + ' 段' +
                            '（' + Math.round((i / total) * 100) + '%）')
                    }
                    if (i % 10 === 0) {
                        await new Promise(function (resolve) { setTimeout(resolve, 0) })
                        // 异步让出期间用户可能编辑文档，段落数变化会导致索引错位，直接中止
                        if (paragraphs.Count !== total) {
                            aborted = true
                            break
                        }
                    }

                    const paragraph = paragraphs.Item(i)

                    try {
                        if (!includeTables && paragraph.Range.Information(api.ENUM.informationInTable)) continue
                    } catch (e) { }

                    const info = getParagraphInfo(paragraph)
                    if (!info.text) continue

                    const matched = detectRule(rules, info, !firstContentHandled, selectionOnly)
                    firstContentHandled = true
                    if (!matched) continue
                    counts[matched.name] = (counts[matched.name] || 0) + 1

                    if (matched.id === 'title') {
                        try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                    }

                    const autoNumber = matched.autoNumber === undefined
                        ? settings.rulesAutoNumber
                        : matched.autoNumber !== false
                    if (autoNumber && /^title[1-4]$/.test(matched.id)) {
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
        } catch (e) {
            throw e
        } finally {
            try { app.ScreenUpdating = screenUpdating } catch (e) { }
        }

        if (cancelled) {
            notify(progressDone, total, '排版已取消')
            if (api.perfLog) api.perfLog('一键排版', Date.now() - perfStart, '取消')
            return { summary: '', cancelled: true, total: total }
        }

        if (aborted) {
            notify(progressDone, total, '排版已中止：文档内容发生变化')
            if (api.perfLog) api.perfLog('一键排版', Date.now() - perfStart, '中止')
            return { summary: '', aborted: true }
        }

        const summary = Object.keys(counts).map(function (name) {
            return name + ' ' + counts[name]
        }).join('、')
        const elapsed = Date.now() - perfStart
        if (api.perfLog) api.perfLog('一键排版', elapsed, total + '段')
        notify(total, total, '已按规则完成' + (selectionOnly ? '所选范围' : '全文') +
            '排版' + (summary ? '：' + summary : '') +
            '（' + (elapsed / 1000).toFixed(1) + 's）')
        return { summary: summary, elapsed: elapsed, total: total }
    }

    function openEditor() {
        api.showDialog('/ui/rules.html', '排版规则', 760, 660)
    }

    global.GwRules = {
        DEFAULT_RULES: DEFAULT_RULES,
        getRules: getRules,
        saveRules: saveRules,
        resolveFont: resolveFont,
        applyRule: applyRule,
        applyBuiltin: applyBuiltin,
        createDocumentStyles: createDocumentStyles,
        openFullFormat: openFullFormat,
        fullFormatAsync: fullFormatAsync,
        openEditor: openEditor,
        getParagraphInfo: getParagraphInfo,
        isHeadingMatch: isHeadingMatch,
        isTitleCandidate: isTitleCandidate,
        detectRule: detectRule,
        isWholeDocument: isWholeDocument
    }
})(window)
