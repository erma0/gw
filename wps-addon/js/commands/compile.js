(function (global) {
    const api = global.GwApi
    const JOB_KEY = 'gwCompileJob'
    const PANE_ID_KEY = 'gwCompilePaneId'
    const PANE_OWNER_KEY = 'gwPaneOwner:'
    const DLG_AT_KEY = 'gwCompileDlgAt'
    const PANE_WIDTH = 360
    const PANE_MIN_WIDTH = 320
    const DOCK_RIGHT = 2
    let paneCache = null
    let running = false
    const titleCache = Object.create(null)

    function mainPage() {
        return global.GW_MAIN_PAGE === true && !global.GW_TASKPANE
    }

    function storage() {
        try { return global.wps && global.wps.PluginStorage ? global.wps.PluginStorage : null } catch (e) { return null }
    }
    function storageGet(key) {
        const s = storage()
        if (s) { try { const v = s.getItem(key); if (v != null) return String(v) } catch (e) { } }
        try { if (global.localStorage) { const v = global.localStorage.getItem(key); if (v != null) return String(v) } } catch (e) { }
        return ''
    }
    function storageSet(key, value) {
        const text = String(value)
        const s = storage()
        if (s) { try { s.setItem(key, text) } catch (e) { } }
        try { if (global.localStorage) global.localStorage.setItem(key, text) } catch (e) { }
    }
    function storageRemove(key) {
        const s = storage()
        if (s) { try { s.removeItem(key) } catch (e) { } }
        try { if (global.localStorage) global.localStorage.removeItem(key) } catch (e) { }
    }

    function sendJob(job) {
        const payload = Object.assign({}, job || {}, {
            id: Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 6),
            ts: Date.now()
        })
        storageSet(JOB_KEY, JSON.stringify(payload))
        return payload
    }
    function readJob() {
        const raw = storageGet(JOB_KEY)
        if (!raw) return null
        try {
            const job = JSON.parse(raw)
            if (!job || !job.id) return null
            if (Date.now() - Number(job.ts || 0) > 5 * 60 * 1000) return null
            return job
        } catch (e) { return null }
    }
    function clearJob(id) {
        if (!id) { storageRemove(JOB_KEY); return }
        const current = readJob()
        if (!current || current.id === id) storageRemove(JOB_KEY)
    }

    // 面板 ID 只在本次 WPS 会话内有效：写入 PluginStorage 并标记归属，避免重启后
    // 旧 ID 撞上新会话里其它侧栏的面板，导致误把校对面板当成汇编面板复用。
    function paneIdGet() {
        const s = storage()
        if (!s) return ''
        try {
            const id = s.getItem(PANE_ID_KEY)
            if (id == null || id === '') return ''
            return s.getItem(PANE_OWNER_KEY + String(id)) === 'compile' ? String(id) : ''
        } catch (e) { return '' }
    }
    function paneIdSet(id) {
        const s = storage()
        if (!s) return
        try {
            s.setItem(PANE_OWNER_KEY + String(id), 'compile')
            s.setItem(PANE_ID_KEY, String(id))
        } catch (e) { }
    }

    function getPaneById(id) {
        const wps = global.wps
        if (!wps || id == null || typeof wps.GetTaskPane !== 'function') return null
        try { return wps.GetTaskPane(Number(id)) || null } catch (e) { return null }
    }
    function getExistingPane() {
        if (paneCache) {
            try { if (paneCache.ID != null && getPaneById(paneCache.ID) === null) paneCache = null } catch (e) { paneCache = null }
        }
        if (paneCache) return paneCache
        const savedId = paneIdGet()
        if (savedId) {
            const pane = getPaneById(savedId)
            if (pane) { paneCache = pane; return pane }
        }
        return null
    }
    function open(view) {
        if (!mainPage()) return false
        const wps = global.wps
        const existing = getExistingPane()
        if (existing) {
            try { existing.Visible = true } catch (e) { }
            sendJob({ view: view || 'current' })
            return true
        }
        if (wps && typeof wps.CreateTaskPane === 'function') {
            try {
                const url = api.getUrlPath() + '/ui/compile.html?view=' + encodeURIComponent(view || 'current') + '&t=' + Date.now()
                const pane = wps.CreateTaskPane(url, '汇编排版')
                if (pane) {
                    paneCache = pane
                    try { pane.Width = PANE_WIDTH } catch (e) { }
                    try { pane.MinWidth = PANE_MIN_WIDTH } catch (e) { }
                    try { pane.DockPosition = DOCK_RIGHT } catch (e) { }
                    try { pane.Visible = true } catch (e) { }
                    if (pane.ID != null) paneIdSet(pane.ID)
                    return true
                }
            } catch (e) { }
        }
        const last = Number(storageGet(DLG_AT_KEY)) || 0
        if (Date.now() - last < 4000) {
            api.notify('汇编面板已打开')
            return false
        }
        storageSet(DLG_AT_KEY, String(Date.now()))
        try {
            api.showDialog('/ui/compile.html?view=' + encodeURIComponent(view || 'current') + '&fallback=1', '汇编排版', 420, 680, {
                modal: false,
                hasCaption: true
            })
            return true
        } catch (e) {
            api.showError(e, '打开汇编排版')
            if (global.GwPlatform && typeof global.GwPlatform.recordFailure === 'function') {
                global.GwPlatform.recordFailure('compile', '打开汇编排版：' + ((e && e.message) || e))
            }
            return false
        }
    }
    function touchDialog() { storageSet(DLG_AT_KEY, String(Date.now())) }
    function closeDialogMark() { storageRemove(DLG_AT_KEY) }

    function normalizePath(path) {
        if (global.GwPlatform && typeof global.GwPlatform.normalizePath === 'function') {
            return global.GwPlatform.normalizePath(path)
        }
        return String(path || '').replace(/\//g, '\\').toLowerCase()
    }

    function markChanged(tracker) {
        if (tracker) tracker.changed = true
    }

    function pageSetupSignature(doc) {
        const parts = []
        try {
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const page = sections.Item(i).PageSetup
                parts.push([
                    page.TopMargin, page.BottomMargin, page.LeftMargin, page.RightMargin,
                    page.PageWidth, page.PageHeight, page.Orientation, page.LayoutMode,
                    page.FooterDistance
                ].join(','))
            }
        } catch (e) { }
        return parts.join('|')
    }

    function collectMetaForDoc(doc, rules, settings) {
        const xml = global.GwDocXml
        if (xml && typeof xml.open === 'function') {
            try {
                const session = xml.open({ documentOnly: true, skipStats: true })
                const collected = global.GwCompileCore.collectXmlMeta(session, rules, settings)
                if (collected.meta.length) {
                    collected.xmlBytes = session.raw ? String(session.raw).length : 0
                    return collected
                }
            } catch (e) {
                console.warn('汇编扫描 XML 失败，回退 COM', e)
            }
        }
        return global.GwCompileCore.collectComMeta(doc, api, rules, settings)
    }

    function internalScan(doc) {
        const settings = global.GwSettings.get()
        const rules = global.GwRules.getRules()
        const collected = collectMetaForDoc(doc, rules, settings)
        const analysis = global.GwCompileCore.analyze(collected.meta, {
            rules: rules,
            settings: settings,
            tocCandidates: collected.tocCandidates
        })
        return { settings: settings, rules: rules, collected: collected, analysis: analysis }
    }

    function publicTitles(analysis) {
        return (analysis.titles || []).map(function (item) {
            return {
                wpsIndex: item.index,
                index: item.index,
                text: item.text,
                source: item.source,
                legacy: !!item.legacy,
                enabled: item.enabled !== false,
                outlineLevel: item.outlineLevel
            }
        })
    }

    function scanCurrentTitles() {
        const doc = api.getDocument()
        const scanStarted = Date.now()
        const scanned = internalScan(doc)
        const scanMs = Date.now() - scanStarted
        const rawTitle = global.GwRules.getRawRule('title')
        let templateName = ''
        if (global.GwSettings && typeof global.GwSettings.getActiveTemplateName === 'function') {
            try { templateName = global.GwSettings.getActiveTemplateName() } catch (e) { templateName = '' }
        }
        return {
            titles: publicTitles(scanned.analysis),
            suspects: (scanned.analysis.suspects || []).map(function (item) {
                return { wpsIndex: item.index, index: item.index, text: item.text }
            }),
            tocRanges: scanned.analysis.tocRanges || [],
            hasLegacy: !!scanned.analysis.hasLegacy,
            legacyMode: !!scanned.analysis.legacyMode,
            titleRuleDisabled: !rawTitle || rawTitle.enabled === false,
            templateName: templateName,
            paragraphCount: (scanned.collected.meta || []).length,
            xmlBytes: Number(scanned.collected.xmlBytes) || 0,
            scanMs: scanMs
        }
    }

    function shouldUseCompileOptions(settings) {
        return {
            autoPageBreak: settings.compile && settings.compile.autoPageBreak === true,
            autoBlankLine: settings.compile && settings.compile.autoBlankLine === true,
            autoToc: settings.compile && settings.compile.autoToc === true
        }
    }

    function controlledToc(tocCandidates, firstBoundary) {
        return (tocCandidates || []).filter(function (range) {
            if (!range) return false
            if (firstBoundary) return range.start < firstBoundary
            return range.start <= 6
        }).slice(0, 1)
    }

    function validateAndBuild(payload) {
        const doc = api.getDocument()
        const scanned = internalScan(doc)
        const metaByIndex = new Map()
        scanned.collected.meta.forEach(function (item) { metaByIndex.set(item.index, item) })
        const inputTitles = Array.isArray(payload && payload.titles) ? payload.titles : []
        const boundaries = []
        const skipIndexes = []
        for (let i = 0; i < inputTitles.length; i++) {
            const item = inputTitles[i]
            const meta = metaByIndex.get(Number(item.wpsIndex || item.index))
            if (!meta) throw new Error('文档已变动，请刷新标题列表')
            if (String(meta.text || '').trim() !== String(item.text || '').trim()) {
                throw new Error('文档已变动，请刷新标题列表')
            }
            if (item.enabled === false) skipIndexes.push(meta.index)
            else boundaries.push(meta.index)
        }
        boundaries.sort(function (a, b) { return a - b })
        skipIndexes.sort(function (a, b) { return a - b })
        if (!boundaries.length) throw new Error('请至少勾选一个文件大标题')
        const firstBoundary = boundaries.length ? boundaries[0] : 0
        const tocRanges = controlledToc(scanned.collected.tocCandidates, firstBoundary)
        return {
            boundaries: boundaries,
            skipIndexes: skipIndexes,
            tocRanges: tocRanges,
            settings: scanned.settings,
            rules: scanned.rules,
            meta: scanned.collected.meta
        }
    }

    function hasNonControlledToc(doc, tocRanges) {
        let count = 0
        try { count = Number(doc.TablesOfContents.Count) || 0 } catch (e) { count = 0 }
        return count > (tocRanges ? tocRanges.length : 0)
    }

    function shiftList(list, range, removed) {
        const result = []
        for (let i = 0; i < list.length; i++) {
            const value = list[i]
            if (value < range.start) result.push(value)
            else if (value > range.end) result.push(value - removed)
        }
        return result
    }

    function removeControlledToc(doc, range) {
        if (!range) return { removed: 0, error: '无目录范围' }
        const paragraphs = doc.Paragraphs
        const before = Number(paragraphs.Count) || 0
        if (range.start < 1 || range.end > before || range.end < range.start) {
            return { removed: 0, error: '目录范围超出文档段落数' }
        }
        try {
            const startPos = paragraphs.Item(range.start).Range.Start
            const endPos = paragraphs.Item(range.end).Range.End
            doc.Range(startPos, endPos).Delete()
            const after = Number(paragraphs.Count) || 0
            return { removed: before - after, error: '' }
        } catch (e) {
            return { removed: 0, error: (e && e.message) || String(e) }
        }
    }

    function setRangeFontDirect(rangeFont, font, settings) {
        if (!rangeFont || !font) return
        rangeFont.Name = font.name
        rangeFont.NameFarEast = font.name
        const latin = settings && settings.general && settings.general.latinFont
        if (latin) {
            try { rangeFont.NameAscii = latin } catch (e) { }
            try { rangeFont.NameOther = latin } catch (e) { }
        }
        rangeFont.Size = font.size
        rangeFont.Bold = font.bold ? 1 : 0
        rangeFont.Italic = font.italic ? 1 : 0
        try { rangeFont.Color = 0 } catch (e) { }
        try { rangeFont.Underline = 0 } catch (e) { }
    }

    function resolveRoleFont(settings, rules, role) {
        const rule = (rules || []).find(function (item) { return item.id === role }) ||
            (rules || []).find(function (item) { return item.fontRole === role })
        if (rule) {
            const font = global.GwRules.resolveFont(rule, settings)
            if (font && font.name) return font
        }
        return (settings.fonts && (settings.fonts[role] || settings.fonts.body)) || null
    }

    function pageLineSpacing(settings) {
        const page = settings.page || {}
        if (!page.gongwenLayout) return null
        return { rule: 4, spacing: page.lineSpacing }
    }

    function applyTocTitleFormat(paragraph, settings, rules, pageBreak) {
        const font = resolveRoleFont(settings, rules, 'title')
        if (font) setRangeFontDirect(paragraph.Range.Font, font, settings)
        const fmt = paragraph.Format
        try { fmt.Alignment = 1 } catch (e) { }
        try { fmt.FirstLineIndent = 0; fmt.CharacterUnitFirstLineIndent = 0 } catch (e) { }
        try { fmt.LeftIndent = 0; fmt.CharacterUnitLeftIndent = 0 } catch (e) { }
        try { fmt.RightIndent = 0 } catch (e) { }
        try { fmt.SpaceBefore = 0; fmt.SpaceAfter = 0 } catch (e) { }
        try { fmt.PageBreakBefore = !!pageBreak } catch (e) { }
        try { paragraph.OutlineLevel = 10 } catch (e) { }
        const line = pageLineSpacing(settings)
        if (line) {
            try { fmt.LineSpacingRule = line.rule; fmt.LineSpacing = line.spacing } catch (e) { }
        }
        try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
    }

    function detectTocLevel(paragraph) {
        try {
            const style = paragraph.Style
            const name = String((style && (style.NameLocal || style.Name)) || paragraph.StyleName || '')
            const match = name.match(/(?:TOC|目录)\s*([1-9])/i) || name.match(/([1-9])$/)
            if (match) {
                const level = Number(match[1])
                if (level >= 1 && level <= 3) return level
            }
        } catch (e) { }
        try {
            const styleValue = Number(paragraph.Style)
            if (styleValue <= -20 && styleValue >= -22) return Math.abs(styleValue) - 19
        } catch (e) { }
        try {
            const outline = Number(paragraph.OutlineLevel)
            if (outline >= 1 && outline <= 3) return outline
        } catch (e) { }
        return 1
    }

    function applyTocEntryFormat(paragraph, level, settings, rules) {
        try { paragraph.Style = -20 - (level - 1) } catch (e) { }
        const role = 'title' + level
        const font = resolveRoleFont(settings, rules, role)
        if (font) setRangeFontDirect(paragraph.Range.Font, font, settings)
        const fmt = paragraph.Format
        const leftChars = (level - 1) * 2
        try { fmt.FirstLineIndent = 0; fmt.CharacterUnitFirstLineIndent = 0 } catch (e) { }
        try {
            fmt.CharacterUnitLeftIndent = leftChars
            fmt.LeftIndent = font ? font.size * leftChars : leftChars * 16
        } catch (e) { }
        try { fmt.SpaceBefore = 0; fmt.SpaceAfter = 0 } catch (e) { }
        try { fmt.Alignment = 0 } catch (e) { }
        try { paragraph.OutlineLevel = 10 } catch (e) { }
        const line = pageLineSpacing(settings)
        if (line) {
            try { fmt.LineSpacingRule = line.rule; fmt.LineSpacing = line.spacing } catch (e) { }
        }
        try {
            const links = paragraph.Range.Hyperlinks
            for (let i = 1; i <= links.Count; i++) {
                const link = links.Item(i)
                setRangeFontDirect(link.Range.Font, font || {}, settings)
                try { link.Range.Font.Color = 0 } catch (e) { }
                try { link.Range.Font.Underline = 0 } catch (e) { }
            }
        } catch (e) { }
        try {
            paragraph.Range.Font.Color = 0
            paragraph.Range.Font.Underline = 0
        } catch (e) { }
    }

    function styleTocRange(doc, rangeStart, rangeEnd, settings, rules) {
        const paragraphs = doc.Paragraphs
        const total = Number(paragraphs.Count) || 0
        for (let i = 1; i <= total; i++) {
            const paragraph = paragraphs.Item(i)
            if (!paragraph) continue
            let start = 0
            let end = 0
            try { start = Number(paragraph.Range.Start); end = Number(paragraph.Range.End) } catch (e) { continue }
            if (start > rangeEnd + 2) break
            if (start < rangeStart - 1 || end > rangeEnd + 2) continue
            const level = detectTocLevel(paragraph)
            applyTocEntryFormat(paragraph, level, settings, rules)
        }
    }

    // 从插入点向前判断前面是否已有内容且尚未处于页首
    function scanNeedsPageBreakBefore(doc, index) {
        if (index <= 1) return false
        const paragraphs = doc.Paragraphs
        for (let i = index - 1; i >= 1; i--) {
            const prev = paragraphs.Item(i)
            if (!prev) break
            let raw = ''
            try { raw = String(prev.Range.Text || '') } catch (e) { raw = '' }
            if (raw.indexOf('\f') >= 0) return false
            if (raw.replace(/[\r\u0007\s]/g, '').length) return true
            let prevBreak = false
            try {
                const pbb = prev.Format && prev.Format.PageBreakBefore
                prevBreak = !!pbb && pbb !== 0 && pbb !== 9999999
            } catch (e) { }
            if (prevBreak) return false
        }
        return false
    }

    function needPageBreakBeforeParagraph(doc, index) {
        if (index <= 1) return false
        const paragraphs = doc.Paragraphs
        let current = null
        try { current = paragraphs.Item(index) } catch (e) { return false }
        if (!current) return false
        let currentBreak = false
        try {
            const pbb = current.Format.PageBreakBefore
            currentBreak = !!pbb && pbb !== 0 && pbb !== 9999999
        } catch (e) { }
        if (currentBreak) return false
        return scanNeedsPageBreakBefore(doc, index)
    }

    function createTocAt(doc, beforeIndex, settings, rules) {
        const paragraphs = doc.Paragraphs
        const total = Number(paragraphs.Count) || 0
        if (beforeIndex < 1 || beforeIndex > total) throw new Error('找不到第一个文件大标题')
        const boundaryParagraph = paragraphs.Item(beforeIndex)
        let boundaryText = ''
        try { boundaryText = String(boundaryParagraph.Range.Text || '').replace(/[\r\u0007\f]/g, '').trim() } catch (e) { }
        const needTitleBreak = beforeIndex > 1 && scanNeedsPageBreakBefore(doc, beforeIndex)
        const titleIndex = beforeIndex
        let toc = null
        let field = null
        let titleInserted = false
        try {
            boundaryParagraph.Range.InsertParagraphBefore()
            titleInserted = true
            const titleParagraph = paragraphs.Item(titleIndex)
            const titleStart = titleParagraph.Range.Start
            const titleEnd = Math.max(titleStart, titleParagraph.Range.End - 1)
            doc.Range(titleStart, titleEnd).Text = '目 录'
            const titleParagraphAfter = paragraphs.Item(titleIndex)
            applyTocTitleFormat(titleParagraphAfter, settings, rules, needTitleBreak)
            const boundaryAfterTitleIndex = titleIndex + 1
            const boundaryAfterTitle = paragraphs.Item(boundaryAfterTitleIndex)
            let anchorStart = 0
            try { anchorStart = Number(boundaryAfterTitle.Range.Start) } catch (e) { anchorStart = 0 }
            const anchor = doc.Range(anchorStart, anchorStart)
            const variants = [
                function () { return doc.TablesOfContents.Add(anchor, false, 1, 3, false, undefined, true, true, undefined, true, false, true) },
                function () { return doc.TablesOfContents.Add(doc.Range(anchorStart, anchorStart), false, 1, 3, false) },
                function () { return doc.TablesOfContents.Add(doc.Range(anchorStart, anchorStart), false, 1, 3) },
                function () { return doc.TablesOfContents.Add(doc.Range(anchorStart, anchorStart), true, 1, 3) }
            ]
            for (let i = 0; i < variants.length && !toc; i++) {
                try { toc = variants[i]() } catch (e) { toc = null }
            }
            if (!toc) {
                try {
                    const fieldStart = boundaryAfterTitle.Range.Start
                    const fieldRange = doc.Range(fieldStart, fieldStart)
                    field = doc.Fields.Add(fieldRange, -1, 'TOC \\o "1-3" \\h \\z \\u', false)
                    try { field.Update() } catch (e) { }
                } catch (e) {
                    field = null
                }
            }
            if (!toc && !field) throw new Error('当前 WPS 不支持生成目录')
        } catch (e) {
            // 目录创建失败时清掉刚插入的“目 录”标题，避免残留半成品
            if (titleInserted) {
                try {
                    const inserted = paragraphs.Item(titleIndex)
                    if (inserted) inserted.Range.Delete()
                } catch (cleanupErr) { }
            }
            throw e
        }
        if (toc) {
            try { toc.UseHeadingStyles = false } catch (e) { }
            try { toc.UseOutlineLevels = true } catch (e) { }
            try { toc.UpperHeadingLevel = 1; toc.LowerHeadingLevel = 3 } catch (e) { }
            try { toc.RightAlignPageNumbers = true } catch (e) { }
            try { toc.IncludePageNumbers = true } catch (e) { }
            try { toc.UseHyperlinks = true } catch (e) { }
            try { toc.HidePageNumbersInWeb = false } catch (e) { }
            try { toc.TabLeader = 1 } catch (e) { }
            try { toc.Update() } catch (e) { }
        }
        let tocStart = 0
        let tocEnd = 0
        try {
            if (toc && toc.Range) {
                tocStart = Number(toc.Range.Start)
                tocEnd = Number(toc.Range.End)
            } else if (field) {
                const result = field.Result || field
                tocStart = Number(result.Start)
                tocEnd = Number(result.End)
            }
        } catch (e) { }
        if (tocEnd > tocStart) {
            try { styleTocRange(doc, tocStart, tocEnd, settings, rules) } catch (e) { }
        }
        // 目录后第一个文件大标题强制另起页（已有分页则跳过）
        try {
            const afterParagraphs = doc.Paragraphs
            const afterTotal = Number(afterParagraphs.Count) || 0
            for (let i = titleIndex + 1; i <= afterTotal; i++) {
                const p = afterParagraphs.Item(i)
                let text = ''
                try { text = String(p.Range.Text || '').replace(/[\r\u0007\f]/g, '').trim() } catch (e) { text = '' }
                if (boundaryText && text !== boundaryText) continue
                if (tocEnd > 0) {
                    try {
                        if (Number(p.Range.Start) < tocEnd) continue
                    } catch (e) { }
                }
                let styleName = ''
                try { styleName = String((p.Style && (p.Style.NameLocal || p.Style.Name)) || '') } catch (e) { }
                if (/(?:TOC|目录)\s*[1-9]/i.test(styleName)) continue
                if (needPageBreakBeforeParagraph(doc, i)) {
                    try { p.Format.PageBreakBefore = true } catch (e) { }
                }
                break
            }
        } catch (e) { }
        try { refreshToc(doc) } catch (e) { }
        return { titleIndex: titleIndex, tocStart: tocStart, tocEnd: tocEnd }
    }

    function refreshToc(doc) {
        let updated = false
        try {
            const tocs = doc.TablesOfContents
            for (let i = 1; i <= tocs.Count; i++) {
                const toc = tocs.Item(i)
                let ok = false
                try {
                    if (typeof toc.UpdatePageNumbers === 'function') {
                        toc.UpdatePageNumbers()
                        ok = true
                    } else {
                        toc.Update()
                        ok = true
                    }
                } catch (e) {
                    try {
                        toc.Update()
                        ok = true
                    } catch (e2) { }
                }
                if (ok) updated = true
            }
        } catch (e) { }
        if (!updated) {
            try {
                const fields = doc.Fields
                for (let i = 1; i <= fields.Count; i++) {
                    const field = fields.Item(i)
                    try {
                        if (Number(field.Type) === 13) {
                            field.Update()
                            updated = true
                        }
                    } catch (e) { }
                }
            } catch (e) { }
        }
        return updated
    }

    async function executeCompileInside(doc, cfg, tracker) {
        const settings = cfg.settings || global.GwSettings.get()
        const rules = cfg.rules || global.GwRules.getRules()
        let boundaries = (cfg.boundaries || []).slice().sort(function (a, b) { return a - b })
        let skipIndexes = (cfg.skipIndexes || []).slice().sort(function (a, b) { return a - b })
        let tocRanges = (cfg.tocRanges || []).map(function (range) { return { start: range.start, end: range.end } })
        const autoToc = cfg.autoToc === true
        const warnings = []
        let tocCreateAllowed = true
        if (autoToc && tocRanges.length) {
            const removal = removeControlledToc(doc, tocRanges[0])
            if (removal.removed > 0) {
                markChanged(tracker)
                boundaries = shiftList(boundaries, tocRanges[0], removal.removed)
                skipIndexes = shiftList(skipIndexes, tocRanges[0], removal.removed)
                tocRanges = []
                const countAfter = Number(doc.Paragraphs.Count) || 0
                const invalidBoundary = boundaries.some(function (idx) { return idx < 1 || idx > countAfter })
                const invalidSkip = skipIndexes.some(function (idx) { return idx < 1 || idx > countAfter })
                if (invalidBoundary || invalidSkip) {
                    tocCreateAllowed = false
                    warnings.push('旧目录移除后标题序号异常')
                }
            } else {
                tocCreateAllowed = false
                warnings.push('旧目录移除失败：' + (removal.error || '未移除段落'))
            }
        }
        const compile = {
            boundaries: boundaries,
            skipIndexes: skipIndexes,
            autoPageBreak: cfg.autoPageBreak === true || (settings.compile && settings.compile.autoPageBreak === true),
            autoBlankLine: cfg.autoBlankLine === true || (settings.compile && settings.compile.autoBlankLine === true),
            skipFrontMatter: true,
            tocRanges: tocRanges,
            resetAutoNumber: true,
            autoToc: autoToc
        }
        const formatResult = await global.GwRules.fullFormatAsync({
            skipFontCheck: true,
            skipPageSetup: true,
            ignoreSelection: true,
            undo: false,
            changeTracker: tracker,
            compile: compile,
            shouldCancel: cfg.shouldCancel,
            onProgress: cfg.onProgress
        })
        if (formatResult && (formatResult.cancelled || formatResult.aborted)) {
            return { cancelled: !!formatResult.cancelled, aborted: !!formatResult.aborted, formatResult: formatResult, warnings: warnings }
        }
        if (formatResult && formatResult.warning) warnings.push(formatResult.warning)
        if (boundaries.length) {
            if (autoToc && tocCreateAllowed) {
                markChanged(tracker)
                try {
                    createTocAt(doc, boundaries[0], settings, rules)
                } catch (e) {
                    warnings.push('目录未生成：' + ((e && e.message) || String(e)))
                }
            } else if (!autoToc && tocRanges.length) {
                try {
                    if (refreshToc(doc)) markChanged(tracker)
                } catch (e) {
                    warnings.push('目录页码刷新失败：' + ((e && e.message) || String(e)))
                }
            }
        } else if (autoToc) {
            warnings.push('未识别到文件大标题，未生成目录')
        }
        return { formatResult: formatResult, warnings: warnings }
    }

    async function formatCurrent(payload) {
        if (running) {
            api.notify('正在汇编排版，请稍候')
            return { skipped: true, changed: false }
        }
        if (global.GwRules.isFormatRunning()) {
            api.notify('正在排版，请稍候')
            return { skipped: true, changed: false }
        }
        const built = validateAndBuild(payload)
        const allRules = global.GwRules.getRules()
        const activeRules = allRules.filter(function (rule) { return rule.enabled !== false })
        const rawTitle = global.GwRules.getRawRule('title') || allRules.find(function (rule) { return rule.id === 'title' })
        const fontRules = activeRules.slice()
        if (rawTitle && fontRules.indexOf(rawTitle) < 0) fontRules.push(rawTitle)
        if (!global.GwRules.checkMissingFonts(fontRules)) return { skipped: true, changed: false }
        const doc = api.getDocument()
        const settings = built.settings
        const autoToc = settings.compile && settings.compile.autoToc === true
        if (autoToc && hasNonControlledToc(doc, built.tocRanges)) {
            if (!confirm('篇首存在非受控目录，自动生成新目录可能与现有目录重复。\n确定继续吗？')) {
                return { cancelled: true, changed: false }
            }
        }
        const app = api.getApp()
        let screenUpdating = true
        try { screenUpdating = app.ScreenUpdating } catch (e) { }
        try { app.ScreenUpdating = false } catch (e) { }
        running = true
        const tracker = { changed: false }
        let outcome = null
        try {
            await api.withUndoAsync('汇编排版', async function () {
                const beforeSetup = pageSetupSignature(doc)
                api.applyPageSetup({ undo: false })
                if (pageSetupSignature(doc) !== beforeSetup) markChanged(tracker)
                outcome = await executeCompileInside(doc, {
                    boundaries: built.boundaries,
                    skipIndexes: built.skipIndexes,
                    tocRanges: built.tocRanges,
                    autoToc: autoToc,
                    settings: settings,
                    rules: allRules,
                    shouldCancel: typeof payload.shouldCancel === 'function' ? payload.shouldCancel : null
                }, tracker)
            })
            if (outcome && (outcome.cancelled || outcome.aborted)) {
                if (tracker.changed) {
                    try { doc.Undo(1) } catch (e) { }
                }
                return {
                    cancelled: !!outcome.cancelled,
                    aborted: !!outcome.aborted,
                    changed: false,
                    warning: (outcome.warnings || []).join('；')
                }
            }
            const formatResult = (outcome && outcome.formatResult) || {}
            const warningList = ((outcome && outcome.warnings) || []).slice()
            const result = {
                summary: formatResult.summary || '',
                counts: formatResult.counts || null,
                elapsed: formatResult.elapsed || 0,
                total: formatResult.total || built.meta.length,
                changed: tracker.changed,
                warning: warningList.join('；')
            }
            return result
        } catch (e) {
            if (tracker.changed) {
                try { doc.Undo(1) } catch (undoErr) { }
            }
            throw e
        } finally {
            running = false
            try { app.ScreenUpdating = screenUpdating } catch (e) { }
        }
    }

    function normalizeFileList(files) {
        const result = []
        const seen = Object.create(null)
        for (let i = 0; i < files.length; i++) {
            const path = String(files[i] || '').trim()
            if (!path) continue
            const key = normalizePath(path)
            if (seen[key]) continue
            seen[key] = true
            result.push(path)
        }
        return result
    }

    function pickFiles() {
        if (global.GwInsert && typeof global.GwInsert.pickWordFiles === 'function') {
            return global.GwInsert.pickWordFiles({ preserveOrder: true })
        }
        try {
            const dialog = api.getApp().FileDialog(3)
            dialog.Title = '选择 Word 文件'
            dialog.AllowMultiSelect = true
            dialog.Filters.Clear()
            dialog.Filters.Add('Word 文件', '*.docx;*.doc')
            if (dialog.Show() === 0) return []
            const items = dialog.SelectedItems
            const files = []
            for (let i = 1; i <= items.Count; i++) files.push(items.Item(i))
            return files
        } catch (e) {
            const path = prompt('请输入文件完整路径：', '') || ''
            return path ? [path] : []
        }
    }

    function findOpenDocument(app, path) {
        const key = normalizePath(path)
        try {
            const docs = app.Documents
            for (let i = 1; i <= docs.Count; i++) {
                const doc = docs.Item(i)
                let full = ''
                try { full = doc.FullName || '' } catch (e) { full = '' }
                if (full && normalizePath(full) === key) return { doc: doc, owned: false }
            }
        } catch (e) { }
        return null
    }

    function readFirstTitleFromDoc(doc) {
        const paragraphs = doc.Paragraphs
        const total = Number(paragraphs.Count) || 0
        for (let i = 1; i <= total; i++) {
            const paragraph = paragraphs.Item(i)
            if (!paragraph) continue
            let inTable = false
            try { inTable = !!paragraph.Range.Information(api.ENUM.informationInTable) } catch (e) { }
            if (inTable) continue
            let raw = ''
            try { raw = String(paragraph.Range.Text || '') } catch (e) { raw = '' }
            const text = raw.replace(/[\r\u0007\f]/g, '').trim()
            if (!text) continue
            // WPS 纯图片段落的占位文本是“/”，不能当作标题
            if (!text.replace(/\/+/g, '').trim()) continue
            return text.replace(/\s+/g, ' ').slice(0, 160)
        }
        return ''
    }

    function fileSignature(app, path) {
        try {
            const fs = app && app.FileSystem
            if (!fs || typeof fs.stat !== 'function') return ''
            const stat = fs.stat(path)
            if (!stat) return ''
            const size = stat.size !== undefined ? stat.size : (stat.Size !== undefined ? stat.Size : '')
            let mtime = stat.mtimeMs !== undefined ? stat.mtimeMs : (stat.MtimeMs !== undefined ? stat.MtimeMs : '')
            if (mtime === '' && stat.mtime !== undefined) {
                const parsed = new Date(stat.mtime).getTime()
                mtime = Number.isFinite(parsed) ? parsed : String(stat.mtime)
            }
            if (size === '' && mtime === '') return ''
            return String(size) + '|' + String(mtime)
        } catch (e) { return '' }
    }

    function readFileBytes(app, path) {
        const fs = app && app.FileSystem
        if (!fs) throw new Error('无法访问本地文件')
        if (typeof fs.ReadFileAsArrayBuffer === 'function') {
            try {
                const buffer = fs.ReadFileAsArrayBuffer(path)
                if (buffer) return buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer)
            } catch (e) { }
        }
        let binary = ''
        if (typeof fs.readAsBinaryString === 'function') {
            binary = fs.readAsBinaryString(path) || ''
        } else if (typeof fs.ReadFile === 'function') {
            binary = fs.ReadFile(path) || ''
        }
        if (!binary) throw new Error('文件为空或无法读取')
        const bytes = new Uint8Array(binary.length)
        for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i) & 0xff
        return bytes
    }

    function readDocxTitle(app, path) {
        return Promise.resolve().then(function () {
            const JSZip = global.JSZip
            if (!JSZip || typeof JSZip.loadAsync !== 'function') throw new Error('缺少 docx 解析组件')
            const bytes = readFileBytes(app, path)
            return JSZip.loadAsync(bytes).catch(function () {
                throw new Error('无法解析 Word 文件（可能已加密或损坏）')
            })
        }).then(function (zip) {
            const file = zip.file('word/document.xml')
            if (!file) throw new Error('不是有效的 .docx 文件')
            return file.async('string')
        }).then(function (xml) {
            const core = global.GwCompileCore
            if (!core || typeof core.extractDocxTitle !== 'function') throw new Error('缺少标题解析器')
            const title = core.extractDocxTitle(xml)
            if (!title) throw new Error('空文档或无可读取标题')
            return title
        })
    }

    function readFileTitles(files, options) {
        const list = normalizeFileList(files || [])
        const opts = options || {}
        const shouldCancel = typeof opts.shouldCancel === 'function' ? opts.shouldCancel : null
        const onProgress = typeof opts.onProgress === 'function' ? opts.onProgress : null
        const result = []
        const app = api.getApp()
        let index = 0
        function next() {
            if (index >= list.length) return Promise.resolve(result)
            if (shouldCancel && shouldCancel()) return Promise.resolve(result)
            const path = list[index]
            const current = index
            index++
            if (onProgress) { try { onProgress(current + 1, list.length, path) } catch (e) { } }
            const cacheKey = normalizePath(path)
            const finish = function (entry) {
                result.push(entry)
                return new Promise(function (resolve) { setTimeout(resolve, 0) }).then(next)
            }
            const existing = findOpenDocument(app, path)
            if (existing) {
                try {
                    const title = readFirstTitleFromDoc(existing.doc)
                    if (!title) throw new Error('空文档或无可读取标题')
                    return finish({ path: path, text: title, error: '' })
                } catch (e) {
                    delete titleCache[cacheKey]
                    return finish({ path: path, text: '', error: (e && e.message) || '读取失败' })
                }
            }
            const sig = fileSignature(app, path)
            const cached = sig ? titleCache[cacheKey] : null
            if (cached && cached.sig === sig) {
                return finish({ path: path, text: cached.text, error: '' })
            }
            if (!/\.docx$/i.test(path)) {
                delete titleCache[cacheKey]
                return finish({ path: path, text: '', error: '旧版 .doc 未打开，无法读取标题（可先在 WPS 中打开该文件）' })
            }
            return readDocxTitle(app, path).then(function (title) {
                if (sig) titleCache[cacheKey] = { sig: sig, text: title }
                return finish({ path: path, text: title, error: '' })
            }).catch(function (e) {
                delete titleCache[cacheKey]
                return finish({ path: path, text: '', error: (e && e.message) || '读取失败' })
            })
        }
        return next()
    }

    function paragraphHasContent(raw) {
        return String(raw || '').replace(/[\r\u0007\f\s]/g, '').length > 0
    }

    function firstNonEmptyAfter(doc, startIndex) {
        const paragraphs = doc.Paragraphs
        const total = Number(paragraphs.Count) || 0
        for (let i = Math.max(1, startIndex); i <= total; i++) {
            const paragraph = paragraphs.Item(i)
            if (!paragraph) continue
            let inTable = false
            try { inTable = !!paragraph.Range.Information(api.ENUM.informationInTable) } catch (e) { }
            if (inTable) continue
            let raw = ''
            try { raw = String(paragraph.Range.Text || '') } catch (e) { raw = '' }
            const text = raw.replace(/[\r\u0007\f]/g, '').trim()
            if (!text) continue
            // 跳过纯图片段落（占位文本为“/”）
            if (!text.replace(/\/+/g, '').trim()) continue
            return i
        }
        return 0
    }

    function removableTrailingBlank(paragraph) {
        if (!paragraph || !paragraph.Range) return false
        const range = paragraph.Range
        const countFns = [
            function () { return Number(range.InlineShapes.Count) || 0 },
            function () { return Number(range.ShapeRange.Count) || 0 },
            function () { return Number(range.Fields.Count) || 0 },
            function () { return Number(range.Hyperlinks.Count) || 0 },
            function () { return Number(range.Bookmarks.Count) || 0 }
        ]
        for (let i = 0; i < countFns.length; i++) {
            try {
                if (countFns[i]() > 0) return false
            } catch (e) { }
        }
        let raw = ''
        try { raw = String(range.Text || '') } catch (e) { return false }
        // 分节符、手动分页/换行或表格内的段落不能当尾部空段删除
        if (/[\f\v]/.test(raw)) return false
        if (raw.replace(/[\s\r\u0007\u3000]/g, '')) return false
        try { if (range.Information(api.ENUM.informationInTable)) return false } catch (e) { }
        return true
    }

    function trimTrailingBlankParagraphs(doc) {
        let removed = 0
        for (let guard = 0; guard < 20; guard++) {
            const total = Number(doc.Paragraphs.Count) || 0
            if (total <= 1) break
            let last = null
            try { last = doc.Paragraphs.Item(total) } catch (e) { break }
            if (!removableTrailingBlank(last)) break
            try { last.Range.Delete() } catch (e) { break }
            const after = Number(doc.Paragraphs.Count) || 0
            if (after >= total) break
            removed++
        }
        return removed
    }

    function insertFileAtEnd(doc, file, hasContentBefore) {
        const paragraphs = doc.Paragraphs
        const beforeCount = Number(paragraphs.Count) || 0
        let beforeText = ''
        try { beforeText = String(doc.Content.Text || '') } catch (e) { beforeText = '' }
        let preInsertCount = beforeCount
        let baselineText = beforeText
        let baselineCount = beforeCount
        let preparedChanged = false
        if (hasContentBefore || beforeCount > 0 && paragraphHasContent(beforeText)) {
            let lastParagraph = null
            try { lastParagraph = paragraphs.Item(beforeCount) } catch (e) { lastParagraph = null }
            if (!removableTrailingBlank(lastParagraph)) {
                try {
                    paragraphs.Item(beforeCount).Range.InsertParagraphAfter()
                    preparedChanged = true
                    preInsertCount = Number(paragraphs.Count) || beforeCount
                    baselineCount = preInsertCount
                    try { baselineText = String(doc.Content.Text || '') } catch (e) { baselineText = beforeText }
                } catch (e) { preInsertCount = beforeCount; baselineCount = beforeCount }
            }
        }
        const endPos = Math.max(1, Number(doc.Content.End) - 1)
        const target = doc.Range(endPos, endPos)
        let error = ''
        try {
            target.InsertFile(file, undefined, false, false, false)
        } catch (e) {
            error = (e && e.message) || String(e)
        }
        const afterCount = Number(paragraphs.Count) || 0
        let afterText = ''
        try { afterText = String(doc.Content.Text || '') } catch (e) { }
        const fileChanged = afterCount !== baselineCount || afterText !== baselineText
        if (!fileChanged) {
            return {
                ok: false,
                error: error || '未插入任何内容',
                boundaryIndex: 0,
                partial: false,
                fileChanged: false,
                changed: preparedChanged
            }
        }
        let boundaryIndex = firstNonEmptyAfter(doc, preInsertCount)
        if (!boundaryIndex) {
            boundaryIndex = 0
            if (!error) error = '未找到文件大标题'
        }
        return {
            ok: !error && boundaryIndex > 0,
            error: error,
            boundaryIndex: boundaryIndex,
            partial: !!error,
            fileChanged: true,
            changed: true
        }
    }

    async function mergeAndFormat(files, options) {
        if (running) {
            api.notify('正在汇编排版，请稍候')
            return { skipped: true, changed: false }
        }
        if (global.GwRules.isFormatRunning()) {
            api.notify('正在排版，请稍候')
            return { skipped: true, changed: false }
        }
        const opts = options || {}
        const list = normalizeFileList(files || [])
        if (!list.length) {
            api.notify('请先选择要合并的 Word 文件')
            return { skipped: true, changed: false }
        }
        const allRules = global.GwRules.getRules()
        const activeRules = allRules.filter(function (rule) { return rule.enabled !== false })
        const rawTitle = global.GwRules.getRawRule('title') ||
            allRules.find(function (rule) { return rule.matchType === 'firstParagraph' })
        const fontRules = activeRules.slice()
        if (rawTitle && fontRules.indexOf(rawTitle) < 0) fontRules.push(rawTitle)
        if (!global.GwRules.checkMissingFonts(fontRules)) return { skipped: true, changed: false }

        const settings = global.GwSettings.get()
        const appendToCurrent = !settings.compile || settings.compile.appendToCurrent !== false
        const autoToc = settings.compile && settings.compile.autoToc === true
        const app = api.getApp()
        const originalDoc = api.getDocument()
        let previousActive = null
        try { previousActive = app.ActiveDocument } catch (e) { }
        let hasContentBefore = false
        if (appendToCurrent) {
            try { hasContentBefore = paragraphHasContent(originalDoc.Content.Text) || originalDoc.Paragraphs.Count > 1 } catch (e) { }
        }
        let existingScan = null
        if (appendToCurrent && hasContentBefore) {
            existingScan = internalScan(originalDoc)
            if (autoToc && hasNonControlledToc(originalDoc, existingScan.analysis.tocRanges)) {
                if (!confirm('篇首存在非受控目录，自动生成新目录可能与现有目录重复。\n确定继续吗？')) {
                    return { cancelled: true, changed: false }
                }
            }
        }
        const shouldCancel = typeof opts.shouldCancel === 'function' ? opts.shouldCancel : null
        const onProgress = typeof opts.onProgress === 'function' ? opts.onProgress : null
        const tracker = { changed: false }
        let screenUpdating = true
        try { screenUpdating = app.ScreenUpdating } catch (e) { }
        try { app.ScreenUpdating = false } catch (e) { }
        running = true
        let newDoc = null
        let targetDoc = originalDoc
        let cancelledByUser = false
        let outcome = null
        const inserted = []
        const failed = []
        let currentFileIndex = 0
        try {
            await api.withUndoAsync('汇编排版', async function () {
                if (!appendToCurrent) {
                    newDoc = app.Documents.Add()
                    targetDoc = newDoc
                    try { newDoc.Activate() } catch (e) { }
                    markChanged(tracker)
                } else {
                    targetDoc = originalDoc
                }
                const boundaries = []
                const skipIndexes = []
                let tocRanges = []
                const inputTitles = Array.isArray(opts.currentTitles) && opts.currentTitles.length ? opts.currentTitles : null
                if (appendToCurrent && hasContentBefore && existingScan) {
                    const existingTitles = inputTitles || existingScan.analysis.titles || []
                    const metaByIndex = new Map()
                    existingScan.collected.meta.forEach(function (item) { metaByIndex.set(item.index, item) })
                    existingTitles.forEach(function (item) {
                        const idx = Number(item.wpsIndex !== undefined ? item.wpsIndex : item.index)
                        const meta = metaByIndex.get(idx)
                        if (!meta) throw new Error('文档已变动，请刷新标题列表')
                        if (item.text !== undefined && String(meta.text || '').trim() !== String(item.text || '').trim()) {
                            throw new Error('文档已变动，请刷新标题列表')
                        }
                        if (item.enabled === false) skipIndexes.push(idx)
                        else boundaries.push(idx)
                    })
                    const firstBoundary = boundaries.length ? Math.min.apply(null, boundaries) : 0
                    tocRanges = controlledToc(existingScan.collected.tocCandidates, firstBoundary)
                }
                let hasAny = appendToCurrent ? hasContentBefore : false
                for (let i = 0; i < list.length; i++) {
                    currentFileIndex = i + 1
                    if (shouldCancel && shouldCancel()) {
                        cancelledByUser = true
                        break
                    }
                    if (onProgress) {
                        try { onProgress(i + 1, list.length, list[i]) } catch (e) { }
                    }
                    const insertedResult = insertFileAtEnd(targetDoc, list[i], hasAny)
                    if (insertedResult.changed) markChanged(tracker)
                    if (insertedResult.fileChanged) {
                        hasAny = true
                        if (insertedResult.boundaryIndex) boundaries.push(insertedResult.boundaryIndex)
                    }
                    if (insertedResult.ok) inserted.push({ path: list[i], partial: false })
                    else {
                        failed.push({ path: list[i], error: insertedResult.error || '插入失败', partial: insertedResult.partial })
                        if (insertedResult.fileChanged && insertedResult.partial) inserted.push({ path: list[i], partial: true })
                    }
                    await new Promise(function (resolve) { setTimeout(resolve, 0) })
                }
                if (cancelledByUser) {
                    outcome = { cancelled: true, warnings: [] }
                    return
                }
                if (!inserted.length) {
                    throw new Error('没有可用文件被合并' + (failed.length ? '：' + failed.map(function (f) { return f.path }).join('、') : ''))
                }
                // InsertFile 会在文末留下空段，合并完成后清掉，避免末尾空段单独占一页
                if (trimTrailingBlankParagraphs(targetDoc) > 0) markChanged(tracker)
                const beforeSetup = pageSetupSignature(targetDoc)
                api.applyPageSetup({ undo: false })
                if (pageSetupSignature(targetDoc) !== beforeSetup) markChanged(tracker)

                boundaries.sort(function (a, b) { return a - b })
                // 合并后重新定位受控目录（例如追加文档自带目录或当前文档原有目录）
                if (autoToc) {
                    const postScan = internalScan(targetDoc)
                    const firstBoundary = boundaries.length ? boundaries[0] : 0
                    const postToc = controlledToc(postScan.collected.tocCandidates, firstBoundary)
                    if (postToc.length) {
                        const merged = tocRanges.concat(postToc)
                        const uniq = []
                        const seen = Object.create(null)
                        merged.forEach(function (r) {
                            const key = r.start + ':' + r.end
                            if (!seen[key]) { seen[key] = true; uniq.push(r) }
                        })
                        tocRanges = uniq.sort(function (a, b) { return a.start - b.start }).slice(0, 1)
                    }
                }
                const compileOutcome = await executeCompileInside(targetDoc, {
                    boundaries: boundaries,
                    skipIndexes: skipIndexes,
                    tocRanges: tocRanges,
                    autoToc: autoToc,
                    settings: settings,
                    rules: allRules,
                    shouldCancel: shouldCancel,
                    onProgress: function (done, total, text) {
                        if (!onProgress) return
                        try { onProgress(currentFileIndex, list.length, text || ('正在排版合并文档 ' + done + '/' + total)) } catch (e) { }
                    }
                }, tracker)
                outcome = compileOutcome
                if (compileOutcome.cancelled || compileOutcome.aborted) cancelledByUser = compileOutcome.cancelled
            })
            if (cancelledByUser || !outcome || outcome.cancelled || outcome.aborted) {
                if (tracker.changed) {
                    try { targetDoc.Undo(1) } catch (e) { }
                }
                if (newDoc) {
                    try { newDoc.Close(0) } catch (e) { }
                    if (previousActive) {
                        try { previousActive.Activate() } catch (e) { }
                    }
                }
                const aborted = !!(outcome && outcome.aborted) && !cancelledByUser
                return {
                    cancelled: !aborted,
                    aborted: aborted,
                    changed: false,
                    warning: ((outcome && outcome.warnings) || []).join('；')
                }
            }
            const formatResult = outcome.formatResult || {}
            const warnings = (outcome.warnings || []).slice()
            if (failed.length) {
                warnings.push('失败 ' + failed.length + ' 个：' + failed.map(function (item) {
                    return item.path.split(/[\\/]/).pop() + (item.partial ? '（部分插入）' : '')
                }).join('、'))
            }
            const result = {
                merged: inserted.length,
                failed: failed,
                summary: formatResult.summary || '',
                counts: formatResult.counts || null,
                elapsed: formatResult.elapsed || 0,
                total: formatResult.total || 0,
                changed: tracker.changed,
                warning: warnings.join('；'),
                document: targetDoc
            }
            return result
        } catch (e) {
            if (tracker.changed) {
                try { targetDoc.Undo(1) } catch (undoErr) { }
            }
            if (newDoc) {
                try { newDoc.Close(0) } catch (e2) { }
                if (previousActive) {
                    try { previousActive.Activate() } catch (e3) { }
                }
            }
            throw e
        } finally {
            running = false
            try { app.ScreenUpdating = screenUpdating } catch (e) { }
        }
    }

    function markParagraphAsTitle(wpsIndex, expectedText) {
        if (running) {
            api.notify('正在汇编排版，请稍候')
            return { skipped: true }
        }
        if (formattingBusy()) {
            api.notify('正在排版，请稍候')
            return { skipped: true }
        }
        const doc = api.getDocument()
        const scanned = internalScan(doc)
        const index = Number(wpsIndex)
        const meta = scanned.collected.meta.find(function (item) { return item.index === index })
        if (!meta) throw new Error('文档已变动，请刷新标题列表')
        if (expectedText !== undefined && String(meta.text || '').trim() !== String(expectedText || '').trim()) {
            throw new Error('文档已变动，请刷新标题列表')
        }
        if (meta.inTable || meta.inTextBox || meta.image || !String(meta.text || '').trim()) {
            throw new Error('该段落不能设为文件大标题')
        }
        if ((scanned.analysis.tocRanges || []).some(function (range) { return index >= range.start && index <= range.end })) {
            throw new Error('目录区段落不能设为文件大标题')
        }
        const titleRule = global.GwRules.getRawRule('title') ||
            scanned.rules.find(function (rule) { return rule.id === 'title' })
        if (!titleRule) throw new Error('缺少文件标题规则')
        if (!global.GwRules.checkMissingFonts([titleRule])) return { skipped: true }
        api.withUndo('设为文件大标题', function () {
            const paragraph = doc.Paragraphs.Item(index)
            try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
            global.GwRules.applyRule(titleRule, paragraph)
            try { paragraph.OutlineLevel = 1 } catch (e) { }
        })
        return { ok: true }
    }

    function markSelectionAsTitle() {
        if (running) {
            api.notify('正在汇编排版，请稍候')
            return { ok: false, message: '正在汇编排版，请稍候' }
        }
        if (formattingBusy()) {
            api.notify('正在排版，请稍候')
            return { ok: false, message: '正在排版，请稍候' }
        }
        const doc = api.getDocument()
        const selection = api.getSelection()
        let count = 0
        try { count = Number(selection.Paragraphs.Count) || 0 } catch (e) { count = 0 }
        if (count !== 1) {
            api.notify('请只选中一个非空段落后再设为文件大标题')
            return { ok: false, message: '请只选中一个非空段落后再设为文件大标题' }
        }
        const selected = selection.Paragraphs.Item(1)
        let text = ''
        try { text = String(selected.Range.Text || '').replace(/[\r\u0007\f]/g, '').trim() } catch (e) { text = '' }
        if (!text) {
            api.notify('请选中一个非空段落')
            return { ok: false, message: '请选中一个非空段落' }
        }
        const paragraphs = doc.Paragraphs
        const total = Number(paragraphs.Count) || 0
        let index = 0
        let fallback = 0
        const selStart = Number(selection.Start)
        let selectedStart = NaN
        try { selectedStart = Number(selected.Range.Start) } catch (e) { selectedStart = NaN }
        for (let i = 1; i <= total; i++) {
            const p = paragraphs.Item(i)
            if (!p) continue
            try {
                const start = Number(p.Range.Start)
                const end = Number(p.Range.End)
                // 优先按所选段落自身的起始位置匹配，避免光标在下一段段首时误命中上一段
                if (Number.isFinite(selectedStart) && start === selectedStart) { index = i; break }
                if (!fallback && start <= selStart && selStart < end) fallback = i
            } catch (e) { }
        }
        if (!index) index = fallback
        if (!index) {
            api.notify('未定位到所选段落')
            return { ok: false, message: '未定位到所选段落' }
        }
        try {
            const result = markParagraphAsTitle(index, text)
            if (result && result.skipped) return { ok: false, skipped: true, message: '' }
            return { ok: true }
        } catch (e) {
            api.showError(e, '设为文件大标题')
            if (global.GwPlatform && typeof global.GwPlatform.recordFailure === 'function') {
                global.GwPlatform.recordFailure('compile', '设为文件大标题：' + ((e && e.message) || e))
            }
            return { ok: false, message: (e && e.message) || '设置失败' }
        }
    }

    function finishAutoFormatToc(options) {
        const opts = options || {}
        const settings = global.GwSettings.get()
        const doc = api.getDocument()
        const autoToc = settings.compile && settings.compile.autoToc === true
        const tocRanges = Array.isArray(opts.tocRanges) ? opts.tocRanges : []
        if (!autoToc) {
            if (!tocRanges.length) return Promise.resolve({ warning: '', changed: false })
            let changed = false
            try {
                api.withUndo('汇编目录刷新', function () {
                    changed = refreshToc(doc)
                })
            } catch (e) {
                return Promise.resolve({ warning: '目录页码刷新失败：' + ((e && e.message) || String(e)), changed: false })
            }
            return Promise.resolve({ warning: '', changed: changed })
        }
        const rules = global.GwRules.getRules()
        let changed = false
        let removedOld = false
        let warning = ''
        try {
            const beforeScan = internalScan(doc)
            if (!beforeScan.analysis.titles.some(function (item) { return item.enabled !== false })) {
                return Promise.resolve({ warning: '未识别到文件大标题，未生成目录', changed: false })
            }
            if (hasNonControlledToc(doc, tocRanges) && typeof confirm === 'function' &&
                !confirm('篇首存在非受控目录，自动生成新目录可能与现有目录重复。\n确定继续吗？')) {
                return Promise.resolve({ warning: '未自动生成目录', changed: false })
            }
            api.withUndo('汇编目录', function () {
                let ranges = tocRanges.slice()
                if (ranges.length) {
                    const removal = removeControlledToc(doc, ranges[0])
                    if (removal.removed > 0) removedOld = true
                    else warning = '旧目录移除失败'
                }
                if (warning) return
                const scanned = internalScan(doc)
                const titles = scanned.analysis.titles.filter(function (item) { return item.enabled !== false })
                if (!titles.length) throw new Error('未识别到文件大标题')
                const paragraphCount = Number(doc.Paragraphs.Count) || 0
                if (titles[0].index < 1 || titles[0].index > paragraphCount) {
                    throw new Error('找不到第一个文件大标题')
                }
                createTocAt(doc, titles[0].index, settings, rules)
                changed = true
            })
        } catch (e) {
            // 只有确实移除了旧目录才回滚，避免失败时误撤销上一步排版
            if (removedOld) {
                try { doc.Undo(1) } catch (undoErr) { }
            }
            warning = '目录未生成：' + ((e && e.message) || String(e))
            changed = false
        }
        return Promise.resolve({ warning: warning, changed: changed })
    }

    function formattingBusy() {
        return !!(global.GwRules && typeof global.GwRules.isFormatRunning === 'function' &&
            global.GwRules.isFormatRunning())
    }

    function openMerge() {
        if (running) { api.notify('正在汇编排版，请稍候'); return }
        if (formattingBusy()) { api.notify('正在排版，请稍候'); return }
        open('merge')
        const files = pickFiles()
        if (files.length) sendJob({ action: 'setFiles', mode: 'merge', files: files, reset: true })
        else sendJob({ action: 'mode', mode: 'merge', reset: true })
    }

    function openCurrent() {
        if (running) { api.notify('正在汇编排版，请稍候'); return }
        if (formattingBusy()) { api.notify('正在排版，请稍候'); return }
        open('current')
        sendJob({ action: 'mode', mode: 'current', reset: true })
    }

    global.GwCompile = {
        openMerge: openMerge,
        openCurrent: openCurrent,
        open: open,
        pickFiles: pickFiles,
        readFileTitle: function (path) {
            return readFileTitles([path]).then(function (result) { return result[0] || { path: path, text: '', error: '读取失败' } })
        },
        readFileTitles: readFileTitles,
        scanCurrentTitles: scanCurrentTitles,
        markSelectionAsTitle: markSelectionAsTitle,
        markParagraphAsTitle: markParagraphAsTitle,
        mergeAndFormat: mergeAndFormat,
        formatCurrent: formatCurrent,
        trimTrailingBlankParagraphs: trimTrailingBlankParagraphs,
        ensureToc: createTocAt,
        refreshToc: refreshToc,
        finishAutoFormatToc: finishAutoFormatToc,
        sendJob: sendJob,
        readJob: readJob,
        clearJob: clearJob,
        touchDialog: touchDialog,
        closeDialogMark: closeDialogMark,
        isRunning: function () { return running },
        normalizePath: normalizePath
    }
})(window)