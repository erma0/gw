(function (global) {
    const CN_ORDINAL = /^[（(]?[一二三四五六七八九十百零〇两]+[）)、]/
    const GRADE_NUMBER = /^(?:[（(]\s*\d+\s*[）)]|\d+\s*(?:、|[.．](?!\d)))/
    const GRADE_CHINESE = /^[（(]?[一二三四五六七八九十百零〇两]+[）)、]/
    const BUILTIN_HEADING_PATTERNS = {
        1: '^[一二三四五六七八九十百零〇两]+、',
        2: '^[（(][一二三四五六七八九十百零〇两]+[）)]',
        3: '^\\d+(?:[．](?!\\d)|、|\\.(?!\\d))',
        4: '^[（(]\\d+[）)]'
    }

    function trimText(value) {
        return String(value == null ? '' : value).replace(/[\r\u0007]/g, '').trim()
    }

    function normalizeOutline(value) {
        const level = Number(value) || 0
        if (level >= 1 && level <= 9) return level
        return 10
    }

    function compilePattern(pattern) {
        try { return new RegExp(pattern) } catch (e) { return null }
    }

    function matchesPattern(pattern, text) {
        const re = compilePattern(pattern)
        return !!re && re.test(text)
    }

    function isTitleCandidateText(text) {
        if (!text || text.length > 60) return false
        if (CN_ORDINAL.test(text) || GRADE_NUMBER.test(text)) return false
        return !/[。；;，,：:！!？?]$/.test(text)
    }

    function isGradingNumbered(text) {
        return CN_ORDINAL.test(text) || GRADE_NUMBER.test(text)
    }

    function isHeadingForLevel(meta, rules, level) {
        const text = meta.text || ''
        if (!text) return false
        const rule = (rules || []).find(function (item) { return item.id === 'title' + level })
        if (rule && rule.pattern && matchesPattern(rule.pattern, text) &&
            text.replace(compilePattern(rule.pattern) || /$^/, '').length <= 60 &&
            !/[。]/.test(text)) return true
        const builtin = BUILTIN_HEADING_PATTERNS[level]
        if (builtin && matchesPattern(builtin, text) && text.length <= 60 && text.indexOf('。') < 0) return true
        return false
    }

    function matchesAnyHeadingPattern(text, rules) {
        if (!text) return false
        for (let level = 1; level <= 4; level++) {
            if (isHeadingForLevel({ text: text }, rules, level)) return true
        }
        return isGradingNumbered(text)
    }

    function isTitleLike(meta) {
        return Number(meta.alignment) === 1 && Math.abs(Number(meta.firstLineIndent) || 0) < 0.15
    }

    function isCenteredLargeTitle(meta) {
        if (Number(meta.alignment) !== 1) return false
        const size = meta.font && Number(meta.font.size)
        return !!(size && size >= 18)
    }

    function isAfterPageBreak(metaList, index) {
        const current = metaList[index]
        if (!current) return false
        if (current.pageBreakBefore) return true
        for (let i = index - 1; i >= 0; i--) {
            const prev = metaList[i]
            if (!prev) continue
            const text = trimText(prev.text)
            const pureImage = !!prev.image && !text.replace(/\/+/g, '').trim()
            if ((!text && !prev.image) || pureImage) {
                if (prev.pageBreak || prev.pageBreakBefore) return true
                continue
            }
            return !!prev.pageBreak
        }
        return false
    }

    function isFirstNonEmpty(metaList, index) {
        for (let i = 0; i < index; i++) {
            if (trimText(metaList[i].text).replace(/\/+/g, '').trim()) return false
        }
        return true
    }

    function isCaptionParagraph(meta, metaList, index) {
        if (!meta || !meta.text) return false
        let prev = index - 1
        while (prev >= 0 && !trimText(metaList[prev].text) && !metaList[prev].image) prev--
        if (prev < 0 || !metaList[prev].image || metaList[prev].inTable || metaList[prev].inTextBox) return false
        return global.GwRules && global.GwRules.isCaptionCandidate &&
            global.GwRules.isCaptionCandidate(meta.text)
    }

    function inRanges(index, ranges) {
        for (let i = 0; i < ranges.length; i++) {
            const range = ranges[i]
            if (range && index >= range.start && index <= range.end) return true
        }
        return false
    }

    function resolveRuleFont(rule, settings) {
        if (!rule) return null
        if (rule.font && rule.font.name) return rule.font
        const role = rule.fontRole || (rule.id === 'title' ? 'title' : 'body')
        const fonts = (settings && settings.fonts) || {}
        return fonts[role] || fonts.body || null
    }

    function ruleFormatMatches(meta, rule, settings) {
        if (!meta || !rule || !rule.paragraph) return false
        const paragraph = rule.paragraph
        if (paragraph.alignment !== undefined && Number(paragraph.alignment) !== Number(meta.alignment)) return false
        if (paragraph.firstLineIndent !== undefined) {
            const expected = Number(paragraph.firstLineIndent)
            const actual = Number(meta.firstLineIndent)
            if (!Number.isFinite(actual) || Math.abs(expected - actual) > 0.2) return false
        }
        const font = resolveRuleFont(rule, settings)
        if (!font || !meta.font) return false
        if ((font.name || '') !== (meta.font.name || '')) return false
        if (font.size !== undefined && Math.abs(Number(font.size) - Number(meta.font.size)) > 0.2) return false
        if (!!font.bold !== !!meta.font.bold) return false
        if (!!font.italic !== !!meta.font.italic) return false
        return true
    }

    function fontSignature(meta) {
        if (!meta || !meta.font) return ''
        const font = meta.font
        if (!font.name && !Number(font.size)) return ''
        return [font.name || '', Number(font.size) || 0, font.bold ? 1 : 0, font.italic ? 1 : 0].join('|')
    }

    function hasCommonCenteredFont(metaList, titles) {
        if (!titles || titles.length < 2) return false
        let signature = ''
        for (let i = 0; i < titles.length; i++) {
            const meta = metaList[titles[i].metaIndex]
            if (!meta) return false
            if (Number(meta.alignment) !== 1 || Math.abs(Number(meta.firstLineIndent) || 0) >= 0.15) return false
            const sig = fontSignature(meta)
            if (!sig) return false
            if (!signature) signature = sig
            else if (signature !== sig) return false
        }
        return !!signature
    }

    function computeContexts(metaList, tocCandidates, rules) {
        const makeTracker = function () {
            return global.GwRules && global.GwRules.createAttachmentTracker
                ? global.GwRules.createAttachmentTracker() : null
        }
        let tracker = makeTracker()
        const contexts = new Array(metaList.length).fill(null)
        let afterImage = false
        for (let i = 0; i < metaList.length; i++) {
            const meta = metaList[i]
            if (!meta) continue
            if (meta.inTable || meta.inTextBox || meta.image || inRanges(meta.index, tocCandidates)) {
                contexts[i] = null
                if (meta.image && !meta.inTable && !meta.inTextBox) afterImage = true
                else if (meta.inTable || meta.inTextBox || trimText(meta.text)) afterImage = false
                continue
            }
            const text = trimText(meta.text)
            // 文件大标题（新稿一级大纲，或旧稿分页后居中大标题）处重置附件/图片上下文，避免跨篇串联
            const boundaryHint = (normalizeOutline(meta.outlineLevel) === 1 && !isLegacyHeadingMeta(meta, rules)) ||
                (text && isAfterPageBreak(metaList, i) && isTitleLike(meta) && isCenteredLargeTitle(meta))
            if (boundaryHint) {
                // 文件大标题本身只作为新篇起点，不参与附件/图注上下文判断
                tracker = makeTracker()
                afterImage = false
                contexts[i] = null
                meta.afterImage = false
                continue
            }
            if (!text) {
                contexts[i] = tracker ? tracker.observe(text) : null
                continue
            }
            contexts[i] = tracker ? tracker.observe(text) : null
            meta.afterImage = afterImage
            if (meta.image) afterImage = true
            else afterImage = false
        }
        return contexts
    }

    function baseExcluded(meta, contexts, index, tocCandidates) {
        if (!meta) return true
        if (meta.inTable || meta.inTextBox || meta.image) return true
        if (inRanges(meta.index, tocCandidates)) return true
        if (contexts[index]) return true
        return false
    }

    function candidateMetas(metaList, contexts, tocCandidates) {
        const result = []
        for (let i = 0; i < metaList.length; i++) {
            const meta = metaList[i]
            if (baseExcluded(meta, contexts, i, tocCandidates)) continue
            const text = trimText(meta.text)
            if (!text) continue
            if (isCaptionParagraph(meta, metaList, i)) continue
            const afterBreak = isAfterPageBreak(metaList, i) || isFirstNonEmpty(metaList, i)
            const largeCenter = isCenteredLargeTitle(meta)
            if (afterBreak || largeCenter) result.push({ meta: meta, index: i })
        }
        return result
    }

    function detectLegacyCompiled(metaList, rules) {
        let centeredCount = 0
        for (let i = 0; i < metaList.length; i++) {
            const meta = metaList[i]
            if (!meta || trimText(meta.text) === '') continue
            if (normalizeOutline(meta.outlineLevel) === 1) continue
            if (isCenteredLargeTitle(meta) && (meta.pageBreakBefore || isAfterPageBreak(metaList, i))) {
                centeredCount++
            }
        }
        if (centeredCount < 2) return false
        for (let i = 0; i < metaList.length; i++) {
            const meta = metaList[i]
            if (!meta) continue
            const outline = normalizeOutline(meta.outlineLevel)
            if (outline < 1 || outline > 4) continue
            if (isHeadingForLevel(meta, rules, outline)) return true
        }
        return false
    }

    function isLegacyHeadingMeta(meta, rules) {
        if (!meta) return false
        const outline = normalizeOutline(meta.outlineLevel)
        // 旧版只把一至四级标题映射到大纲 1–4；新映射分级标题为 2–5，不能误判为旧稿
        if (outline !== 1) return false
        return matchesAnyHeadingPattern(meta.text || '', rules) && !isTitleLike(meta)
    }

    function collectOutlineOneTitles(metaList, contexts, tocCandidates, rules) {
        const titles = []
        for (let i = 0; i < metaList.length; i++) {
            const meta = metaList[i]
            if (!meta) continue
            const text = trimText(meta.text)
            if (!text || baseExcluded(meta, contexts, i, tocCandidates)) continue
            if (normalizeOutline(meta.outlineLevel) !== 1) continue
            if (isLegacyHeadingMeta(meta, rules)) continue
            titles.push({
                index: meta.index,
                text: text,
                source: 'outline',
                legacy: false,
                enabled: true,
                outlineLevel: 1,
                metaIndex: i
            })
        }
        return titles
    }

    function controlledTocRanges(tocCandidates, titles) {
        const enabledTitles = (titles || []).filter(function (item) { return item.enabled !== false })
        const firstBoundary = enabledTitles.length ? enabledTitles[0].index : 0
        return (tocCandidates || []).filter(function (range) {
            if (!range) return false
            if (firstBoundary) return range.start < firstBoundary
            return range.start <= 6
        }).slice(0, 1)
    }

    function analyze(metaList, options) {
        const opts = options || {}
        const rules = opts.rules || []
        const settings = opts.settings || {}
        const tocCandidates = Array.isArray(opts.tocCandidates) ? opts.tocCandidates : []
        const contexts = computeContexts(metaList, tocCandidates, rules)
        const titles = []
        const titleIndexSet = new Set()
        let mainCount = 0

        for (let i = 0; i < metaList.length; i++) {
            const meta = metaList[i]
            if (!meta) continue
            const text = trimText(meta.text)
            if (!text || baseExcluded(meta, contexts, i, tocCandidates)) continue
            const outline = normalizeOutline(meta.outlineLevel)
            if (isLegacyHeadingMeta(meta, rules)) {
                titles.push({
                    index: meta.index,
                    text: text,
                    source: 'legacy',
                    legacy: true,
                    enabled: false,
                    outlineLevel: outline,
                    metaIndex: i
                })
                titleIndexSet.add(meta.index)
                continue
            }
            if (outline !== 1) continue
            titles.push({
                index: meta.index,
                text: text,
                source: 'outline',
                legacy: false,
                enabled: true,
                outlineLevel: outline,
                metaIndex: i
            })
            titleIndexSet.add(meta.index)
            mainCount++
        }

        if (mainCount === 0) {
            const candidates = candidateMetas(metaList, contexts, tocCandidates)
            for (let i = 0; i < candidates.length; i++) {
                const item = candidates[i]
                const meta = item.meta
                if (titleIndexSet.has(meta.index)) continue
                const text = trimText(meta.text)
                if (!isTitleCandidateText(text) || isGradingNumbered(text)) continue
                if (matchesAnyHeadingPattern(text, rules)) continue
                titles.push({
                    index: meta.index,
                    text: text,
                    source: 'auto',
                    legacy: false,
                    enabled: true,
                    outlineLevel: normalizeOutline(meta.outlineLevel),
                    metaIndex: item.index
                })
                titleIndexSet.add(meta.index)
            }
        }

        titles.sort(function (a, b) { return a.index - b.index })
        const controlledToc = controlledTocRanges(tocCandidates, titles)

        const suspects = []
        const suspectSeen = new Set()
        const allCandidates = candidateMetas(metaList, contexts, tocCandidates)
        for (let i = 0; i < allCandidates.length; i++) {
            const item = allCandidates[i]
            const meta = item.meta
            if (titleIndexSet.has(meta.index) || suspectSeen.has(meta.index)) continue
            const text = trimText(meta.text)
            if (!isTitleCandidateText(text)) continue
            if (isGradingNumbered(text) || matchesAnyHeadingPattern(text, rules)) continue
            suspects.push({
                index: meta.index,
                text: text,
                metaIndex: item.index
            })
            suspectSeen.add(meta.index)
        }

        return {
            titles: titles,
            suspects: suspects,
            tocRanges: controlledToc,
            hasLegacy: titles.some(function (item) { return item.legacy }),
            legacyMode: detectLegacyCompiled(metaList, rules)
        }
    }

    function buildCompileOptions(analysis, settings) {
        const titles = (analysis && analysis.titles) || []
        const boundaries = []
        const skipIndexes = []
        titles.forEach(function (item) {
            if (item.enabled === false) skipIndexes.push(item.index)
            else boundaries.push(item.index)
        })
        boundaries.sort(function (a, b) { return a - b })
        skipIndexes.sort(function (a, b) { return a - b })
        const compile = settings && settings.compile ? settings.compile : {}
        return {
            boundaries: boundaries,
            skipIndexes: skipIndexes,
            autoPageBreak: compile.autoPageBreak === true,
            autoBlankLine: compile.autoBlankLine === true,
            skipFrontMatter: true,
            tocRanges: (analysis && analysis.tocRanges) || [],
            resetAutoNumber: true,
            autoToc: compile.autoToc === true
        }
    }

    function titleMatchesCompileFormat(metaList, titles, rules, settings) {
        if (titles.length < 2) return false
        const titleRule = (rules || []).find(function (rule) { return rule.id === 'title' }) ||
            (rules || []).find(function (rule) { return rule.matchType === 'firstParagraph' })
        if (!titleRule) return false
        let allRule = true
        for (let i = 0; i < titles.length; i++) {
            const meta = metaList[titles[i].metaIndex]
            if (!ruleFormatMatches(meta, titleRule, settings)) {
                allRule = false
                break
            }
        }
        if (allRule) return true
        return hasCommonCenteredFont(metaList, titles)
    }

    function detectFullFormatContext(options) {
        const opts = options || {}
        const rules = opts.rules || []
        const settings = opts.settings || (global.GwSettings ? global.GwSettings.get() : {})
        const xml = opts.xml || global.GwDocXml
        const doc = opts.document
        let metaList = []
        let tocCandidates = []
        if (xml && typeof xml.open === 'function') {
            try {
                const session = xml.open()
                const collected = collectXmlMeta(session, rules, settings)
                metaList = collected.meta
                tocCandidates = collected.tocCandidates
            } catch (e) {
                metaList = []
            }
        }
        if (!metaList.length && doc && global.GwRules && global.GwRules.getParagraphInfo) {
            const collected = collectComMeta(doc, opts.api || global.GwApi, rules, settings)
            metaList = collected.meta
            tocCandidates = collected.tocCandidates
        }
        if (!metaList.length) return { mode: 'normal' }
        const contexts = computeContexts(metaList, tocCandidates, rules)
        if (detectLegacyCompiled(metaList, rules)) {
            const analysis = analyze(metaList, { rules: rules, settings: settings, tocCandidates: tocCandidates })
            return { mode: 'legacy', analysis: analysis }
        }
        // 保护检测不套用标题文本启发式，避免超长标题或冒号结尾标题漏检
        const realTitles = collectOutlineOneTitles(metaList, contexts, tocCandidates, rules)
        if (realTitles.length >= 2 && titleMatchesCompileFormat(metaList, realTitles, rules, settings)) {
            const tocRanges = controlledTocRanges(tocCandidates, realTitles)
            const analysis = {
                titles: realTitles,
                suspects: [],
                tocRanges: tocRanges,
                hasLegacy: false,
                legacyMode: false
            }
            return {
                mode: 'protect',
                analysis: analysis,
                compile: buildCompileOptions(analysis, settings)
            }
        }
        const analysis = analyze(metaList, { rules: rules, settings: settings, tocCandidates: tocCandidates })
        return { mode: 'normal', analysis: analysis }
    }

    function collectXmlMeta(session, rules, settings) {
        const xml = global.GwDocXml
        const list = xml.paragraphs(session, true)
        const stream = xml.paragraphStream(session.documentNode, true)
        const nodeSet = new Set(list)
        const wpsIndex = []
        let wps = 0
        for (let i = 0; i < stream.length; i++) {
            wps++
            if (stream[i] && nodeSet.has(stream[i])) wpsIndex.push(wps)
        }
        const styleInfo = xml.getStyleInfo ? xml.getStyleInfo(session) : null
        const latinFont = settings && settings.general && settings.general.latinFont
        const meta = []
        for (let i = 0; i < list.length; i++) {
            const paragraph = list[i]
            const text = xml.paragraphText(paragraph).replace(/[\r\u0007]/g, '').trim()
            const font = xml.paragraphFontInfo ? xml.paragraphFontInfo(paragraph, latinFont) : null
            meta.push({
                index: wpsIndex[i] || (i + 1),
                text: text,
                outlineLevel: xml.effectiveOutlineLevel(session, paragraph, styleInfo),
                alignment: xml.paragraphAlignment(paragraph),
                firstLineIndent: xml.paragraphFirstLineIndent(paragraph),
                font: font,
                pageBreakBefore: xml.hasPageBreakBefore(paragraph),
                pageBreak: xml.hasPageBreak(paragraph),
                inTable: xml.isInTable(paragraph),
                inTextBox: false,
                image: xml.isImageParagraph(paragraph),
                afterImage: false
            })
        }
        const tocCandidates = xml.findTocCandidates ? xml.findTocCandidates(session) : []
        return { meta: meta, tocCandidates: tocCandidates, session: session }
    }

    function collectComMeta(doc, api, rules, settings) {
        const rulesApi = global.GwRules
        const meta = []
        const paragraphs = doc.Paragraphs
        const total = Number(paragraphs.Count) || 0
        const tocCandidates = []
        let tocList = []
        try {
            for (let t = 1; t <= doc.TablesOfContents.Count; t++) {
                tocList.push(doc.TablesOfContents.Item(t))
            }
        } catch (e) { tocList = [] }
        for (let i = 1; i <= total; i++) {
            const paragraph = paragraphs.Item(i)
            if (!paragraph) continue
            let info = null
            try { info = rulesApi.getParagraphInfo(paragraph) } catch (e) { info = { text: '', listString: '', image: false } }
            let outline = 10
            try {
                const raw = Number(paragraph.OutlineLevel)
                if (raw >= 1 && raw <= 9) outline = raw
            } catch (e) { }
            let alignment = null
            try { alignment = Number(paragraph.Format.Alignment) } catch (e) { }
            let firstLineIndent = 0
            try {
                const chars = Number(paragraph.Format.CharacterUnitFirstLineIndent)
                if (Number.isFinite(chars)) firstLineIndent = chars
                else firstLineIndent = (Number(paragraph.Format.FirstLineIndent) || 0) / 20 / 16
            } catch (e) { }
            let font = null
            try {
                const rangeFont = paragraph.Range.Font
                const size = Number(rangeFont.Size)
                font = {
                    name: rangeFont.NameFarEast || rangeFont.Name || '',
                    size: Number.isFinite(size) ? size : null,
                    bold: rangeFont.Bold === true || rangeFont.Bold === 1,
                    italic: rangeFont.Italic === true || rangeFont.Italic === 1
                }
            } catch (e) { font = null }
            let pageBreakBefore = false
            try {
                const pbb = paragraph.Format.PageBreakBefore
                pageBreakBefore = pbb !== 0 && pbb !== 9999999 && !!pbb
            } catch (e) { }
            let pageBreak = false
            try { pageBreak = String(paragraph.Range.Text || '').indexOf('\f') >= 0 } catch (e) { }
            let inTable = false
            try { inTable = !!paragraph.Range.Information(api.ENUM.informationInTable) } catch (e) { }
            const item = {
                index: i,
                text: trimText(info.text),
                listString: info.listString || '',
                outlineLevel: outline,
                alignment: alignment,
                firstLineIndent: firstLineIndent,
                font: font,
                pageBreakBefore: pageBreakBefore,
                pageBreak: pageBreak,
                inTable: inTable,
                inTextBox: false,
                image: info.image === true,
                afterImage: false
            }
            meta.push(item)
            if (trimText(item.text).replace(/\s+/g, '') === '目录' && tocList.length) {
                let titleRange = null
                try { titleRange = paragraph.Range } catch (e) { }
                if (titleRange) {
                    for (let t = 0; t < tocList.length; t++) {
                        try {
                            const toc = tocList[t]
                            if (Number(toc.Range.Start) < Number(titleRange.Start)) continue
                            if (Number(toc.Range.Start) > Number(titleRange.End) + 500) break
                            let endIndex = i
                            for (let k = i + 1; k <= total; k++) {
                                const p = paragraphs.Item(k)
                                if (!p) continue
                                endIndex = k
                                if (Number(p.Range.End) >= Number(toc.Range.End)) break
                            }
                            tocCandidates.push({ start: i, end: endIndex })
                            break
                        } catch (e) { }
                    }
                }
            }
        }
        return { meta: meta, tocCandidates: tocCandidates }
    }

    function applyTitleEnabled(titles, index, enabled) {
        const list = (titles || []).map(function (item) {
            return Object.assign({}, item, { enabled: item.index === index ? !!enabled : item.enabled })
        })
        return list
    }

    function xmlLocalName(node) {
        if (!node) return ''
        if (node.localName) return node.localName
        const name = String(node.nodeName || '')
        const pos = name.indexOf(':')
        return pos >= 0 ? name.slice(pos + 1) : name
    }

    function paragraphPlainText(paragraph) {
        let text = ''
        function walk(node) {
            const children = node && node.childNodes
            if (!children) return
            for (let i = 0; i < children.length; i++) {
                const child = children[i]
                if (!child || child.nodeType !== 1) continue
                const name = xmlLocalName(child)
                if (name === 'txbxContent' || name === 'pPr' || name === 'rPr') continue
                if (name === 't') {
                    text += child.textContent || ''
                    continue
                }
                if (name === 'tab') {
                    text += ' '
                    continue
                }
                walk(child)
            }
        }
        walk(paragraph)
        return text
    }

    function extractDocxTitle(xml) {
        if (!xml || typeof xml !== 'string') throw new Error('文档 XML 为空')
        const Parser = global.DOMParser || (typeof DOMParser !== 'undefined' ? DOMParser : null)
        if (!Parser) throw new Error('缺少 XML 解析器')
        const doc = new Parser().parseFromString(xml, 'application/xml')
        if (!doc || !doc.documentElement) throw new Error('文档 XML 解析失败')
        const errors = doc.getElementsByTagName ? doc.getElementsByTagName('parsererror') : null
        if (errors && errors.length) throw new Error('文档 XML 格式错误')
        let body = null
        function findBody(node) {
            if (!node || body) return
            if (xmlLocalName(node) === 'body') {
                body = node
                return
            }
            const children = node.childNodes || []
            for (let i = 0; i < children.length && !body; i++) {
                if (children[i] && children[i].nodeType === 1) findBody(children[i])
            }
        }
        findBody(doc.documentElement)
        if (!body) throw new Error('文档 XML 缺少正文')
        let title = ''
        function scan(node) {
            const children = node && node.childNodes
            if (!children || title) return
            for (let i = 0; i < children.length && !title; i++) {
                const child = children[i]
                if (!child || child.nodeType !== 1) continue
                const name = xmlLocalName(child)
                if (name === 'tbl' || name === 'txbxContent') continue
                if (name === 'p') {
                    const text = paragraphPlainText(child).replace(/[\r\u0007\f]/g, '').trim()
                    if (text) title = text.replace(/\s+/g, ' ').slice(0, 160)
                    continue
                }
                scan(child)
            }
        }
        scan(body)
        return title
    }

    global.GwCompileCore = {
        extractDocxTitle: extractDocxTitle,
        isTitleCandidateText: isTitleCandidateText,
        isGradingNumbered: isGradingNumbered,
        isHeadingForLevel: isHeadingForLevel,
        matchesAnyHeadingPattern: matchesAnyHeadingPattern,
        analyze: analyze,
        detectLegacyCompiled: detectLegacyCompiled,
        detectFullFormatContext: detectFullFormatContext,
        titleMatchesCompileFormat: titleMatchesCompileFormat,
        buildCompileOptions: buildCompileOptions,
        collectXmlMeta: collectXmlMeta,
        collectComMeta: collectComMeta,
        applyTitleEnabled: applyTitleEnabled
    }
})(window)