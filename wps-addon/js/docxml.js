(function (global) {
    const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const PKG_NS = 'http://schemas.microsoft.com/office/2006/xmlPackage'
    const MAX_XML_BYTES = 20 * 1024 * 1024

    // 记录一次 apply/transform 内是否真的改动了 DOM，供“零变化跳写回”使用
    let changeDepth = 0
    let changeFlag = false

    function markChange() {
        if (changeDepth > 0) changeFlag = true
    }

    function beginChange() {
        if (changeDepth === 0) changeFlag = false
        changeDepth++
    }

    function endChange() {
        if (changeDepth > 0) changeDepth--
        if (changeDepth === 0) {
            const changed = changeFlag
            changeFlag = false
            return changed
        }
        return false
    }

    function localName(node) {
        if (!node) return ''
        return node.localName || String(node.nodeName || '').replace(/^.*:/, '')
    }

    function elementChildren(node) {
        const list = []
        if (!node) return list
        for (let i = 0; i < node.childNodes.length; i++) {
            if (node.childNodes[i].nodeType === 1) list.push(node.childNodes[i])
        }
        return list
    }

    function directChild(node, name) {
        const children = elementChildren(node)
        for (let i = 0; i < children.length; i++) {
            if (localName(children[i]) === name) return children[i]
        }
        return null
    }

    function descendants(node, name) {
        const list = []
        if (!node || typeof node.getElementsByTagNameNS !== 'function') return list
        const items = node.getElementsByTagNameNS(W_NS, name)
        for (let i = 0; i < items.length; i++) list.push(items[i])
        return list
    }

    function attr(node, name) {
        if (!node) return ''
        try {
            const value = node.getAttributeNS(W_NS, name)
            if (value !== null && value !== undefined) return value
        } catch (e) { }
        try { return node.getAttribute('w:' + name) || '' } catch (e) { return '' }
    }

    function setAttr(node, name, value) {
        if (!node) return false
        const next = String(value)
        if (attr(node, name) === next) return false
        markChange()
        try {
            node.setAttributeNS(W_NS, 'w:' + name, next)
            return true
        } catch (e) {
            try { node.setAttribute('w:' + name, next); return true } catch (err) { }
        }
        return false
    }

    function hasAttr(node, name) {
        if (!node) return false
        try {
            if (typeof node.hasAttributeNS === 'function' && node.hasAttributeNS(W_NS, name)) return true
        } catch (e) { }
        try {
            const value = node.getAttribute('w:' + name)
            return value !== null && value !== undefined && value !== ''
        } catch (e) { return false }
    }

    function removeAttr(node, name) {
        if (!hasAttr(node, name)) return false
        markChange()
        try { node.removeAttributeNS(W_NS, name) } catch (e) { }
        try { node.removeAttribute('w:' + name) } catch (e) { }
        return true
    }

    function create(node, name) {
        markChange()
        const prefix = node && node.prefix ? node.prefix : 'w'
        try {
            return node.ownerDocument.createElementNS(W_NS, prefix + ':' + name)
        } catch (e) {
            return node.ownerDocument.createElement('w:' + name)
        }
    }

    function pPrOrder(name) {
        const order = {
            pStyle: 1, keepNext: 2, keepLines: 3, pageBreakBefore: 4, framePr: 5,
            widowControl: 6, numPr: 7, suppressLineNumbers: 8, pBdr: 9, shd: 10,
            tabs: 11, suppressAutoHyphens: 12, kinsoku: 13, wordWrap: 14,
            overflowPunct: 15, topLinePunct: 16, autoSpaceDE: 17, autoSpaceDN: 18,
            bidi: 19, adjustRightInd: 20, snapToGrid: 21, spacing: 22, ind: 23,
            contextualSpacing: 24, mirrorIndents: 25, suppressOverlap: 26, jc: 27,
            textDirection: 28, textAlignment: 29, textboxTightWrap: 30,
            outlineLvl: 31, divId: 32, cnfStyle: 33, rPr: 34, sectPr: 35,
            pPrChange: 36
        }
        return order[name] || 100
    }

    function upsertChild(parent, name, order) {
        let node = directChild(parent, name)
        if (node) return node
        node = create(parent, name)
        const children = elementChildren(parent)
        for (let i = 0; i < children.length; i++) {
            if (pPrOrder(localName(children[i])) > order) {
                parent.insertBefore(node, children[i])
                return node
            }
        }
        parent.appendChild(node)
        return node
    }

    function ensurePPr(paragraph) {
        let pPr = directChild(paragraph, 'pPr')
        if (pPr) return pPr
        pPr = create(paragraph, 'pPr')
        paragraph.insertBefore(pPr, paragraph.firstChild)
        return pPr
    }

    function ensureRPr(run) {
        let rPr = directChild(run, 'rPr')
        if (rPr) return rPr
        rPr = create(run, 'rPr')
        run.insertBefore(rPr, run.firstChild)
        return rPr
    }

    function isInTable(node) {
        let parent = node.parentNode
        while (parent) {
            if (localName(parent) === 'tbl') return true
            parent = parent.parentNode
        }
        return false
    }

    function isInTextBox(node) {
        let parent = node.parentNode
        while (parent) {
            if (localName(parent) === 'txbxContent') return true
            parent = parent.parentNode
        }
        return false
    }

    function isInRevisionOrField(node) {
        let parent = node.parentNode
        while (parent) {
            const name = localName(parent)
            if (name === 'ins' || name === 'del' || name === 'moveFrom' || name === 'moveTo' ||
                name === 'fldSimple' || name === 'txbxContent') return true
            parent = parent.parentNode
        }
        return false
    }

    function hasNumbering(paragraph) {
        const pPr = directChild(paragraph, 'pPr')
        return !!(pPr && directChild(pPr, 'numPr'))
    }

    function removeNumbering(paragraph) {
        const pPr = directChild(paragraph, 'pPr')
        if (!pPr) return
        const numPr = directChild(pPr, 'numPr')
        if (numPr) {
            pPr.removeChild(numPr)
            markChange()
        }
    }

    function paragraphText(paragraph) {
        let text = ''
        const items = paragraph.getElementsByTagNameNS ? paragraph.getElementsByTagNameNS(W_NS, '*') : []
        for (let i = 0; i < items.length; i++) {
            if (isInTextBox(items[i])) continue
            const name = localName(items[i])
            if (name === 't') text += items[i].textContent || ''
            else if (name === 'tab') text += '\t'
            else if (name === 'br' || name === 'cr') text += '\n'
            else if (name === 'noBreakHyphen') text += '-'
        }
        return text
    }

    function fullText(documentNode) {
        const paragraphs = descendants(documentNode, 'p')
        const lines = []
        for (let i = 0; i < paragraphs.length; i++) {
            if (isInTextBox(paragraphs[i])) continue
            lines.push(paragraphText(paragraphs[i]))
        }
        return lines.join('\n').replace(/\r/g, '\n')
    }

    // XML 文本（段落/换行/单元格标记都归一为 \n）与 COM Range.Text 的口径对齐
    function normalizeText(value) {
        return String(value === null || value === undefined ? '' : value)
            .replace(/\r\a/g, '\n')
            .replace(/\u2011/g, '-')
            .replace(/[\r\v\f\a]/g, '\n')
            .replace(/\n+$/, '')
    }

    function findPackagePart(pkgDoc) {
        if (typeof pkgDoc.getElementsByTagNameNS === 'function') {
            const parts = pkgDoc.getElementsByTagNameNS(PKG_NS, 'part')
            for (let i = 0; i < parts.length; i++) {
                let name = ''
                try { name = parts[i].getAttributeNS(PKG_NS, 'name') || '' } catch (e) { }
                if (!name) {
                    try { name = parts[i].getAttribute('pkg:name') || '' } catch (e) { }
                }
                if (name === '/word/document.xml') return parts[i]
            }
        }
        const all = pkgDoc.getElementsByTagName ? pkgDoc.getElementsByTagName('*') : []
        for (let i = 0; i < all.length; i++) {
            if (localName(all[i]) !== 'part') continue
            let name = ''
            try { name = all[i].getAttribute('pkg:name') || all[i].getAttributeNS(PKG_NS, 'name') || '' } catch (e) { }
            if (name === '/word/document.xml') return all[i]
        }
        return null
    }

    function parseXml(text) {
        if (!text || typeof text !== 'string') throw new Error('文档 XML 为空')
        if (text.length > MAX_XML_BYTES) throw new Error('文档 XML 超过快路径上限')
        const parser = new DOMParser()
        const doc = parser.parseFromString(text, 'application/xml')
        if (!doc || !doc.documentElement) throw new Error('文档 XML 解析失败')
        const errors = doc.getElementsByTagName('parsererror')
        if (errors && errors.length) throw new Error('文档 XML 格式错误')
        return doc
    }

    function open(options) {
        const opts = options || {}
        const api = global.GwApi
        const doc = api.getDocument()
        if (opts.minParagraphs) {
            let count = 0
            try { count = Number(doc.Paragraphs && doc.Paragraphs.Count) || 0 } catch (e) { }
            if (count && count < opts.minParagraphs) return null
        }
        const content = doc.Content
        let raw = ''
        try { raw = content.WordOpenXML } catch (e) { }
        if (!raw) {
            try { raw = doc.WordOpenXML } catch (e) { }
        }
        if (!raw) throw new Error('当前 WPS 版本不支持 WordOpenXML')
        const pkgDoc = parseXml(raw)
        const root = pkgDoc.documentElement
        let documentNode = null
        let packageMode = false
        if (localName(root) === 'document') {
            documentNode = root
        } else {
            const part = findPackagePart(pkgDoc)
            if (!part) throw new Error('未找到 /word/document.xml')
            const xmlData = directChild(part, 'xmlData')
            const children = elementChildren(xmlData)
            documentNode = children[0] || null
            packageMode = true
        }
        if (!documentNode || localName(documentNode) !== 'document') {
            throw new Error('文档 XML 根节点异常')
        }
        return {
            pkgDoc: pkgDoc,
            documentNode: documentNode,
            packageMode: packageMode,
            raw: raw,
            textBefore: fullText(documentNode),
            dirty: false
        }
    }

    function serialize(session) {
        if (!session) throw new Error('文档 XML 会话为空')
        const serializer = new XMLSerializer()
        if (session.packageMode) return serializer.serializeToString(session.pkgDoc)
        return serializer.serializeToString(session.documentNode)
    }

    function paragraphs(session, includeTables) {
        const list = []
        const items = descendants(session.documentNode, 'p')
        for (let i = 0; i < items.length; i++) {
            if (isInTextBox(items[i])) continue
            if (!includeTables && isInTable(items[i])) continue
            list.push(items[i])
        }
        return list
    }

    function textNodes(node) {
        const items = descendants(node, 't')
        const list = []
        for (let i = 0; i < items.length; i++) {
            if (!isInRevisionOrField(items[i])) list.push(items[i])
        }
        return list
    }

    function transformText(session, mapper) {
        if (!session) return { changes: 0, count: 0 }
        const nodes = textNodes(session.documentNode)
        let changes = 0
        let count = 0
        for (let i = 0; i < nodes.length; i++) {
            const oldText = nodes[i].textContent || ''
            const mapped = mapper(oldText)
            if (!mapped || mapped.text === oldText) continue
            nodes[i].textContent = mapped.text
            if (session) session.dirty = true
            changes++
            count += Number(mapped.count) || 0
        }
        return { changes: changes, count: count }
    }

    function hasRiskyMarkup(session, options) {
        if (!session) return true
        const opts = options || {}
        const names = []
        if (!opts.allowRevisions) names.push('ins', 'del', 'moveFrom', 'moveTo')
        if (!opts.allowComments) names.push('commentReference', 'commentRangeStart', 'commentRangeEnd')
        if (!opts.allowFields) names.push('instrText', 'fldSimple')
        if (!opts.allowDrawings) names.push('drawing', 'pict')
        if (!opts.allowObjects) names.push('object')
        if (!names.length) return false
        const all = session.documentNode.getElementsByTagName ? session.documentNode.getElementsByTagName('*') : []
        for (let i = 0; i < all.length; i++) {
            if (names.indexOf(localName(all[i])) >= 0) return true
        }
        return false
    }

    function complexFieldTypes(session) {
        if (!session) return []
        const found = {}
        const pattern = /(?:^|\s)(TOC|PAGEREF|REF|SEQ)\b/i
        const instr = descendants(session.documentNode, 'instrText')
        for (let i = 0; i < instr.length; i++) {
            const match = String(instr[i].textContent || '').match(pattern)
            if (match) found[match[1].toUpperCase()] = true
        }
        const simple = descendants(session.documentNode, 'fldSimple')
        for (let i = 0; i < simple.length; i++) {
            const match = String(attr(simple[i], 'instr') || '').match(pattern)
            if (match) found[match[1].toUpperCase()] = true
        }
        return Object.keys(found)
    }

    function setRunFont(run, font, latinFont) {
        if (!font || !font.name) return
        const rPr = ensureRPr(run)
        const rFonts = upsertChild(rPr, 'rFonts', 1)
        const eastAsia = font.name
        const latin = latinFont || font.name
        setAttr(rFonts, 'ascii', latin)
        setAttr(rFonts, 'hAnsi', latin)
        setAttr(rFonts, 'eastAsia', eastAsia)
        setAttr(rFonts, 'cs', latin)
        if (typeof font.size === 'number') {
            const size = String(Math.round(font.size * 2))
            setAttr(upsertChild(rPr, 'sz', 4), 'val', size)
            setAttr(upsertChild(rPr, 'szCs', 5), 'val', size)
        }
        const bold = upsertChild(rPr, 'b', 2)
        setAttr(bold, 'val', font.bold ? '1' : '0')
        const italic = upsertChild(rPr, 'i', 3)
        setAttr(italic, 'val', font.italic ? '1' : '0')
    }

    function applyParagraph(paragraph, rule, font, paragraphOnly, latinFont, removeNumber) {
        beginChange()
        let changed = false
        try {
            const pPr = ensurePPr(paragraph)
            const format = (rule && rule.paragraph) || {}
            if (removeNumber) removeNumbering(paragraph)

            if (!paragraphOnly && font) {
                const runs = paragraph.getElementsByTagNameNS ? paragraph.getElementsByTagNameNS(W_NS, 'r') : []
                for (let i = 0; i < runs.length; i++) {
                    setRunFont(runs[i], font, latinFont)
                }
            }

            if (typeof format.spaceBefore === 'number' || typeof format.spaceAfter === 'number') {
                const spacing = upsertChild(pPr, 'spacing', 22)
                // rules 界面以“磅”为单位，OOXML w:before/w:after 的单位是 1/20 磅
                if (typeof format.spaceBefore === 'number') setAttr(spacing, 'before', Math.round(format.spaceBefore * 20))
                if (typeof format.spaceAfter === 'number') setAttr(spacing, 'after', Math.round(format.spaceAfter * 20))
                removeAttr(spacing, 'beforeLines')
                removeAttr(spacing, 'afterLines')
                removeAttr(spacing, 'beforeAutospacing')
                removeAttr(spacing, 'afterAutospacing')
            }
            if (typeof format.lineSpacingRule === 'number' || typeof format.lineSpacing === 'number') {
                const spacing = upsertChild(pPr, 'spacing', 22)
                if (typeof format.lineSpacing === 'number') setAttr(spacing, 'line', Math.round(format.lineSpacing * 20))
                if (typeof format.lineSpacingRule === 'number') {
                    const ruleName = format.lineSpacingRule === 4 ? 'exact'
                        : format.lineSpacingRule === 3 ? 'atLeast' : 'auto'
                    setAttr(spacing, 'lineRule', ruleName)
                }
            }
            if (typeof format.alignment === 'number' || typeof format.firstLineIndent === 'number') {
                const ind = upsertChild(pPr, 'ind', 23)
                setAttr(ind, 'leftChars', '0')
                setAttr(ind, 'left', '0')
                if (typeof format.firstLineIndent === 'number') {
                    setAttr(ind, 'firstLineChars', String(Math.round(format.firstLineIndent * 100)))
                    removeAttr(ind, 'firstLine')
                    removeAttr(ind, 'hanging')
                    removeAttr(ind, 'hangingChars')
                }
            }
            if (typeof format.alignment === 'number') {
                const map = { 0: 'left', 1: 'center', 2: 'right', 3: 'both' }
                const jc = upsertChild(pPr, 'jc', 27)
                setAttr(jc, 'val', map[format.alignment] || 'both')
            }
            if (typeof format.outlineLevel === 'number') {
                const level = Math.max(0, Math.min(9, format.outlineLevel - 1))
                setAttr(upsertChild(pPr, 'outlineLvl', 31), 'val', String(level))
            }
        } finally {
            changed = endChange()
        }
        return changed
    }

    function safeCount(doc, name) {
        try {
            const value = doc && doc[name]
            return value && typeof value.Count === 'number' ? value.Count : 0
        } catch (e) {
            return 0
        }
    }

    function structureSnapshot(doc) {
        return {
            comments: safeCount(doc, 'Comments'),
            revisions: safeCount(doc, 'Revisions'),
            fields: safeCount(doc, 'Fields'),
            inlineShapes: safeCount(doc, 'InlineShapes'),
            shapes: safeCount(doc, 'Shapes'),
            tables: safeCount(doc, 'Tables'),
            bookmarks: safeCount(doc, 'Bookmarks'),
            hyperlinks: safeCount(doc, 'Hyperlinks'),
            sections: safeCount(doc, 'Sections')
        }
    }

    function sameStructure(before, after, allowRevisionGrowth) {
        const keys = ['comments', 'revisions', 'fields', 'inlineShapes', 'shapes', 'tables', 'bookmarks', 'hyperlinks', 'sections']
        for (let i = 0; i < keys.length; i++) {
            if (keys[i] === 'revisions' && allowRevisionGrowth) {
                if (after.revisions < before.revisions) return false
                continue
            }
            if (before[keys[i]] !== after[keys[i]]) return false
        }
        return true
    }

    function write(session, expectedText, options) {
        const opts = options || {}
        if (opts.skipIfUnchanged && session && session.dirty === false) {
            return { skipped: true, beforeCount: null, afterCount: null, structure: null, timing: { totalMs: 0 } }
        }
        const api = global.GwApi
        const doc = api.getDocument()
        const writeStarted = Date.now()
        const beforeCount = doc.Paragraphs.Count
        const beforeText = normalizeText(typeof expectedText === 'string' ? expectedText : doc.Content.Text)
        const trackBefore = typeof doc.TrackRevisions === 'boolean' ? doc.TrackRevisions : null
        if (trackBefore === true && !opts.allowTrackChanges) {
            if (api.perfLog) api.perfLog('XML写回跳过', 0, '修订跟踪已开启')
            throw new Error('修订跟踪已开启，XML 写回跳过')
        }
        const snapshotStart = Date.now()
        const beforeStructure = structureSnapshot(doc)
        const snapshotBeforeMs = Date.now() - snapshotStart
        try {
            const serializeStart = Date.now()
            const xml = serialize(session)
            const serializeMs = Date.now() - serializeStart
            const insertStart = Date.now()
            try {
                api.getDocument().Content.InsertXML(xml)
            } catch (e) {
                try { doc.Undo() } catch (ignore) { }
                if (api.perfLog) api.perfLog('XML写回失败', Date.now() - writeStarted, 'insert:' + ((e && e.message) || e))
                throw e
            }
            const insertMs = Date.now() - insertStart
            const countStart = Date.now()
            const afterCountNow = doc.Paragraphs.Count
            const countMs = Date.now() - countStart
            if (afterCountNow === beforeCount + 1) {
                try {
                    const last = doc.Paragraphs.Item(afterCountNow)
                    if (!String(last.Range.Text || '').replace(/[\s\r\a\u3000]/g, '')) last.Range.Delete()
                } catch (e) { }
            }
            const textStart = Date.now()
            const afterText = normalizeText(doc.Content.Text)
            const textMs = Date.now() - textStart
            const snapshotAfterStart = Date.now()
            const afterStructure = structureSnapshot(doc)
            const snapshotAfterMs = Date.now() - snapshotAfterStart
            const afterCount = doc.Paragraphs.Count
            const totalMs = Date.now() - writeStarted
            if (api.perfLog) {
                api.perfLog('XML写回', totalMs,
                    'xml=' + xml.length + ' insert=' + insertMs + ' serialize=' + serializeMs +
                    ' snap=' + (snapshotBeforeMs + snapshotAfterMs) +
                    ' count=' + countMs + ' text=' + textMs +
                    ' paras=' + beforeCount + '->' + afterCount +
                    ' track=' + (opts.allowTrackChanges ? 'keep' : trackBefore ? 'off' : 'on') +
                    ' struct=' + JSON.stringify(afterStructure))
            }
            if (beforeText !== afterText) {
                if (api.perfLog) {
                    api.perfLog('XML写回校验失败', totalMs,
                        'before=' + beforeText.length + ' after=' + afterText.length +
                        ' check=' + firstDiff(beforeText, afterText))
                }
                try { doc.Undo() } catch (e) { }
                throw new Error('XML 写回后文本校验不一致')
            }
            if (!sameStructure(beforeStructure, afterStructure, opts.allowTrackChanges === true)) {
                if (api.perfLog) {
                    api.perfLog('XML写回校验失败', totalMs,
                        'struct before=' + JSON.stringify(beforeStructure) +
                        ' after=' + JSON.stringify(afterStructure))
                }
                try { doc.Undo() } catch (e) { }
                throw new Error('XML 写回后结构校验不一致')
            }
            return {
                beforeCount: beforeCount,
                afterCount: afterCount,
                structure: afterStructure,
                timing: {
                    totalMs: totalMs,
                    serializeMs: serializeMs,
                    insertMs: insertMs,
                    snapshotMs: snapshotBeforeMs + snapshotAfterMs,
                    countMs: countMs,
                    textMs: textMs
                }
            }
        } catch (e) {
            throw e
        }
    }

    function firstDiff(a, b) {
        let i = 0
        while (i < a.length && i < b.length && a.charAt(i) === b.charAt(i)) i++
        return i + ':' + JSON.stringify(String(a).slice(i, i + 16)) + '→' + JSON.stringify(String(b).slice(i, i + 16))
    }

    global.GwDocXml = {
        open: open,
        write: write,
        serialize: serialize,
        paragraphs: paragraphs,
        paragraphText: paragraphText,
        textNodes: textNodes,
        transformText: transformText,
        fullText: fullText,
        normalizeText: normalizeText,
        hasNumbering: hasNumbering,
        hasRiskyMarkup: hasRiskyMarkup,
        complexFieldTypes: complexFieldTypes,
        applyParagraph: applyParagraph,
        removeNumbering: removeNumbering,
        isInTable: isInTable,
        localName: localName,
        descendants: descendants,
        getAttr: attr,
        markDirty: function (session) { if (session) session.dirty = true },
        isDirty: function (session) { return !!(session && session.dirty) },
        W_NS: W_NS
    }
    try {
        if (global.GwApi && global.GwApi.perfLog) global.GwApi.perfLog('XML模块加载', 0)
    } catch (e) { }
})(window)
