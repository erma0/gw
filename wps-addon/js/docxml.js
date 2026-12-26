(function (global) {
    const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const PKG_NS = 'http://schemas.microsoft.com/office/2006/xmlPackage'
    const XML_NS = 'http://www.w3.org/XML/1998/namespace'
    const MAX_XML_BYTES = 20 * 1024 * 1024
    // 不再按段数分流：22 段实测 XML 28–46ms，和旧路径的几十毫秒差对单击体验没有影响。
    // 极小文档直接走 XML，只有写回校验失败时才回退旧路径。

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

    function rPrOrder(name) {
        const order = {
            rStyle: 1, rFonts: 2, b: 3, bCs: 4, i: 5, iCs: 6, caps: 7, smallCaps: 8,
            strike: 9, dstrike: 10, outline: 11, shadow: 12, emboss: 13, imprint: 14,
            noProof: 15, snapToGrid: 16, vanish: 17, webHidden: 18, color: 19,
            spacing: 20, w: 21, kern: 22, position: 23, sz: 24, szCs: 25,
            highlight: 26, u: 27, effect: 28, bdr: 29, shd: 30, fitText: 31,
            vertAlign: 32, rtl: 33, cs: 34, em: 35, lang: 36,
            eastAsianLayout: 37, specVanish: 38, oMath: 39, rPrChange: 40
        }
        return order[name] || 100
    }

    // rPr 的子元素顺序与 pPr 不同，按父节点选顺序表，避免 rFonts 落到 sz 之后。
    function childOrder(parent, name, fallback) {
        const order = localName(parent) === 'rPr' ? rPrOrder(name) : pPrOrder(name)
        if (order !== 100) return order
        return fallback || 100
    }

    function upsertChild(parent, name, order) {
        let node = directChild(parent, name)
        if (node) return node
        node = create(parent, name)
        const target = childOrder(parent, name, order)
        const children = elementChildren(parent)
        for (let i = 0; i < children.length; i++) {
            if (childOrder(parent, localName(children[i])) > target) {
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
        if (!pPr) return false
        const numPr = directChild(pPr, 'numPr')
        if (!numPr) return false
        // WPS 编号转文字后会留下 numId=0 的空 numPr，表示取消编号，不能当成自动编号
        const numId = directChild(numPr, 'numId')
        if (!numId) return false
        const val = String(attr(numId, 'val') || '').trim()
        return val !== '' && val !== '0'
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

    // WPS 会把嵌入图形算成一个 "/" 字符写进 Range.Text，浮动图形不算。
    // 2026-12-10 实机核对：图片回归测试.docx 的 Content.Text 比正文多一个 "/"，位置就在 inline 图形处。
    // 内联文本框同样包在 drawing/inline 里，但 Range.Text 不会为它多算字符，必须排除。
    function inlineShapeMark(node) {
        if (localName(node) !== 'drawing') return ''
        const all = node.getElementsByTagName ? node.getElementsByTagName('*') : []
        let inline = false
        for (let i = 0; i < all.length; i++) {
            const name = localName(all[i])
            if (name === 'txbxContent') return ''
            if (name === 'inline') inline = true
        }
        return inline ? '/' : ''
    }

    // 段落内是否有嵌入图片（内联 drawing 或 VML 图片），文本框不算
    function hasInlineImage(paragraph) {
        const drawings = descendants(paragraph, 'drawing')
        for (let i = 0; i < drawings.length; i++) {
            if (inlineShapeMark(drawings[i]) === '/') return true
        }
        const picts = descendants(paragraph, 'pict')
        for (let i = 0; i < picts.length; i++) {
            if (isVmlImage(picts[i])) return true
        }
        return false
    }

    function isVmlImage(node) {
        const all = node.getElementsByTagName ? node.getElementsByTagName('*') : []
        let image = false
        for (let i = 0; i < all.length; i++) {
            const name = localName(all[i])
            if (name === 'txbxContent' || name === 'textbox') return false
            if (name === 'imagedata') image = true
        }
        return image
    }

    // 只有图片、没有其他正文的段落走图片规则；图文混排仍按正文处理
    function isImageParagraph(paragraph) {
        const rest = paragraphText(paragraph).replace(/\//g, '').replace(/[\r\u0007]/g, '').trim()
        if (rest) return false
        return hasInlineImage(paragraph)
    }

    // w:pPr/w:tabs 里的 w:tab 是制表位定义，不是正文制表符，Range.Text 不会为它多算字符。
    function isTabStop(node) {
        const parent = node.parentNode
        return !!parent && localName(parent) === 'tabs'
    }

    // 构建识别模型时顺带记录域与修订，复合域的结果可能横跨多个段落。
    function paragraphText(paragraph, structure) {
        let text = ''
        if (structure) {
            structure.field = structure.fieldDepth > 0
            structure.revision = isInRevision(paragraph)
            structure.headingBarrier = false
        }
        const items = paragraph.getElementsByTagNameNS ? paragraph.getElementsByTagNameNS(W_NS, '*') : []
        for (let i = 0; i < items.length; i++) {
            if (isInTextBox(items[i])) continue
            const name = localName(items[i])
            if (structure) {
                if (/^(sectPr|drawing|pict|object|br|cr|sym|footnoteReference|endnoteReference|commentReference)$/.test(name)) {
                    structure.headingBarrier = true
                }
                if (name === 'fldChar') {
                    structure.field = true
                    const kind = attr(items[i], 'fldCharType')
                    if (kind === 'begin') structure.fieldDepth++
                    else if (kind === 'end') structure.fieldDepth = Math.max(0, structure.fieldDepth - 1)
                } else if (name === 'fldSimple' || name === 'instrText' || name === 'delInstrText') {
                    structure.field = true
                } else if (/^(ins|del|delText|moveFrom|moveTo|move(From|To)Range(Start|End)|\w+PrChange)$/.test(name)) {
                    structure.revision = true
                }
            }
            if (name === 't') text += items[i].textContent || ''
            else if (name === 'tab') {
                if (!isTabStop(items[i])) text += '\t'
            } else if (name === 'br' || name === 'cr') text += '\n'
            else if (name === 'noBreakHyphen') text += '-'
            else if (name === 'drawing') text += inlineShapeMark(items[i])
        }
        return text
    }

    // 只在修订记录（ins/del/move*）里，改字体不能碰历史
    function isInRevision(node) {
        let parent = node.parentNode
        while (parent) {
            const name = localName(parent)
            if (name === 'ins' || name === 'del' || name === 'moveFrom' || name === 'moveTo') return true
            parent = parent.parentNode
        }
        return false
    }

    // 修订里已删除的内容只保留历史，排版时不能改；ins/moveTo 是可见内容，仍需处理
    function isInDeletedRevision(node) {
        let parent = node.parentNode
        while (parent) {
            const name = localName(parent)
            if (name === 'del' || name === 'moveFrom') return true
            parent = parent.parentNode
        }
        return false
    }

    // 格式变更历史（rPrChange/pPrChange 等）里存的是旧格式，改了会污染撤销与修订
    function isInPrChange(node) {
        let parent = node.parentNode
        while (parent) {
            const name = localName(parent)
            if (/^(?:rPr|pPr|sectPr|tblPr|trPr|tcPr)Change$/.test(name)) return true
            if (name === 'body') return false
            parent = parent.parentNode
        }
        return false
    }

    function fullText(documentNode, skipParagraphs) {
        const paragraphs = descendants(documentNode, 'p')
        const rowEnds = rowEndParagraphs(documentNode)
        const lines = []
        for (let i = 0; i < paragraphs.length; i++) {
            if (isInTextBox(paragraphs[i])) continue
            if (skipParagraphs && skipParagraphs.indexOf(paragraphs[i]) >= 0) continue
            lines.push(paragraphText(paragraphs[i]))
            // WPS 在表格行末额外算一个空段落，文本口径也要跟着补一行
            if (rowEnds.has(paragraphs[i])) lines.push('')
        }
        return lines.join('\n').replace(/\r/g, '\n')
    }

    // XML 文本（段落/换行/单元格标记都归一为 \n）与 COM Range.Text 的口径对齐
    function normalizeText(value) {
        return String(value === null || value === undefined ? '' : value)
            .replace(/\r\u0007/g, '\n')
            .replace(/\u2011/g, '-')
            .replace(/[\r\v\f\u0007]/g, '\n')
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

    function escapeRegExp(text) {
        return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    }

    // 从 Flat OPC 原始字符串里切出指定部件，不解析整包。
    function extractNamedPart(raw, partName) {
        const namePattern = new RegExp('(?:[A-Za-z_][\\w.-]*:)?name\\s*=\\s*["\']' +
            escapeRegExp(partName) + '["\']')
        const nameMatch = namePattern.exec(raw)
        if (!nameMatch) return null
        const partStart = raw.lastIndexOf('<', nameMatch.index)
        if (partStart < 0) return null
        const partOpenEnd = raw.indexOf('>', partStart)
        if (partOpenEnd < 0) return null
        const partOpen = raw.slice(partStart, partOpenEnd + 1)
        const partTag = /^<([A-Za-z_][\w.-]*:)?part\b/.exec(partOpen)
        if (!partTag) return null
        const partPrefix = partTag[1] || ''
        const partClose = raw.indexOf('</' + partPrefix + 'part>', partOpenEnd)
        if (partClose < 0) return null

        const xmlDataOpen = new RegExp('<' + escapeRegExp(partPrefix) + 'xmlData\\b')
        const xmlDataMatch = xmlDataOpen.exec(raw.slice(partOpenEnd, partClose))
        if (!xmlDataMatch) return null
        const xmlDataOpenEnd = raw.indexOf('>', partOpenEnd + xmlDataMatch.index)
        if (xmlDataOpenEnd < 0) return null
        const xmlDataClose = raw.indexOf('</' + partPrefix + 'xmlData>', xmlDataOpenEnd)
        if (xmlDataClose < 0 || xmlDataClose > partClose) return null

        const rootOpen = /<([A-Za-z_][\w.-]*:)?([A-Za-z_][\w.-]*)\b/g
        rootOpen.lastIndex = xmlDataOpenEnd
        const rootMatch = rootOpen.exec(raw)
        if (!rootMatch || rootMatch.index >= xmlDataClose) return null
        const rootPrefix = rootMatch[1] || ''
        const rootOpenEnd = raw.indexOf('>', rootMatch.index)
        if (rootOpenEnd < 0 || rootOpenEnd >= xmlDataClose) return null
        const rootCloseTag = '</' + rootPrefix + rootMatch[2] + '>'
        const rootClose = raw.indexOf(rootCloseTag, rootOpenEnd)
        if (rootClose < 0 || rootClose >= xmlDataClose) return null
        return {
            start: rootMatch.index,
            end: rootClose + rootCloseTag.length,
            xml: raw.slice(rootMatch.index, rootClose + rootCloseTag.length),
            prefix: rootPrefix
        }
    }

    // 从 Flat OPC 原始字符串里切出 /word/document.xml，不解析整包。
    // 只做实验路径；切取失败时 open() 会回退整包解析。
    function extractDocumentPart(raw) {
        const nameMatch = /(?:[A-Za-z_][\w.-]*:)?name\s*=\s*["']\/word\/document\.xml["']/.exec(raw)
        if (!nameMatch) return null
        let partStart = raw.lastIndexOf('<', nameMatch.index)
        if (partStart < 0) return null
        const partOpenEnd = raw.indexOf('>', partStart)
        if (partOpenEnd < 0) return null
        const partOpen = raw.slice(partStart, partOpenEnd + 1)
        const partTag = /^<([A-Za-z_][\w.-]*:)?part\b/.exec(partOpen)
        if (!partTag) return null
        const partPrefix = partTag[1] || ''
        const partClose = raw.indexOf('</' + partPrefix + 'part>', partOpenEnd)
        if (partClose < 0) return null

        const xmlDataOpen = new RegExp('<' + escapeRegExp(partPrefix) + 'xmlData\\b')
        const xmlDataMatch = xmlDataOpen.exec(raw.slice(partOpenEnd, partClose))
        if (!xmlDataMatch) return null
        const xmlDataStart = partOpenEnd + xmlDataMatch.index
        const xmlDataOpenEnd = raw.indexOf('>', xmlDataStart)
        if (xmlDataOpenEnd < 0) return null
        const xmlDataClose = raw.indexOf('</' + partPrefix + 'xmlData>', xmlDataOpenEnd)
        if (xmlDataClose < 0) return null

        const docOpen = /<([A-Za-z_][\w.-]*:)?document\b/g
        docOpen.lastIndex = xmlDataOpenEnd
        const docMatch = docOpen.exec(raw)
        if (!docMatch || docMatch.index >= xmlDataClose) return null
        const docPrefix = docMatch[1] || ''
        const docOpenEnd = raw.indexOf('>', docMatch.index)
        if (docOpenEnd < 0) return null
        const docCloseTag = '</' + docPrefix + 'document>'
        const docClose = raw.indexOf(docCloseTag, docOpenEnd)
        if (docClose < 0 || docClose >= xmlDataClose) return null

        const xml = raw.slice(docMatch.index, docClose + docCloseTag.length)
        return {
            start: docMatch.index,
            end: docClose + docCloseTag.length,
            xml: xml,
            prefix: docPrefix
        }
    }

    function replaceDocumentPart(raw, part, documentXml) {
        if (!part || part.start < 0 || part.end < part.start) return null
        return raw.slice(0, part.start) + documentXml + raw.slice(part.end)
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
        const content = doc.Content
        let raw = ''
        try { raw = content.WordOpenXML } catch (e) { }
        if (!raw) {
            try { raw = doc.WordOpenXML } catch (e) { }
        }
        if (!raw) throw new Error('当前 WPS 版本不支持 WordOpenXML')
        if (raw.length > MAX_XML_BYTES) throw new Error('文档 XML 超过快路径上限')
        // P1.1 实验开关：默认走整包；控制台置 GW_XML_DOCUMENT_ONLY=true 可做 A/B。
        const documentOnlyRequested = opts.documentOnly === true || global.GW_XML_DOCUMENT_ONLY === true
        let pkgDoc = null
        let styleDoc = null
        let documentNode = null
        let packageMode = false
        let documentOnly = false
        let documentPart = null
        if (documentOnlyRequested) {
            const part = extractDocumentPart(raw)
            if (part) {
                try {
                    const partDoc = parseXml(part.xml)
                    if (partDoc && localName(partDoc.documentElement) === 'document') {
                        documentNode = partDoc.documentElement
                        packageMode = true
                        documentOnly = true
                        documentPart = part
                        try {
                            const stylesPart = extractNamedPart(raw, '/word/styles.xml')
                            if (stylesPart) styleDoc = parseXml(stylesPart.xml)
                        } catch (e) { styleDoc = null }
                    }
                } catch (e) { }
            }
        }
        if (!documentNode) {
            pkgDoc = parseXml(raw)
            const root = pkgDoc.documentElement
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
        }
        if (!documentNode || localName(documentNode) !== 'document') {
            throw new Error('文档 XML 根节点异常')
        }
        const skipStats = opts.skipStats === true
        return {
            pkgDoc: pkgDoc,
            styleDoc: styleDoc,
            documentNode: documentNode,
            packageMode: packageMode,
            documentOnly: documentOnly,
            documentPart: documentPart,
            parseMode: documentOnly ? 'document' : (packageMode ? 'package' : 'document'),
            raw: raw,
            textBefore: skipStats ? '' : fullText(documentNode),
            paragraphsBefore: skipStats ? 0 : modelParagraphCount(documentNode),
            dirty: false
        }
    }

    function serialize(session) {
        if (!session) throw new Error('文档 XML 会话为空')
        const serializer = new XMLSerializer()
        if (session.packageMode) {
            if (session.documentOnly) {
                const documentXml = serializer.serializeToString(session.documentNode)
                const replaced = replaceDocumentPart(session.raw, session.documentPart, documentXml)
                if (!replaced) throw new Error('document.xml 部件替换失败')
                return replaced
            }
            return serializer.serializeToString(session.pkgDoc)
        }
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

    // 字体替换的 XML 实现，只动 document.xml 里显式声明的 rFonts；选区仍走旧路径。
    // eastAsia 模式对应“替换字体”（仿宋_GB2312 → 仿宋），逐 rFonts 精确匹配；
    // ascii 模式对应“西文/数字字体替换”，只处理含目标字符的 run，CJK 字体不受影响。
    function remapFonts(session, spec) {
        const opts = spec || {}
        if (!session) return { runs: 0, fonts: 0 }
        let changedFonts = 0
        let changedRuns = 0

        if (opts.eastAsiaFrom && opts.eastAsiaTo) {
            const fonts = descendants(session.documentNode, 'rFonts')
            for (let i = 0; i < fonts.length; i++) {
                const node = fonts[i]
                if (isInPrChange(node) || isInTextBox(node) || isInRevision(node)) continue
                if (attr(node, 'eastAsia') !== opts.eastAsiaFrom) continue
                let changed = false
                if (setAttr(node, 'eastAsia', opts.eastAsiaTo)) changed = true
                if (setAttr(node, 'hint', 'eastAsia')) changed = true
                if (changed) changedFonts++
            }
            if (changedFonts) session.dirty = true
            return { runs: 0, fonts: changedFonts }
        }

        if (opts.asciiTo && opts.charPattern) {
            const pattern = new RegExp(opts.charPattern)
            const runs = descendants(session.documentNode, 'r')
            for (let i = 0; i < runs.length; i++) {
                const run = runs[i]
                if (isInRevision(run) || isInTextBox(run)) continue
                const text = paragraphText(run)
                if (!text || !pattern.test(text)) continue
                const rPr = ensureRPr(run)
                const rFonts = upsertChild(rPr, 'rFonts', 1)
                let changed = false
                if (setAttr(rFonts, 'ascii', opts.asciiTo)) changed = true
                if (setAttr(rFonts, 'hAnsi', opts.asciiTo)) changed = true
                // 只改西文字体时，中文引号等歧义宽度标点仍归 eastAsia 字体
                if (setAttr(rFonts, 'hint', 'eastAsia')) changed = true
                if (changed) changedRuns++
            }
            if (changedRuns) session.dirty = true
            return { runs: changedRuns, fonts: changedRuns }
        }

        return { runs: 0, fonts: 0 }
    }

    // 引号、破折号、省略号等宽度歧义字符默认按 ascii/hAnsi 字体渲染，
    // 只有所在 run 的 rFonts 带 w:hint="eastAsia" 时才走 eastAsia 字体。
    // 中文语境的 run（含汉字或中文标点）缺 hint 就补上；纯西文 run 不动，英文引号仍用西文字体。
    function isCjkContext(text) {
        return global.GwText && typeof global.GwText.isCjkContext === 'function'
            ? global.GwText.isCjkContext(text)
            : false
    }

    function repairCjkHint(session, options) {
        if (!session) return { runs: 0 }
        const opts = options || {}
        const list = paragraphs(session, opts.includeTables !== false)
        let runs = 0
        for (let i = 0; i < list.length; i++) {
            const nodes = list[i].getElementsByTagNameNS ? list[i].getElementsByTagNameNS(W_NS, 'r') : []
            for (let j = 0; j < nodes.length; j++) {
                const run = nodes[j]
                if (isInTextBox(run) || isInDeletedRevision(run)) continue
                const parts = textNodes(run)
                let text = ''
                for (let k = 0; k < parts.length; k++) text += parts[k].textContent || ''
                if (!isCjkContext(text)) continue
                const rFonts = upsertChild(ensureRPr(run), 'rFonts', 1)
                if (attr(rFonts, 'hint') === 'eastAsia') continue
                setAttr(rFonts, 'hint', 'eastAsia')
                runs++
            }
        }
        if (runs) session.dirty = true
        return { runs: runs }
    }

    function countParagraphs(documentNode) {
        let count = 0
        const items = descendants(documentNode, 'p')
        for (let i = 0; i < items.length; i++) {
            if (!isInTextBox(items[i])) count++
        }
        return count
    }

    function directChildren(node, name) {
        const list = []
        const children = elementChildren(node)
        for (let i = 0; i < children.length; i++) {
            if (localName(children[i]) === name) list.push(children[i])
        }
        return list
    }

    // WPS 的 Paragraphs 集合在每个表格行末额外算一个段落（Range.Text 为 \r\u0007），
    // WordOpenXML 里没有对应节点。2026-12-10 实机核对：DOM 段落数 + 表格行数 = Paragraphs.Count
    // （三行两列表格 13+3=16；两个表格 18+6=24）。这里返回这些行末锚点段落。
    function rowEndParagraphs(documentNode) {
        const set = new Set()
        const rows = descendants(documentNode, 'tr')
        for (let i = 0; i < rows.length; i++) {
            const row = rows[i]
            if (isInTextBox(row)) continue
            const cells = directChildren(row, 'tc')
            for (let c = cells.length - 1; c >= 0; c--) {
                const inside = descendants(cells[c], 'p')
                let picked = null
                for (let j = inside.length - 1; j >= 0; j--) {
                    if (!isInTextBox(inside[j])) { picked = inside[j]; break }
                }
                if (picked) {
                    set.add(picked)
                    break
                }
            }
        }
        return set
    }

    // 与 Paragraphs.Count 对齐的段落数：DOM 段落 + 表格行末段落
    function modelParagraphCount(documentNode) {
        return countParagraphs(documentNode) + rowEndParagraphs(documentNode).size
    }

    // 按 WPS 段落顺序展开：表格行末段落用 null 占位，便于逐段比对
    function paragraphStream(documentNode, includeTables) {
        const items = []
        const rowEnds = rowEndParagraphs(documentNode)
        const list = descendants(documentNode, 'p')
        for (let i = 0; i < list.length; i++) {
            const paragraph = list[i]
            if (isInTextBox(paragraph)) continue
            if (!includeTables && isInTable(paragraph)) continue
            items.push(paragraph)
            if (rowEnds.has(paragraph)) items.push(null)
        }
        return items
    }

    function findPartByName(pkgDoc, suffix) {
        if (!pkgDoc || typeof pkgDoc.getElementsByTagNameNS !== 'function') return null
        let parts = []
        try { parts = pkgDoc.getElementsByTagNameNS(PKG_NS, 'part') } catch (e) { parts = [] }
        for (let i = 0; i < parts.length; i++) {
            let name = ''
            try {
                name = parts[i].getAttributeNS(PKG_NS, 'name') ||
                    parts[i].getAttribute('pkg:name') || ''
            } catch (e) { }
            if (name && name.replace(/\\/g, '/').toLowerCase().slice(-suffix.length) === suffix.toLowerCase()) {
                return parts[i]
            }
        }
        return null
    }

    function parseOutlineValue(node) {
        if (!node) return null
        const raw = attr(node, 'val')
        if (raw === '9') return 10
        const value = raw === null || raw === '' ? 0 : Number(raw)
        if (Number.isFinite(value) && value >= 0 && value <= 8) return value + 1
        return 10
    }

    function getStyleInfo(session) {
        if (!session) return { available: false, styles: {}, defaultParagraphStyle: '', defaultOutline: null }
        if (session.__gwStyleInfo !== undefined) return session.__gwStyleInfo
        const result = { available: false, styles: {}, defaultParagraphStyle: '', defaultOutline: null }
        let root = null
        if (session.styleDoc && session.styleDoc.documentElement) {
            root = session.styleDoc.documentElement
        } else {
            const part = findPartByName(session.pkgDoc, '/word/styles.xml')
            if (part) {
                try {
                    const xmlData = directChild(part, 'xmlData')
                    const children = xmlData ? elementChildren(xmlData) : []
                    root = children[0] || null
                } catch (e) { root = null }
            }
        }
        try {
            if (root && localName(root) === 'styles') {
                result.available = true
                const docDefaults = directChild(root, 'docDefaults')
                if (docDefaults) {
                    const outlines = descendants(docDefaults, 'outlineLvl')
                    if (outlines.length) {
                        const level = parseOutlineValue(outlines[0])
                        if (level !== null) result.defaultOutline = level
                    }
                }
                const styleNodes = directChildren(root, 'style')
                for (let i = 0; i < styleNodes.length; i++) {
                    const style = styleNodes[i]
                    if (attr(style, 'type') && attr(style, 'type') !== 'paragraph') continue
                    const id = attr(style, 'styleId')
                    if (!id) continue
                    const based = directChild(style, 'basedOn')
                    const pPr = directChild(style, 'pPr')
                    const outlineNode = pPr ? directChild(pPr, 'outlineLvl') : null
                    const entry = {
                        basedOn: based ? attr(based, 'val') : '',
                        hasOutline: !!outlineNode,
                        outlineLevel: parseOutlineValue(outlineNode)
                    }
                    result.styles[id] = entry
                    const isDefault = attr(style, 'default')
                    if (isDefault === '1' || isDefault === 'true' || isDefault === 'on') {
                        result.defaultParagraphStyle = id
                    }
                }
            }
        } catch (e) { }
        session.__gwStyleInfo = result
        return result
    }

    function paragraphStyleId(paragraph) {
        const pPr = directChild(paragraph, 'pPr')
        const style = pPr ? directChild(pPr, 'pStyle') : null
        return style ? (attr(style, 'val') || '') : ''
    }

    // 有效大纲级别统一为 1–10（1 为文件标题，10 为正文）；直接格式 val=9 覆盖样式继承
    function effectiveOutlineLevel(session, paragraph, styleInfo) {
        const pPr = directChild(paragraph, 'pPr')
        const direct = pPr ? directChild(pPr, 'outlineLvl') : null
        if (direct) {
            const directLevel = parseOutlineValue(direct)
            return directLevel === null ? 10 : directLevel
        }
        const info = styleInfo || getStyleInfo(session)
        let styleId = paragraphStyleId(paragraph) || info.defaultParagraphStyle
        if (styleId && info.styles) {
            const visited = {}
            while (styleId && !visited[styleId]) {
                visited[styleId] = true
                const entry = info.styles[styleId]
                if (!entry) break
                if (entry.hasOutline && entry.outlineLevel !== null) return entry.outlineLevel
                styleId = entry.basedOn
            }
        }
        if (info.defaultOutline !== null && info.defaultOutline !== undefined) return info.defaultOutline
        return 10
    }

    function paragraphAlignment(paragraph) {
        const pPr = directChild(paragraph, 'pPr')
        const jc = pPr ? directChild(pPr, 'jc') : null
        if (!jc) return null
        const map = { left: 0, start: 0, center: 1, right: 2, end: 2, both: 3, distribute: 4 }
        const val = attr(jc, 'val')
        return map[val] === undefined ? null : map[val]
    }

    function paragraphFirstLineIndent(paragraph) {
        const pPr = directChild(paragraph, 'pPr')
        const ind = pPr ? directChild(pPr, 'ind') : null
        if (!ind) return 0
        const firstChars = attr(ind, 'firstLineChars')
        if (firstChars !== null && firstChars !== '') return Number(firstChars) / 100
        const hangChars = attr(ind, 'hangingChars')
        if (hangChars !== null && hangChars !== '' && Number(hangChars)) return -Number(hangChars) / 100
        const first = attr(ind, 'firstLine')
        if (first !== null && first !== '') return Number(first) / 20 / 16
        const hanging = attr(ind, 'hanging')
        if (hanging !== null && hanging !== '' && Number(hanging)) return -Number(hanging) / 20 / 16
        return 0
    }

    function readRunFont(rPr, latinFont) {
        if (!rPr) return null
        const rFonts = directChild(rPr, 'rFonts')
        const sz = directChild(rPr, 'sz')
        const bold = directChild(rPr, 'b')
        const italic = directChild(rPr, 'i')
        const result = {
            name: '',
            size: sz ? Number(attr(sz, 'val')) / 2 : null,
            bold: false,
            italic: false
        }
        if (rFonts) {
            const eastAsia = attr(rFonts, 'eastAsia') || ''
            const ascii = attr(rFonts, 'ascii') || attr(rFonts, 'hAnsi') || ''
            // rFonts 常同时写中文和西文字体，统计标题字体时优先看东亚字体
            const isLatin = latinFont && ascii && ascii.toLowerCase() === String(latinFont).toLowerCase()
            result.name = eastAsia || (isLatin ? '' : ascii)
        }
        if (bold) {
            const val = attr(bold, 'val')
            result.bold = !(val === '0' || val === 'false' || val === 'off')
        }
        if (italic) {
            const val = attr(italic, 'val')
            result.italic = !(val === '0' || val === 'false' || val === 'off')
        }
        if (!result.name && isNaN(result.size) && !bold && !italic) return null
        if (isNaN(result.size)) result.size = null
        return result
    }

    function paragraphFontInfo(paragraph, latinFont) {
        let pPr = directChild(paragraph, 'pPr')
        let fallback = null
        const markRPr = pPr ? directChild(pPr, 'rPr') : null
        if (markRPr) fallback = readRunFont(markRPr, latinFont)
        const runs = paragraph.getElementsByTagNameNS ? paragraph.getElementsByTagNameNS(W_NS, 'r') : []
        for (let i = 0; i < runs.length; i++) {
            const run = runs[i]
            if (isInTextBox(run) || isInDeletedRevision(run)) continue
            const text = paragraphText(run)
            if (!text.trim()) continue
            const font = readRunFont(directChild(run, 'rPr'), latinFont)
            if (font) return font
        }
        return fallback
    }

    // 受控目录候选：某段文字为“目录”且其后紧跟 TOC 域，返回 [标题段, TOC 域结束段] 的 WPS 序号范围
    function findTocCandidates(session) {
        const list = paragraphs(session, true)
        const stream = paragraphStream(session.documentNode, true)
        const wpsMap = new Map()
        const nodeSet = new Set(list)
        let wps = 0
        for (let i = 0; i < stream.length; i++) {
            wps++
            if (stream[i] && nodeSet.has(stream[i])) wpsMap.set(stream[i], wps)
        }
        const results = []
        for (let i = 0; i < list.length; i++) {
            const titleText = paragraphText(list[i]).replace(/\s+/g, '')
            if (titleText !== '目录') continue
            const titleWps = wpsMap.get(list[i])
            if (!titleWps) continue
            const stack = []
            let endWps = 0
            let found = false
            for (let j = i + 1; j < list.length && !found; j++) {
                const para = list[j]
                const paraWps = wpsMap.get(para)
                function walk(node) {
                    if (found || !node) return
                    if (isInTextBox(node)) return
                    const name = localName(node)
                    if (name === 'fldSimple') {
                        if (/(?:^|\s)TOC(?=\s|\\|$)/i.test(attr(node, 'instr') || '')) {
                            endWps = paraWps
                            found = true
                            return
                        }
                    } else if (name === 'fldChar') {
                        const type = attr(node, 'fldCharType')
                        if (type === 'begin') stack.push({ instr: '' })
                        else if (type === 'separate') {
                            if (stack.length) stack[stack.length - 1].separated = true
                        } else if (type === 'end' && stack.length) {
                            const entry = stack.pop()
                            if (/(?:^|\s)TOC(?=\s|\\|$)/i.test(entry.instr)) {
                                endWps = paraWps
                                found = true
                                return
                            }
                        }
                    } else if (name === 'instrText') {
                        if (stack.length) stack[stack.length - 1].instr += node.textContent || ''
                    }
                    const children = elementChildren(node)
                    for (let k = 0; k < children.length; k++) walk(children[k])
                }
                walk(para)
            }
            if (found && endWps >= titleWps) {
                results.push({ start: titleWps, end: endWps })
            }
        }
        return results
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
            // 改写后首尾出现空格时必须标 preserve，否则 WORD/WPS 会吞掉首尾空白
            preserveSpace(nodes[i])
            if (session) session.dirty = true
            changes++
            count += Number(mapped.count) || 0
        }
        return { changes: changes, count: count }
    }

    // 段内文本模型：w:t 是可编辑区间，w:tab / w:br / w:cr / 内联图形 / 不间断连字符各占一个不可编辑位置，
    // 断点两侧不会被当成连续文本。
    function inlineTextModel(paragraph) {
        let text = ''
        const spans = []
        const barriers = []
        function visit(node) {
            if (isInTextBox(node)) return
            const name = localName(node)
            if (name === 't') {
                if (isInRevisionOrField(node)) return
                const value = node.textContent || ''
                spans.push({ node: node, start: text.length, end: text.length + value.length })
                text += value
                return
            }
            if (name === 'tab') {
                if (isTabStop(node)) return
                barriers.push({ start: text.length, end: text.length + 1 })
                text += '\t'
                return
            }
            if (name === 'br' || name === 'cr') {
                barriers.push({ start: text.length, end: text.length + 1 })
                text += '\n'
                return
            }
            if (name === 'noBreakHyphen') {
                barriers.push({ start: text.length, end: text.length + 1 })
                text += '-'
                return
            }
            if (name === 'drawing') {
                const mark = inlineShapeMark(node)
                if (mark) {
                    barriers.push({ start: text.length, end: text.length + 1 })
                    text += mark
                }
                return
            }
            if (isInRevisionOrField(node)) return
            const children = elementChildren(node)
            for (let k = 0; k < children.length; k++) visit(children[k])
        }
        visit(paragraph)
        return { text: text, spans: spans, barriers: barriers }
    }

    function overlapsBarrier(barriers, start, end) {
        for (let i = 0; i < barriers.length; i++) {
            const barrier = barriers[i]
            if (start === end) {
                if (barrier.start < start && start < barrier.end) return true
            } else if (start < barrier.end && barrier.start < end) {
                return true
            }
        }
        return false
    }

    // 段落级改写：planner(text) 返回 [{ start, end, text }]，只处理落在同一个 w:t 内的编辑。
    // 任一处跨 run 或跨制表符/换行/图形就整篇不落地，返回 crossRun，交给旧 Find/COM 路径，避免拆散 run 格式。
    function rewriteRuns(session, planner, options) {
        if (!session || typeof planner !== 'function') return { changes: 0, count: 0, crossRun: false }
        const opts = options || {}
        const list = paragraphs(session, opts.includeTables !== false)
        const plans = []
        for (let i = 0; i < list.length; i++) {
            const paragraph = list[i]
            const nodes = textNodes(paragraph)
            if (!nodes.length) continue
            // 有修订/域/文本框节点时 textNodes 会少返回节点，位置无法对齐，直接跳过该段
            const all = descendants(paragraph, 't')
            if (all.length !== nodes.length) continue
            const model = inlineTextModel(paragraph)
            const text = model.text
            const spans = model.spans
            if (!text) continue
            const edits = planner(text)
            if (!edits || !edits.length) continue
            const normalized = []
            for (let j = 0; j < edits.length; j++) {
                const edit = edits[j] || {}
                const start = Number(edit.start)
                const end = Number(edit.end)
                if (!isFinite(start) || !isFinite(end) || start < 0 || end < start || end > text.length) {
                    return { changes: 0, count: 0, crossRun: true }
                }
                if (overlapsBarrier(model.barriers, start, end)) {
                    return { changes: 0, count: 0, crossRun: true }
                }
                let span = null
                for (let k = 0; k < spans.length; k++) {
                    const item = spans[k]
                    if (start === end) {
                        // 插入点落在 run 边界时优先写左侧 run，避免把空格塞进下一个 run 的格式
                        if (start >= item.start && start <= item.end) { span = item; break }
                    } else if (start >= item.start && end <= item.end) {
                        span = item; break
                    }
                }
                if (!span) return { changes: 0, count: 0, crossRun: true }
                normalized.push({
                    node: span.node,
                    start: start - span.start,
                    end: end - span.start,
                    text: edit.text == null ? '' : String(edit.text)
                })
            }
            if (normalized.length) plans.push(normalized)
        }
        let changes = 0
        for (let i = 0; i < plans.length; i++) {
            const edits = plans[i].slice().sort(function (a, b) { return b.start - a.start })
            for (let j = 0; j < edits.length; j++) {
                const edit = edits[j]
                const oldText = edit.node.textContent || ''
                edit.node.textContent = oldText.slice(0, edit.start) + edit.text + oldText.slice(edit.end)
                preserveSpace(edit.node)
                changes++
            }
        }
        if (changes) session.dirty = true
        return { changes: changes, count: changes, crossRun: false }
    }

    function preserveSpace(node) {
        const text = node.textContent || ''
        try {
            if (/^\s|\s$/.test(text)) node.setAttributeNS(XML_NS, 'xml:space', 'preserve')
            else node.removeAttributeNS(XML_NS, 'space')
        } catch (e) { }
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

    function complexFieldTypes(session, options) {
        if (!session) return []
        const opts = options || {}
        const ignoreRanges = Array.isArray(opts.ignoreRanges) ? opts.ignoreRanges : []
        const wpsMap = new Map()
        if (ignoreRanges.length) {
            const stream = paragraphStream(session.documentNode, true)
            const nodeSet = new Set(paragraphs(session, true))
            let wps = 0
            for (let i = 0; i < stream.length; i++) {
                wps++
                if (stream[i] && nodeSet.has(stream[i])) wpsMap.set(stream[i], wps)
            }
        }
        function inIgnored(start, end) {
            if (!ignoreRanges.length) return false
            for (let i = 0; i < ignoreRanges.length; i++) {
                const range = ignoreRanges[i]
                if (!range) continue
                if (start >= range.start && end <= range.end) return true
            }
            return false
        }
        function paragraphWps(node) {
            let cur = node
            while (cur) {
                if (localName(cur) === 'p') return wpsMap.get(cur) || 0
                cur = cur.parentNode
            }
            return 0
        }
        const found = {}
        const pattern = /(?:^|\s)(TOC|PAGEREF|REF|SEQ|STYLEREF|NOTEREF|INDEX)\b/i
        function record(instruction, startWps, endWps) {
            const match = String(instruction || '').trim().match(pattern)
            if (!match) return
            if (inIgnored(startWps || 0, endWps || startWps || 0)) return
            found[match[1].toUpperCase()] = true
        }
        // 复杂域的域代码可能被拆进多个 w:instrText，必须按 fldChar 的 begin/separate/end 聚合后再匹配，
        // 否则拆开的 TOC / REF 域会漏检。
        const stack = []
        function visit(node, currentWps) {
            const name = localName(node)
            const wps = currentWps || (wpsMap.size ? paragraphWps(node) : 0)
            if (name === 'fldSimple') {
                record(attr(node, 'instr'), wps, wps)
            } else if (name === 'fldChar') {
                const type = attr(node, 'fldCharType')
                if (type === 'begin') stack.push({ instr: '', startWps: wps })
                else if (type === 'separate') {
                    if (stack.length) stack[stack.length - 1].separated = true
                } else if (type === 'end' && stack.length) {
                    const entry = stack.pop()
                    record(entry.instr, entry.startWps, wps)
                }
            } else if (name === 'instrText') {
                if (stack.length) stack[stack.length - 1].instr += node.textContent || ''
                else record(node.textContent, wps, wps)
            }
            const children = elementChildren(node)
            for (let k = 0; k < children.length; k++) visit(children[k], wps)
        }
        visit(session.documentNode, 0)
        return Object.keys(found)
    }

    function runPropsMatch(rPr, font, latinFont) {
        if (!rPr || !font || !font.name) return false
        const rFonts = directChild(rPr, 'rFonts')
        if (!rFonts) return false
        const latin = latinFont || font.name
        if (attr(rFonts, 'ascii') !== latin || attr(rFonts, 'hAnsi') !== latin ||
            attr(rFonts, 'eastAsia') !== font.name || attr(rFonts, 'cs') !== latin) return false
        // 没有 hint 时中文弯引号会按 ascii/hAnsi 字体渲染，必须一起校验
        if (attr(rFonts, 'hint') !== 'eastAsia') return false
        if (typeof font.size === 'number') {
            const size = String(Math.round(font.size * 2))
            const sz = directChild(rPr, 'sz')
            const szCs = directChild(rPr, 'szCs')
            if (!sz || attr(sz, 'val') !== size || !szCs || attr(szCs, 'val') !== size) return false
        }
        const bold = directChild(rPr, 'b')
        const italic = directChild(rPr, 'i')
        if (!bold || attr(bold, 'val') !== (font.bold ? '1' : '0')) return false
        if (!italic || attr(italic, 'val') !== (font.italic ? '1' : '0')) return false
        return true
    }

    function applyRunProps(rPr, font, latinFont) {
        if (!font || !font.name) return
        const rFonts = upsertChild(rPr, 'rFonts', 1)
        const eastAsia = font.name
        const latin = latinFont || font.name
        setAttr(rFonts, 'ascii', latin)
        setAttr(rFonts, 'hAnsi', latin)
        setAttr(rFonts, 'eastAsia', eastAsia)
        setAttr(rFonts, 'cs', latin)
        // 引号、破折号、省略号等歧义宽度字符按 hint 选字体；缺 hint 时 WPS 走西文字体
        setAttr(rFonts, 'hint', 'eastAsia')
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

    function setRunFont(run, font, latinFont) {
        if (!font || !font.name) return
        applyRunProps(ensureRPr(run), font, latinFont)
    }

    function ancestorRun(node) {
        let parent = node ? node.parentNode : null
        while (parent) {
            const name = localName(parent)
            if (name === 'r') return parent
            if (name === 'p' || name === 'body') return null
            parent = parent.parentNode
        }
        return null
    }

    // 段内区间字体预检：域、修订、超链接、文本框、图形和无法建立稳定 offset 的段落一律拒绝
    function rangeFontCheck(paragraph, start, end) {
        if (!paragraph) return { ok: false, reason: 'no-paragraph' }
        const risky = ['fldChar', 'instrText', 'fldSimple', 'hyperlink', 'txbxContent', 'object', 'pict',
            'drawing', 'ins', 'del', 'moveFrom', 'moveTo', 'commentRangeStart', 'commentRangeEnd',
            'sectPr', 'footnoteReference', 'endnoteReference', 'commentReference']
        for (let i = 0; i < risky.length; i++) {
            if (paragraph.getElementsByTagNameNS(W_NS, risky[i]).length) {
                return { ok: false, reason: 'risky-' + risky[i] }
            }
        }
        const model = inlineTextModel(paragraph)
        if (!model.text) return { ok: false, reason: 'empty' }
        const allT = paragraph.getElementsByTagNameNS(W_NS, 't')
        if (allT.length !== model.spans.length) return { ok: false, reason: 'unstable-offset' }
        const from = Number(start)
        const to = Number(end)
        if (!isFinite(from) || !isFinite(to) || from < 0 || to > model.text.length || from >= to) {
            return { ok: false, reason: 'range' }
        }
        if (overlapsBarrier(model.barriers, from, to)) return { ok: false, reason: 'barrier' }
        const spans = []
        for (let i = 0; i < model.spans.length; i++) {
            const span = model.spans[i]
            const run = ancestorRun(span.node)
            if (!run) return { ok: false, reason: 'run-missing' }
            const texts = run.getElementsByTagNameNS(W_NS, 't')
            if (texts.length !== 1) return { ok: false, reason: 'complex-run' }
            const children = elementChildren(run)
            for (let k = 0; k < children.length; k++) {
                const name = localName(children[k])
                if (name !== 'rPr' && name !== 't') return { ok: false, reason: 'complex-run' }
            }
            if (span.end <= from || span.start >= to) continue
            spans.push({ start: span.start, end: span.end, node: span.node, run: run })
        }
        if (!spans.length) return { ok: false, reason: 'no-span' }
        return { ok: true, model: model, spans: spans }
    }

    function canApplyRangeFont(paragraph, start, end) {
        return rangeFontCheck(paragraph, start, end).ok === true
    }

    function splitTextRun(run, textNode, offset) {
        const after = run.cloneNode(true)
        const afterT = after.getElementsByTagNameNS(W_NS, 't')[0]
        const value = textNode.textContent || ''
        afterT.textContent = value.slice(offset)
        preserveSpace(afterT)
        textNode.textContent = value.slice(0, offset)
        preserveSpace(textNode)
        run.parentNode.insertBefore(after, run.nextSibling)
        return after
    }

    // 区间字体：先校验，再按原始文本 offset 拆分 run；边界已对齐时不重复拆分（幂等）
    function applyRangeFont(paragraph, start, end, font, latinFont) {
        const check = rangeFontCheck(paragraph, start, end)
        if (!check.ok) return { applied: 0, split: 0, reason: check.reason }
        if (!font || !font.name) return { applied: 0, split: 0, reason: 'no-font' }
        let applied = 0
        let split = 0
        for (let i = 0; i < check.spans.length; i++) {
            const span = check.spans[i]
            const from = Math.max(Number(start), span.start) - span.start
            const to = Math.min(Number(end), span.end) - span.start
            const length = (span.node.textContent || '').length
            let run = span.run
            const node = span.node
            if (to < length) {
                splitTextRun(run, node, to)
                split++
            }
            if (from > 0) {
                run = splitTextRun(run, node, from)
                split++
            }
            const rPr = directChild(run, 'rPr')
            if (!rPr || !runPropsMatch(rPr, font, latinFont)) {
                setRunFont(run, font, latinFont)
                applied++
            }
        }
        return { applied: applied, split: split, reason: '' }
    }

    // 附件标识与标题之间的空行可以安全套用正文格式；含分页/分节/图片/域的段落不动
    function canFormatBlank(paragraph) {
        if (!paragraph) return false
        if (paragraphText(paragraph).replace(/[\r\u0007]/g, '').trim()) return false
        const pPr = directChild(paragraph, 'pPr')
        if (pPr) {
            const pageBreakBefore = directChild(pPr, 'pageBreakBefore')
            if (pageBreakBefore) {
                const val = attr(pageBreakBefore, 'val')
                if (val !== '0' && val !== 'false' && val !== 'off') return false
            }
        }
        const risky = ['br', 'sectPr', 'drawing', 'pict', 'object', 'fldChar', 'instrText',
            'fldSimple', 'sym', 'footnoteReference', 'endnoteReference', 'commentReference', 'hyperlink']
        for (let i = 0; i < risky.length; i++) {
            if (paragraph.getElementsByTagNameNS(W_NS, risky[i]).length) return false
        }
        return true
    }

    // 汇编空行复用判定：允许段前分页，其余与安全空段一致；避免“分页+空行”重复插入
    function canFormatCompileBlank(paragraph) {
        if (!paragraph) return false
        if (isInTable(paragraph) || isInTextBox(paragraph)) return false
        if (paragraphText(paragraph).replace(/[\r\u0007]/g, '').trim()) return false
        const risky = ['br', 'sectPr', 'drawing', 'pict', 'object', 'fldChar', 'instrText',
            'fldSimple', 'sym', 'footnoteReference', 'endnoteReference', 'commentReference',
            'hyperlink', 'bookmarkStart', 'bookmarkEnd']
        for (let i = 0; i < risky.length; i++) {
            if (paragraph.getElementsByTagNameNS(W_NS, risky[i]).length) return false
        }
        return true
    }

    function hasPageBreakBefore(paragraph) {
        const pPr = directChild(paragraph, 'pPr')
        if (!pPr) return false
        const flag = directChild(pPr, 'pageBreakBefore')
        if (!flag) return false
        const val = attr(flag, 'val')
        return val !== '0' && val !== 'false' && val !== 'off'
    }

    // 段落里带手动分页符或非连续分节符，下一个段落会另起一页
    function hasPageBreak(paragraph) {
        if (!paragraph) return false
        const breaks = paragraph.getElementsByTagNameNS ? paragraph.getElementsByTagNameNS(W_NS, 'br') : []
        for (let i = 0; i < breaks.length; i++) {
            if (attr(breaks[i], 'type') === 'page') return true
        }
        const sections = paragraph.getElementsByTagNameNS ? paragraph.getElementsByTagNameNS(W_NS, 'sectPr') : []
        for (let i = 0; i < sections.length; i++) {
            const types = sections[i].getElementsByTagNameNS(W_NS, 'type')
            const type = types.length ? attr(types[0], 'val') : ''
            if (type !== 'continuous' && type !== 'nextColumn') return true
        }
        return false
    }

    function insertBlankParagraphBefore(paragraph) {
        if (!paragraph || !paragraph.parentNode) return null
        const blank = create(paragraph, 'p')
        paragraph.parentNode.insertBefore(blank, paragraph)
        return blank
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
                    // 文本框内文字和修订删除内容不属于正文，改字体不能碰
                    if (isInTextBox(runs[i]) || isInDeletedRevision(runs[i])) continue
                    setRunFont(runs[i], font, latinFont)
                }
                // 段落标记跟随字体，避免段末残留大字把行高撑开（COM 的 Range.Font 会同步）
                const markRPr = directChild(pPr, 'rPr')
                if (!runPropsMatch(markRPr, font, latinFont)) {
                    applyRunProps(upsertChild(pPr, 'rPr', 34), font, latinFont)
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
                    const rule = format.lineSpacingRule
                    const ruleName = rule === 4 ? 'exact'
                        : rule === 3 ? 'atLeast' : 'auto'
                    setAttr(spacing, 'lineRule', ruleName)
                    // 只选了“单倍/1.5 倍/两倍”没给行距值时，WPS 自己会写 240/360/480；
                    // 固定值/最小值没给磅数时保持原值，不能擅自写成 12 磅
                    if (typeof format.lineSpacing !== 'number' && rule <= 2) {
                        setAttr(spacing, 'line', 240 + 120 * rule)
                    }
                }
            }
            if (typeof format.alignment === 'number' || typeof format.firstLineIndent === 'number' ||
                typeof format.leftIndent === 'number' || typeof format.rightIndent === 'number') {
                const ind = upsertChild(pPr, 'ind', 23)
                const hanging = typeof format.firstLineIndent === 'number' && format.firstLineIndent < 0
                if (hanging) {
                    // WPS 对 leftChars + hangingChars 的组合换算与 OOXML 口径不一致，
                    // 悬挂缩进统一按字号折算成 twips，渲染与 Word 口径一致。
                    const fontSize = font && typeof font.size === 'number' ? font.size : 16
                    const left = typeof format.leftIndent === 'number' ? Math.max(0, format.leftIndent) : 0
                    removeAttr(ind, 'leftChars')
                    removeAttr(ind, 'firstLineChars')
                    removeAttr(ind, 'hangingChars')
                    removeAttr(ind, 'firstLine')
                    setAttr(ind, 'left', String(Math.round(left * fontSize * 20)))
                    setAttr(ind, 'hanging', String(Math.round(-format.firstLineIndent * fontSize * 20)))
                } else {
                    setAttr(ind, 'leftChars', String(Math.round(
                        typeof format.leftIndent === 'number' ? Math.max(0, format.leftIndent) * 100 : 0)))
                    setAttr(ind, 'left', '0')
                    removeAttr(ind, 'hanging')
                    removeAttr(ind, 'hangingChars')
                    if (typeof format.firstLineIndent === 'number') {
                        removeAttr(ind, 'firstLine')
                        setAttr(ind, 'firstLineChars', String(Math.round(format.firstLineIndent * 100)))
                    }
                }
                if (typeof format.rightIndent === 'number') {
                    setAttr(ind, 'rightChars', String(Math.round(Math.max(0, format.rightIndent) * 100)))
                    setAttr(ind, 'right', '0')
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
            if (typeof format.pageBreakBefore === 'boolean') {
                const flag = upsertChild(pPr, 'pageBreakBefore', 4)
                setAttr(flag, 'val', format.pageBreakBefore ? '1' : '0')
            }
        } finally {
            changed = endChange()
        }
        return changed
    }

    function safeCount(doc, name) {
        try {
            const value = doc && doc[name]
            const count = value && value.Count
            return typeof count === 'number' ? count : 0
        } catch (e) {
            return 0
        }
    }

    function comStructureSnapshot(doc) {
        return {
            source: 'com',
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

    function structureCountsFromNode(node) {
        const counts = {
            source: 'xml', pict: 0, vmlShapes: 0, vmlImages: 0, objects: 0, formatChanges: 0,
            comments: 0, revisions: 0, fields: 0, inlineShapes: 0, shapes: 0,
            tables: 0, bookmarks: 0, hyperlinks: 0, sections: 0
        }
        const all = node.getElementsByTagName ? node.getElementsByTagName('*') : []
        for (let i = 0; i < all.length; i++) {
            const name = localName(all[i])
            if (name === 'commentReference') counts.comments++
            else if (name === 'ins' || name === 'del' || name === 'moveFrom' || name === 'moveTo') counts.revisions++
            else if (/^(?:rPr|pPr|sectPr|tblPr|tblPrEx|tblGrid|trPr|tcPr|numbering)Change$/.test(name) ||
                /^(?:cellIns|cellDel|cellMerge)$/.test(name)) counts.formatChanges++
            else if (name === 'pict') counts.pict++
            else if (name === 'object') counts.objects++
            else if (name === 'imagedata') counts.vmlImages++
            else if (all[i].namespaceURI === 'urn:schemas-microsoft-com:vml' &&
                /^(?:shape|group|rect|roundrect|line|oval|arc|curve|polyline|image)$/.test(name)) counts.vmlShapes++
            else if (name === 'fldSimple') counts.fields++
            else if (name === 'fldChar') {
                if (attr(all[i], 'fldCharType') === 'begin') counts.fields++
            }
            else if (name === 'inline') counts.inlineShapes++
            else if (name === 'anchor') counts.shapes++
            else if (name === 'tbl') counts.tables++
            else if (name === 'bookmarkStart') counts.bookmarks++
            else if (name === 'hyperlink') counts.hyperlinks++
            else if (name === 'sectPr') counts.sections++
        }
        return counts
    }

    // 结构快照：大文档上逐个取 9 个 COM 集合的 Count 每次要上百毫秒（写回前后合计 2~4 秒），
    // 直接从 WordOpenXML 文本里数结构标记只需几十毫秒（实测写完再读一次 17~236ms）。
    // 仅写入前允许改用 COM。写入后和撤销后必须沿用基线来源，避免比较两种不同口径的计数。
    function xmlStructureSnapshot(doc) {
        try {
            const raw = String((doc && doc.Content && doc.Content.WordOpenXML) || '')
            if (raw) {
                const parsed = parseXml(raw)
                let node = null
                if (localName(parsed.documentElement) === 'document') {
                    node = parsed.documentElement
                } else {
                    const part = findPackagePart(parsed)
                    if (part) node = elementChildren(directChild(part, 'xmlData'))[0] || null
                }
                if (node && localName(node) === 'document' && directChild(node, 'body')) {
                    return structureCountsFromNode(node)
                }
            }
        } catch (e) { }
        return null
    }

    function structureSnapshot(doc, baseline) {
        if (baseline && baseline.source === 'com') return comStructureSnapshot(doc)
        // 宿主刚完成写入时可能暂时读不到 XML，只重试一次，持续失败按校验失败处理。
        let snapshot = xmlStructureSnapshot(doc)
        if (!snapshot && baseline) snapshot = xmlStructureSnapshot(doc)
        if (!snapshot) return baseline ? null : comStructureSnapshot(doc)
        // 对旧式图形和格式修订补查相关集合，普通文档不做额外 COM 调用。
        const reference = baseline || snapshot
        if (reference.pict || reference.vmlShapes || reference.objects) {
            snapshot.hostShapes = safeCount(doc, 'Shapes')
            snapshot.hostInlineShapes = safeCount(doc, 'InlineShapes')
        }
        if (reference.formatChanges) snapshot.hostRevisions = safeCount(doc, 'Revisions')
        return snapshot
    }

    function sameStructure(before, after, allowRevisionGrowth) {
        if (!before || !after || before.source !== after.source) return false
        const keys = Object.keys(before)
        for (let i = 0; i < keys.length; i++) {
            if (allowRevisionGrowth && ['revisions', 'formatChanges', 'hostRevisions'].indexOf(keys[i]) >= 0) {
                if (after[keys[i]] < before[keys[i]]) return false
                continue
            }
            if (before[keys[i]] !== after[keys[i]]) return false
        }
        return true
    }

    // 段落级文本归一：去掉段末/单元格标记，保留软换行、制表符和普通文本
    function normalizeParagraphText(value) {
        let text = String(value === null || value === undefined ? '' : value)
        text = text.replace(/\r\u0007/g, '')
        text = text.replace(/[\r\u0007]+$/g, '')
        text = text.replace(/\u2011/g, '-')
        text = text.replace(/\r/g, '\n').replace(/\v/g, '\n').replace(/\f/g, '\n')
        return text
    }

    // 整篇文本因表格单元格标记差一个换行时，用段落级比对兜底；
    // 只在整篇比对失败且文档含表格时调用，避免正常写回付出 2101 次 COM 读取。
    function paragraphTextsMatch(doc, session, expectedCount) {
        if (!session) return false
        const items = paragraphStream(session.documentNode, true)
        if (!expectedCount || items.length !== expectedCount) return false
        let actualCount = 0
        try { actualCount = Number(doc.Paragraphs.Count) || 0 } catch (e) { return false }
        if (actualCount !== items.length) return false
        for (let i = 0; i < items.length; i++) {
            let actual = ''
            try { actual = doc.Paragraphs.Item(i + 1).Range.Text } catch (e) { return false }
            const expected = items[i] ? normalizeParagraphText(paragraphText(items[i])) : ''
            if (normalizeParagraphText(actual) !== expected) return false
        }
        return true
    }

    function ensureRestored(doc, beforeComText, beforeCount, beforeStructure, reason, api, started, formatBefore, formatSample, options) {
        const opts = options || {}
        function restored() {
            try {
                const count = Number(doc.Paragraphs.Count) || 0
                const text = normalizeText(doc.Content.Text)
                const structure = structureSnapshot(doc, beforeStructure)
                if (count !== beforeCount || text !== beforeComText ||
                    !sameStructure(beforeStructure, structure, false)) return false
                if (formatBefore && !sameFormat(formatBefore, captureFormatSample(doc, formatSample))) return false
                return true
            } catch (e) {
                return false
            }
        }
        if (restored()) return
        // 调用方统一管理撤销时不能在这里单独 Undo，否则会连带撤销合并内容或打断外层记录
        if (opts.managedUndo) {
            if (api.perfLog) api.perfLog('XML写回需整体回滚', Date.now() - started, reason)
            const error = new Error('XML 写回失败，需整体回滚：' + reason)
            error.fatal = true
            error.xmlWriteFailed = true
            throw error
        }
        try { doc.Undo() } catch (e) { }
        if (restored()) return
        if (api.perfLog) api.perfLog('XML写回回滚失败', Date.now() - started, reason)
        const error = new Error('XML 写回失败且撤销未能恢复原文档：' + reason)
        error.fatal = true
        throw error
    }

    function safeValue(object, name) {
        if (!object) return ''
        try {
            const value = object[name]
            if (value === null || value === undefined) return ''
            if (typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean') return value
            return String(value)
        } catch (e) {
            return ''
        }
    }

    // 格式抽样是保护性自检，每个属性读一次都要跨 WPS 桥（几十到上百毫秒），
    // 文字清理也要保护加粗、斜体及段前后间距，复用每个样本的字体和段落格式对象。
    // 超长文档上抽样封顶 3 段（首/中/尾），避免检查比写回本身还慢。
    const FORMAT_SAMPLE_BIG_DOC = 800
    function captureFormatSample(doc, count) {
        let total = 0
        try { total = Number(doc.Paragraphs.Count) || 0 } catch (e) { return [] }
        if (!total) return []
        let size = Math.max(1, Math.min(Number(count) || 8, total))
        if (total > FORMAT_SAMPLE_BIG_DOC) size = Math.min(size, 3)
        const indexes = []
        for (let i = 0; i < size; i++) {
            const index = size === 1 ? 1 : 1 + Math.round(i * (total - 1) / (size - 1))
            if (indexes.indexOf(index) < 0) indexes.push(index)
        }
        const sample = []
        for (let i = 0; i < indexes.length; i++) {
            let paragraph = null
            try { paragraph = doc.Paragraphs.Item(indexes[i]) } catch (e) { paragraph = null }
            const range = paragraph && paragraph.Range
            const font = range ? range.Font : null
            const format = (paragraph && (paragraph.Format || (range && range.ParagraphFormat))) || null
            sample.push({
                index: indexes[i],
                font: [safeValue(font, 'Name'), safeValue(font, 'NameFarEast'), safeValue(font, 'Size'),
                    safeValue(font, 'Bold'), safeValue(font, 'Italic')],
                paragraph: [
                    safeValue(format, 'Alignment'), safeValue(format, 'FirstLineIndent'),
                    safeValue(paragraph, 'OutlineLevel') || safeValue(format, 'OutlineLevel'),
                    safeValue(format, 'SpaceBefore'), safeValue(format, 'SpaceAfter')
                ]
            })
        }
        return sample
    }

    function sameFormat(before, after) {
        return JSON.stringify(before) === JSON.stringify(after)
    }

    // Content.InsertXML 末尾补出来的空段落才允许删；段内有图形、域、书签、超链接、制表符、表格或分节标记时
    // 一律不动，避免把落在末段的可见内容一起删掉。
    function trailingParagraphEmpty(paragraph) {
        if (!paragraph || !paragraph.Range) return false
        const range = paragraph.Range
        const raw = String(range.Text || '')
        // 先看文字（一次读取）：有正文就不是空段，省下后面 5 次集合计数（大文档上每次上百毫秒）
        if (/[\f\v]/.test(raw)) return false
        if (raw.replace(/[\s\r\u0007\u3000]/g, '')) return false
        const counts = [
            function () { return Number(range.InlineShapes.Count) || 0 },
            function () { return Number(range.ShapeRange.Count) || 0 },
            function () { return Number(range.Fields.Count) || 0 },
            function () { return Number(range.Bookmarks.Count) || 0 },
            function () { return Number(range.Hyperlinks.Count) || 0 }
        ]
        for (let i = 0; i < counts.length; i++) {
            let count
            try { count = counts[i]() } catch (e) { continue }
            if (count > 0) return false
        }
        try { if (range.Information(12)) return false } catch (e) { }
        return true
    }

    function write(session, expectedText, options) {
        const opts = options || {}
        if (opts.skipIfUnchanged && session && session.dirty === false) {
            return { skipped: true, beforeCount: null, afterCount: null, structure: null, timing: { totalMs: 0 } }
        }
        const api = global.GwApi
        const doc = api.getDocument()
        const managedUndo = opts.undo === false
        const restoreOpts = { managedUndo: managedUndo }
        const writeStarted = Date.now()
        const beforeCount = Number(doc.Paragraphs.Count) || 0
        const beforeComText = normalizeText(doc.Content.Text)
        const beforeText = normalizeText(typeof expectedText === 'string' ? expectedText : beforeComText)
        const trackBefore = typeof doc.TrackRevisions === 'boolean' ? doc.TrackRevisions : null
        if (trackBefore === true && !opts.allowTrackChanges) {
            if (api.perfLog) api.perfLog('XML写回跳过', 0, '修订跟踪已开启')
            throw new Error('修订跟踪已开启，XML 写回跳过')
        }
        const domNow = modelParagraphCount(session.documentNode)
        const domBefore = typeof session.paragraphsBefore === 'number' ? session.paragraphsBefore : domNow
        const expectedParagraphs = beforeCount + (domNow - domBefore)
        const snapshotStart = Date.now()
        const beforeStructure = structureSnapshot(doc)
        const snapshotBeforeMs = Date.now() - snapshotStart
        const formatStart = Date.now()
        const formatBefore = opts.formatSample ? captureFormatSample(doc, opts.formatSample) : null
        const formatBeforeMs = Date.now() - formatStart

        function fail(reason, detail) {
            if (api.perfLog) {
                api.perfLog('XML写回校验失败', Date.now() - writeStarted,
                    reason + (detail ? ' ' + detail : ''))
            }
            // 只有确认 Undo 已恢复原文档，才允许调用方回退旧路径；
            // 撤销失败会抛出 fatal，由上层停止并提示，不能在已写入的文档上继续排版。
            ensureRestored(doc, beforeComText, beforeCount, beforeStructure, reason, api, writeStarted,
                formatBefore, opts.formatSample, restoreOpts)
            throw new Error(reason)
        }

        try {
            const serializeStart = Date.now()
            const xml = serialize(session)
            const serializeMs = Date.now() - serializeStart
            const insertStart = Date.now()
            try {
                api.getDocument().Content.InsertXML(xml)
            } catch (e) {
                ensureRestored(doc, beforeComText, beforeCount, beforeStructure,
                    'insert:' + ((e && e.message) || e), api, writeStarted,
                    formatBefore, opts.formatSample, restoreOpts)
                if (api.perfLog) api.perfLog('XML写回失败', Date.now() - writeStarted, 'insert:' + ((e && e.message) || e))
                throw e
            }
            const insertMs = Date.now() - insertStart
            const countStart = Date.now()
            let afterCountNow = Number(doc.Paragraphs.Count) || 0
            // Content.InsertXML 有时会在正文末尾补一个空段落；按 DOM 期望段数精确对齐，
            // 不能再用 beforeCount+1，否则删空行、清理等减少段落的操作会漏删。
            if (afterCountNow === expectedParagraphs + 1) {
                try {
                    const last = doc.Paragraphs.Item(afterCountNow)
                    if (trailingParagraphEmpty(last)) {
                        last.Range.Delete()
                        afterCountNow = Number(doc.Paragraphs.Count) || 0
                    }
                } catch (ignore) { }
            }
            const countMs = Date.now() - countStart
            if (afterCountNow !== expectedParagraphs) {
                fail('XML 写回后段落数不一致', 'expected=' + expectedParagraphs + ' after=' + afterCountNow)
            }
            const textStart = Date.now()
            const afterText = normalizeText(doc.Content.Text)
            const textMs = Date.now() - textStart
            let paragraphMatched = false
            if (beforeText !== afterText) {
                if (beforeStructure.tables > 0 && beforeText === normalizeText(fullText(session))) {
                    paragraphMatched = paragraphTextsMatch(doc, session, expectedParagraphs)
                }
                if (!paragraphMatched) {
                    fail('XML 写回后文本校验不一致',
                        'before=' + beforeText.length + ' after=' + afterText.length +
                        ' check=' + firstDiff(beforeText, afterText))
                }
                if (api.perfLog) api.perfLog('XML写回文本按段落匹配', 0, 'tables=' + beforeStructure.tables)
            }
            const snapshotAfterStart = Date.now()
            const afterStructure = structureSnapshot(doc, beforeStructure)
            const snapshotAfterMs = Date.now() - snapshotAfterStart
            if (!afterStructure) fail('XML 写回后无法读取结构快照')
            if (!sameStructure(beforeStructure, afterStructure, opts.allowTrackChanges === true)) {
                fail('XML 写回后结构校验不一致',
                    'before=' + JSON.stringify(beforeStructure) + ' after=' + JSON.stringify(afterStructure))
            }
            let formatAfter = null
            let formatAfterMs = 0
            if (formatBefore) {
                const sampleStart = Date.now()
                formatAfter = captureFormatSample(doc, opts.formatSample)
                formatAfterMs = Date.now() - sampleStart
                if (!sameFormat(formatBefore, formatAfter)) {
                    fail('XML 写回后格式抽样不一致')
                }
            }
            const afterCount = Number(doc.Paragraphs.Count) || 0
            const totalMs = Date.now() - writeStarted
            if (api.perfLog) {
                api.perfLog('XML写回', totalMs,
                    'xml=' + xml.length + ' insert=' + insertMs + ' serialize=' + serializeMs +
                    ' snap=' + (snapshotBeforeMs + snapshotAfterMs) +
                    ' count=' + countMs + ' text=' + textMs +
                    ' format=' + (formatBeforeMs + formatAfterMs) +
                    ' parse=' + (session.parseMode || 'package') +
                    ' paras=' + beforeCount + '->' + afterCount + ' expected=' + expectedParagraphs +
                    ' textMatch=' + (paragraphMatched ? 'paragraph' : 'exact') +
                    ' track=' + (opts.allowTrackChanges ? 'keep' : trackBefore ? 'off' : 'on') +
                    ' struct=' + JSON.stringify(afterStructure) +
                    (formatBefore ? ' fmt=' + JSON.stringify(formatAfter) : ''))
            }
            return {
                beforeCount: beforeCount,
                afterCount: afterCount,
                expectedParagraphs: expectedParagraphs,
                structure: afterStructure,
                textMatch: paragraphMatched ? 'paragraph' : 'exact',
                formatChecked: !!formatBefore,
                timing: {
                    totalMs: totalMs,
                    serializeMs: serializeMs,
                    insertMs: insertMs,
                    snapshotMs: snapshotBeforeMs + snapshotAfterMs,
                    countMs: countMs,
                    textMs: textMs,
                    formatMs: formatBeforeMs + formatAfterMs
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
        isImageParagraph: isImageParagraph,
        textNodes: textNodes,
        transformText: transformText,
        rewriteRuns: rewriteRuns,
        remapFonts: remapFonts,
        repairCjkHint: repairCjkHint,
        fullText: fullText,
        normalizeText: normalizeText,
        hasNumbering: hasNumbering,
        hasRiskyMarkup: hasRiskyMarkup,
        complexFieldTypes: complexFieldTypes,
        effectiveOutlineLevel: effectiveOutlineLevel,
        getStyleInfo: getStyleInfo,
        captureFormatSample: captureFormatSample,
        paragraphAlignment: paragraphAlignment,
        paragraphFirstLineIndent: paragraphFirstLineIndent,
        paragraphFontInfo: paragraphFontInfo,
        findTocCandidates: findTocCandidates,
        applyParagraph: applyParagraph,
        canApplyRangeFont: canApplyRangeFont,
        applyRangeFont: applyRangeFont,
        canFormatBlank: canFormatBlank,
        canFormatCompileBlank: canFormatCompileBlank,
        hasPageBreakBefore: hasPageBreakBefore,
        hasPageBreak: hasPageBreak,
        insertBlankParagraphBefore: insertBlankParagraphBefore,
        removeNumbering: removeNumbering,
        isInTable: isInTable,
        isInTextBox: isInTextBox,
        isInRevision: isInRevision,
        isTabStop: isTabStop,
        modelParagraphCount: modelParagraphCount,
        paragraphStream: paragraphStream,
        localName: localName,
        descendants: descendants,
        getAttr: attr,
        markDirty: function (session) { if (session) session.dirty = true },
        isDirty: function (session) { return !!(session && session.dirty) },
        isFatalError: function (e) { return !!(e && e.fatal) },
        W_NS: W_NS
    }
    try {
        if (global.GwApi && global.GwApi.perfLog) global.GwApi.perfLog('XML模块加载', 0)
    } catch (e) { }
})(window)
