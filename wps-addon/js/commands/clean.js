(function (global) {
    const api = global.GwApi
    let batchDepth = 0
    let suppressConfirm = false

    function confirmIf(question) {
        return suppressConfirm || confirm(question)
    }

    function bulk(name, action) {
        if (batchDepth > 0) {
            action()
            return
        }
        api.withBulk(name, action)
    }

    function notify(message) {
        if (batchDepth > 0) return
        api.notify(message)
    }

    function isChineseChar(ch) {
        return /[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]/.test(ch)
    }

    function isLatinChar(ch) {
        return /[A-Za-z]/.test(ch)
    }

    function isSpaceChar(ch) {
        return ch === ' ' || ch === '\u3000'
    }

    // 段落级文字改写：优先走 XML；跨 run 或写回失败时返回 null，交给原来的 Range/Find 路径。
    function runXmlRewrite(name, planner, formatSample) {
        const xml = global.GwDocXml
        if (!xml || typeof xml.open !== 'function' || typeof xml.rewriteRuns !== 'function') return null
        if (api.hasSelection(api.getSelection())) return null
        try {
            const doc = api.getDocument()
            if (doc.TrackRevisions === true) return null
            const session = xml.open()
            if (xml.hasRiskyMarkup(session, { allowComments: true, allowDrawings: true })) return null
            const result = xml.rewriteRuns(session, planner)
            if (result.crossRun) return null
            if (!result.count) return 0
            const expected = xml.fullText(session.documentNode)
            xml.markDirty(session)
            api.withBulk(name, function () {
                xml.write(session, expected, { formatSample: formatSample == null ? 5 : formatSample })
            })
            if (api.perfLog) api.perfLog('文字规范XML', 0, name + '=' + result.count)
            return result.count
        } catch (e) {
            if (e && e.fatal) throw e
            if (api.perfLog) api.perfLog('文字规范XML回退', 0, 'exception:' + ((e && e.message) || e))
            return null
        }
    }

    function runLongTask(title, action, options) {
        if (batchDepth > 0 || typeof api.runTask !== 'function') return action({ update: function () { } })
        return api.runTask(Object.assign({
            title: title,
            delay: 0,
            cancelable: false,
            doneText: title + '完成',
            work: action
        }, options || {}))
    }

    function runBatch(actions) {
        if (!actions || !actions.length) {
            return { done: 0, failed: 0, errors: [], timings: [], totalMs: 0 }
        }
        const xmlResult = runBatchXml(actions)
        if (xmlResult) return xmlResult
        batchDepth++
        suppressConfirm = true
        let done = 0
        const errors = []
        const timings = []
        const started = Date.now()
        try {
            api.withBulk('批量清理', function () {
                actions.forEach(function (name) {
                    const fn = global.GwClean && global.GwClean[name]
                    const itemStart = Date.now()
                    if (typeof fn !== 'function') {
                        errors.push({ name: name, message: '当前版本不支持该清理项' })
                        timings.push({ name: name, ms: 0, failed: true })
                        return
                    }
                    try {
                        fn()
                        done++
                        timings.push({ name: name, ms: Date.now() - itemStart })
                    } catch (e) {
                        console.warn('清理失败', name, e)
                        errors.push({ name: name, message: e && e.message ? e.message : String(e) })
                        timings.push({ name: name, ms: Date.now() - itemStart, failed: true })
                        // 文档恢复失败等致命错误必须中断，不能继续改后面的内容
                        if (e && e.fatal) throw e
                    }
                })
            })
        } finally {
            suppressConfirm = false
            batchDepth--
        }
        const totalMs = Date.now() - started
        if (api.perfLog) {
            api.perfLog('清理向导', totalMs, done + '项成功/' + errors.length + '项失败')
            if (timings.length) {
                api.perfLog('清理向导明细', totalMs, timings.map(function (item) {
                    return item.name + '=' + item.ms + (item.failed ? '!' : '')
                }).join(' '))
            }
        }
        return { done: done, failed: errors.length, errors: errors, timings: timings, totalMs: totalMs }
    }

    const XML_BATCH_ACTIONS = {
        removeAllSpaces: true,
        removeParagraphLeadingSpaces: true,
        removeEmptyLines: true,
        removePageBreaks: true,
        removeBlankPages: true,
        removeHyperlinks: true,
        punctuationToChinese: true,
        punctuationToEnglish: true
    }

    // 只有纯文本改写才适合前后抽样比对格式；删段、删符等结构类动作段落索引会变。
    const TEXT_FORMAT_ACTIONS = /^(removeAllSpaces|removeParagraphLeadingSpaces|punctuationToChinese|punctuationToEnglish)$/

    function removeXmlNode(node) {
        try {
            if (node && node.parentNode) node.parentNode.removeChild(node)
        } catch (e) { }
    }

    function removeAllSpacesXml(session) {
        const xml = global.GwDocXml
        let count = 0
        const nodes = xml.textNodes(session.documentNode)
        for (let i = 0; i < nodes.length; i++) {
            const oldText = nodes[i].textContent || ''
            const nextText = oldText.replace(/[ \t\u3000\u00a0]/g, '')
            if (nextText !== oldText) {
                count += oldText.length - nextText.length
                nodes[i].textContent = nextText
            }
        }
        const tabs = xml.descendants(session.documentNode, 'tab')
        for (let i = tabs.length - 1; i >= 0; i--) {
            const tab = tabs[i]
            // 制表位定义和文本框内的制表符不是正文空白，删掉会破坏缩进和版头
            if (xml.isTabStop(tab) || xml.isInTextBox(tab)) continue
            removeXmlNode(tab)
            count++
        }
        return count
    }

    function removeParagraphLeadingSpacesXml(session) {
        const xml = global.GwDocXml
        const paragraphs = xml.paragraphs(session, true)
        let count = 0
        for (let i = 0; i < paragraphs.length; i++) {
            const paragraph = paragraphs[i]
            const text = xml.paragraphText(paragraph)
            const match = text.match(/^[ \t\u3000]+/)
            if (!match) continue
            // 段首制表符在 XML 里是独立节点，交给旧路径，避免少删/错删
            if (match[0].indexOf('\t') >= 0) return null
            const nodes = xml.textNodes(paragraph)
            if (!nodes.length) return null
            const firstText = nodes[0].textContent || ''
            if (firstText.indexOf(match[0]) !== 0) return null
            nodes[0].textContent = firstText.slice(match[0].length)
            count++
        }
        return count
    }

    const PROTECTED_PARAGRAPH_NODES = [
        'sectPr', 'drawing', 'pict', 'object', 'sym', 'sdt', 'customXml',
        'pBdr', 'shd', 'framePr', 'numPr',
        'bookmarkStart', 'bookmarkEnd',
        'commentRangeStart', 'commentRangeEnd', 'commentReference',
        'footnoteReference', 'endnoteReference'
    ]

    function paragraphHasProtectedContent(xml, paragraph) {
        for (let i = 0; i < PROTECTED_PARAGRAPH_NODES.length; i++) {
            if (xml.descendants(paragraph, PROTECTED_PARAGRAPH_NODES[i]).length) return true
        }
        return false
    }

    function removeEmptyLinesXml(session) {
        const xml = global.GwDocXml
        const paragraphs = xml.paragraphs(session, true)
        const last = paragraphs.length ? paragraphs[paragraphs.length - 1] : null
        let count = 0
        for (let i = paragraphs.length - 1; i >= 0; i--) {
            const paragraph = paragraphs[i]
            if (paragraph === last || xml.isInTable(paragraph)) continue
            const text = xml.paragraphText(paragraph).replace(/[\s\u3000\r\u0007]/g, '')
            if (text) continue
            const breaks = xml.descendants(paragraph, 'br')
            const tabs = xml.descendants(paragraph, 'tab')
            const crs = xml.descendants(paragraph, 'cr')
            if (breaks.length || tabs.length || crs.length) continue
            // 空段落可能承载分节符、图片、书签、批注锚点等，删段前必须排除
            if (paragraphHasProtectedContent(xml, paragraph)) continue
            removeXmlNode(paragraph)
            count++
        }
        return count
    }

    function paragraphHasVisibleContent(xml, paragraph) {
        // 先看文字：绝大多数正文段落一次 paragraphText 就能判定，
        // 不必为每个段落都扫一遍受保护节点。
        const text = xml.paragraphText(paragraph).replace(/[\s\u3000\r\u0007]/g, '')
        if (text) return true
        if (paragraphHasProtectedContent(xml, paragraph)) return true
        // 手动换行、分栏符、制表符和回车符本身占可见位置，不能把承载它们的段落当空段删掉；
        // 分页符由 removeBlankPagesXml 自己处理，不能在这里当成正文内容。
        const breaks = xml.descendants(paragraph, 'br')
        for (let i = 0; i < breaks.length; i++) {
            if (xml.getAttr(breaks[i], 'type') !== 'page') return true
        }
        const tabs = xml.descendants(paragraph, 'tab')
        for (let i = 0; i < tabs.length; i++) {
            if (!xml.isTabStop(tabs[i])) return true
        }
        if (xml.descendants(paragraph, 'cr').length) return true
        // 域、修订内容即使没有可见文字也不能跟着空段落删掉
        const nodes = ['fldChar', 'instrText', 'fldSimple', 'ins', 'del', 'moveFrom', 'moveTo']
        for (let i = 0; i < nodes.length; i++) {
            if (xml.descendants(paragraph, nodes[i]).length) return true
        }
        return false
    }

    function paragraphPageBreaks(xml, paragraph) {
        const list = []
        const breaks = xml.descendants(paragraph, 'br')
        for (let i = 0; i < breaks.length; i++) {
            if (xml.getAttr(breaks[i], 'type') !== 'page') continue
            // 文本框里的分页符不属于当前段落，不能跟着删
            let node = breaks[i].parentNode
            let owned = true
            while (node && node !== paragraph) {
                if (node.nodeType === 1 && xml.localName(node) === 'p') {
                    owned = false
                    break
                }
                node = node.parentNode
            }
            if (owned && node === paragraph) list.push(breaks[i])
        }
        return list
    }

    // 只删前后都没有正文内容的分页符：连续分页符、文末分页符；
    // 单个分页符后面只要还有内容就保留，避免把正文页合并。
    function removeBlankPagesXml(session) {
        const xml = global.GwDocXml
        const bodies = xml.descendants(session.documentNode, 'body')
        const body = bodies.length ? bodies[0] : null
        if (!body) return null

        const children = []
        for (let i = 0; i < body.childNodes.length; i++) {
            if (body.childNodes[i].nodeType === 1) children.push(body.childNodes[i])
        }
        let lastParagraph = null
        for (let i = children.length - 1; i >= 0; i--) {
            if (xml.localName(children[i]) === 'p') {
                lastParagraph = children[i]
                break
            }
        }

        const tokens = []
        children.forEach(function (node) {
            const name = xml.localName(node)
            if (name === 'sectPr') return
            if (name !== 'p') {
                tokens.push({ kind: 'content', node: node })
                return
            }
            if (xml.descendants(node, 'sectPr').length) {
                tokens.push({ kind: 'boundary', node: node })
                return
            }
            if (paragraphHasVisibleContent(xml, node)) {
                tokens.push({ kind: 'content', node: node })
                return
            }
            const breaks = paragraphPageBreaks(xml, node)
            if (!breaks.length) {
                tokens.push({ kind: 'blank', node: node })
                return
            }
            for (let i = 0; i < breaks.length; i++) {
                tokens.push({ kind: 'break', node: breaks[i], paragraph: node })
            }
        })

        let count = 0
        const breakParagraphs = []
        function removeToken(token) {
            if (token.kind === 'break') {
                if (!token.node || !token.node.parentNode) return
                removeXmlNode(token.node)
                if (token.node.parentNode) return
                token.removed = true
                if (breakParagraphs.indexOf(token.paragraph) < 0) breakParagraphs.push(token.paragraph)
                count++
                return
            }
            if (token.kind !== 'blank' || token.node === lastParagraph) return
            if (!token.node || !token.node.parentNode) return
            removeXmlNode(token.node)
            if (token.node.parentNode) return
            token.removed = true
            count++
        }

        // 文档开头就是分页符时，第一页必然是空白页；后面确实有正文才清理，
        // 避免把开头有意留白、或分节符前的空白当成空白页。
        let firstContent = -1
        for (let i = 0; i < tokens.length; i++) {
            if (tokens[i].kind === 'content' || tokens[i].kind === 'boundary') {
                firstContent = i
                break
            }
        }
        if (firstContent > 0 && tokens[firstContent].kind === 'content') {
            let hasBreak = false
            for (let i = 0; i < firstContent; i++) {
                if (tokens[i].kind === 'break') {
                    hasBreak = true
                    break
                }
            }
            if (hasBreak) {
                for (let i = 0; i < firstContent; i++) removeToken(tokens[i])
            }
        }

        let i = 0
        while (i < tokens.length) {
            if (tokens[i].kind !== 'break') {
                i++
                continue
            }
            let j = i
            let lastBreak = -1
            while (j < tokens.length && (tokens[j].kind === 'break' || tokens[j].kind === 'blank')) {
                if (tokens[j].kind === 'break') lastBreak = j
                j++
            }
            const next = j < tokens.length ? tokens[j].kind : 'end'
            if (next === 'end') {
                // 文末的连续分页符全部是多余空白页
                for (let k = i; k < j; k++) removeToken(tokens[k])
            } else if (next === 'content' && lastBreak > i) {
                // 最后一个分页符才是正文页的起点，前面的都属于空白页
                for (let k = i; k < lastBreak; k++) removeToken(tokens[k])
            }
            i = j
        }

        // 从文末往前清空段落；跳过 Word 必须保留的最后一个段落标记，
        // 也跳过前面已经删掉的分页符，才能继续清到它前面的空段落。
        let end = tokens.length - 1
        while (end >= 0) {
            const token = tokens[end]
            if (token.removed) {
                end--
                continue
            }
            if (token.kind === 'blank' && token.node === lastParagraph) {
                end--
                continue
            }
            if (token.kind !== 'blank') break
            removeToken(token)
            if (!token.removed) break
            end--
        }

        breakParagraphs.forEach(function (paragraph) {
            if (paragraph === lastParagraph) return
            if (paragraphHasVisibleContent(xml, paragraph)) return
            if (paragraphPageBreaks(xml, paragraph).length) return
            if (paragraphHasProtectedContent(xml, paragraph)) return
            removeXmlNode(paragraph)
            count++
        })

        return count
    }

    function removePageBreaksXml(session) {
        const xml = global.GwDocXml
        const breaks = xml.descendants(session.documentNode, 'br')
        let count = 0
        for (let i = breaks.length - 1; i >= 0; i--) {
            if (xml.getAttr(breaks[i], 'type') !== 'page') continue
            // 与 COM 的 ^m 保持一致：只查主正文，文本框和嵌套段落里的分页符不动。
            // 文本框里的段落会形成“外层 p + 内层 p”，这里按最近段落之外是否还有祖先段落判断。
            if (xml.isInTextBox(breaks[i])) continue
            let parent = breaks[i].parentNode
            let paragraphDepth = 0
            while (parent && parent !== session.documentNode) {
                if (parent.nodeType === 1 && xml.localName(parent) === 'p') paragraphDepth++
                if (paragraphDepth > 1) break
                parent = parent.parentNode
            }
            if (paragraphDepth > 1) continue
            removeXmlNode(breaks[i])
            count++
        }
        return count
    }

    function removeHyperlinksXml(session) {
        const xml = global.GwDocXml
        const links = xml.descendants(session.documentNode, 'hyperlink')
        let count = 0
        for (let i = links.length - 1; i >= 0; i--) {
            const link = links[i]
            const parent = link.parentNode
            if (!parent) continue
            while (link.firstChild) parent.insertBefore(link.firstChild, link)
            parent.removeChild(link)
            count++
        }
        return count
    }

    // 按段落拼出可编辑文本，同时记录每个 w:t 的区间。用于判断标点候选是否跨 run：
    // transformText 只逐 w:t 处理，跨 run 的 ".", "——", "……" 需要回退 COM Find 才能看到。
    function editableRunModel(xml, paragraph) {
        let text = ''
        const spans = []
        function visit(node) {
            if (!node || node.nodeType !== 1) return
            if (xml.isInTextBox(node)) return
            const name = xml.localName(node)
            if (name === 'txbxContent' || name === 'ins' || name === 'del' ||
                name === 'moveFrom' || name === 'moveTo' || name === 'fldSimple') return
            if (name === 't') {
                const value = node.textContent || ''
                if (value) spans.push({ start: text.length, end: text.length + value.length })
                text += value
                return
            }
            if (name === 'tab') {
                if (!xml.isTabStop(node)) text += '\t'
                return
            }
            if (name === 'br' || name === 'cr') {
                text += '\n'
                return
            }
            if (name === 'noBreakHyphen') {
                text += '-'
                return
            }
            for (let i = 0; i < node.childNodes.length; i++) visit(node.childNodes[i])
        }
        visit(paragraph)
        return { text: text, spans: spans }
    }

    function sameRunSegment(owner, start, end) {
        if (start < 0 || end > owner.length || start >= end) return false
        const segment = owner[start]
        if (segment < 0) return false
        for (let i = start + 1; i < end; i++) {
            if (owner[i] !== segment) return false
        }
        return true
    }

    function modelHasCrossRunPunctuation(model, kind) {
        const owner = []
        for (let i = 0; i < model.text.length; i++) owner.push(-1)
        model.spans.forEach(function (span, index) {
            for (let i = span.start; i < span.end; i++) owner[i] = index
        })
        if (kind === 'chinese') {
            // 与 XML 里的 ([^0-9])\.([^0-9]) 对齐，但段末句点也要考虑：COM 的通配符
            // 能把“完成.”（跨 run 或句末）换成“完成。”，XML 逐 w:t 看不到。
            for (let i = 0; i < model.text.length; i++) {
                if (model.text.charAt(i) !== '.') continue
                if (i === 0) continue
                const before = model.text.charAt(i - 1)
                const after = i + 1 < model.text.length ? model.text.charAt(i + 1) : ''
                if (before >= '0' && before <= '9') continue
                if (after && after >= '0' && after <= '9') continue
                if (i + 1 >= model.text.length || !sameRunSegment(owner, i - 1, i + 2)) return true
            }
            return false
        }
        const pairs = ['——', '……']
        for (let p = 0; p < pairs.length; p++) {
            const needle = pairs[p]
            let index = model.text.indexOf(needle)
            while (index >= 0) {
                if (!sameRunSegment(owner, index, index + needle.length)) return true
                index = model.text.indexOf(needle, index + 1)
            }
        }
        return false
    }

    function sessionHasCrossRunPunctuation(session, kind) {
        const xml = global.GwDocXml
        const paragraphs = xml.paragraphs(session, true)
        for (let i = 0; i < paragraphs.length; i++) {
            const paragraph = paragraphs[i]
            if (!paragraph) continue
            const model = editableRunModel(xml, paragraph)
            if (!model.text) continue
            if (modelHasCrossRunPunctuation(model, kind)) return true
        }
        // transformText 也会处理主文档里的文本框之外的 w:t；表格已包含在 paragraphs 中
        return false
    }

    function punctuationToChineseXml(session) {
        const xml = global.GwDocXml
        if (sessionHasCrossRunPunctuation(session, 'chinese')) return null
        const pairs = [
            [',', '，'], [';', '；'], [':', '：'], ['?', '？'], ['!', '！'],
            ['~', '～'], ['(', '（'], [')', '）'], ['[', '［'], [']', '］']
        ]
        const result = xml.transformText(session, function (text) {
            let next = text
            let count = 0
            for (let pass = 0; pass < 2; pass++) {
                next = next.replace(/([^0-9])\.([^0-9])/g, function (all, before, after) {
                    count++
                    return before + '。' + after
                })
            }
            for (let i = 0; i < pairs.length; i++) {
                const pair = pairs[i]
                if (next.indexOf(pair[0]) < 0) continue
                const parts = next.split(pair[0])
                count += parts.length - 1
                next = parts.join(pair[1])
            }
            return { text: next, count: count }
        })
        if (!result.count) {
            // 域、修订已在 hasRiskyMarkup 阶段整篇回退；文本框不属于主文档查找范围，
            // 旧路径同样不会改框内标点。这里直接返回 0，避免 "1."、小数、URL 里
            // 的英文句点把常见公文误判成“还有标点”而白跑 12 趟 Find。
            return 0
        }
        return result.count
    }

    function punctuationToEnglishXmlBatch(session) {
        const xml = global.GwDocXml
        if (sessionHasCrossRunPunctuation(session, 'english')) return null
        const pairs = [
            ['，', ','], ['。', '.'], ['；', ';'], ['：', ':'], ['？', '?'], ['！', '!'],
            ['（', '('], ['）', ')'], ['【', '['], ['】', ']'], ['［', '['], ['］', ']'],
            ['“', '"'], ['”', '"'], ['‘', "'"], ['’', "'"],
            ['——', '--'], ['—', '-'], ['……', '...'], ['～', '~'], ['、', ',']
        ]
        const result = xml.transformText(session, function (text) {
            let next = text
            let count = 0
            pairs.forEach(function (pair) {
                if (next.indexOf(pair[0]) < 0) return
                const parts = next.split(pair[0])
                count += parts.length - 1
                next = parts.join(pair[1])
            })
            return { text: next, count: count }
        })
        return result.changes ? result.count : 0
    }

    function applyXmlCleanAction(session, name) {
        if (name === 'removeAllSpaces') return removeAllSpacesXml(session)
        if (name === 'removeParagraphLeadingSpaces') return removeParagraphLeadingSpacesXml(session)
        if (name === 'removeEmptyLines') return removeEmptyLinesXml(session)
        if (name === 'removePageBreaks') return removePageBreaksXml(session)
        if (name === 'removeBlankPages') return removeBlankPagesXml(session)
        if (name === 'removeHyperlinks') return removeHyperlinksXml(session)
        if (name === 'punctuationToChinese') return punctuationToChineseXml(session)
        if (name === 'punctuationToEnglish') return punctuationToEnglishXmlBatch(session)
        return null
    }

    // 单项清理走 XML：未选中、无风险标记且动作可无损实现时生效；否则返回 null 交给旧路径
    function runXmlSingle(actionName, undoName) {
        const xml = global.GwDocXml
        if (!xml || typeof xml.open !== 'function') return null
        if (api.hasSelection(api.getSelection())) return null
        try {
            const session = xml.open()
            if (xml.hasRiskyMarkup(session, { allowComments: true, allowDrawings: true })) {
                if (api.perfLog) api.perfLog('单项清理XML', 0, '跳过 risky ' + actionName)
                return null
            }
            const count = applyXmlCleanAction(session, actionName)
            if (count === null) return null
            if (!count) return 0
            const expected = xml.fullText(session.documentNode)
            xml.markDirty(session)
            // 文本类单项不改段落格式；结构类（删空行/分页符/超链接）段落索引会变，不抽样
            const formatSample = TEXT_FORMAT_ACTIONS.test(actionName) ? 5 : 0
            api.withUndo(undoName, function () {
                xml.write(session, expected, { formatSample: formatSample })
            })
            if (api.perfLog) api.perfLog('单项清理XML', 0, actionName + '=' + count)
            return count
        } catch (e) {
            if (e && e.fatal) throw e
            if (api.perfLog) api.perfLog('单项清理XML回退', 0, 'exception:' + ((e && e.message) || e))
            return null
        }
    }

    function runBatchXml(actions) {
        if (!actions || !actions.length) return null
        for (let i = 0; i < actions.length; i++) {
            if (!XML_BATCH_ACTIONS[actions[i]]) return null
        }
        const xml = global.GwDocXml
        if (!xml || typeof xml.open !== 'function') return null
        try {
            if (api.hasSelection(api.getSelection())) return null
            const started = Date.now()
            const session = xml.open()
            if (xml.hasRiskyMarkup(session, { allowComments: true, allowDrawings: true })) {
                if (api.perfLog) api.perfLog('清理向导XML', 0, '跳过 risky')
                return null
            }
            const timings = []
            let changed = 0
            for (let i = 0; i < actions.length; i++) {
                const itemStart = Date.now()
                const count = applyXmlCleanAction(session, actions[i])
                if (count === null) {
                    if (api.perfLog) api.perfLog('清理向导XML', 0, '回退 ' + actions[i])
                    return null
                }
                changed += count
                timings.push({ name: actions[i], ms: Date.now() - itemStart })
            }
            if (!changed) {
                return { done: actions.length, failed: 0, errors: [], timings: timings,
                    totalMs: Date.now() - started, viaXml: true }
            }
            const expected = xml.fullText(session.documentNode)
            xml.markDirty(session)
            const textOnly = actions.every(function (name) { return TEXT_FORMAT_ACTIONS.test(name) })
            api.withUndo('批量清理', function () {
                xml.write(session, expected, { formatSample: textOnly ? 5 : 0 })
            })
            const totalMs = Date.now() - started
            if (api.perfLog) api.perfLog('清理向导', totalMs, actions.length + '项 XML')
            return { done: actions.length, failed: 0, errors: [], timings: timings,
                totalMs: totalMs, viaXml: true }
        } catch (e) {
            if (e && e.fatal) throw e
            if (api.perfLog) api.perfLog('清理向导XML回退', 0, 'exception:' + ((e && e.message) || e))
            return null
        }
    }

    function parseCustomRules(text) {
        return String(text || '')
            .split(/\r?\n/)
            .map(function (line) { return line.replace(/^\s+/, '') })
            .filter(function (line) { return line.trim() && line.indexOf('=>') > 0 })
            .map(function (line) {
                const index = line.indexOf('=>')
                let find = line.substring(0, index).trim()
                const wildcard = find.charAt(0) === '*'
                if (wildcard) find = find.substring(1).trim()
                return {
                    wildcard: wildcard,
                    find: find,
                    replace: parseReplace(line.substring(index + 2))
                }
            })
            .filter(function (rule) { return rule.find.length > 0 })
    }

    // 规则写成 “查找 => 替换”，分隔符后只吃掉一个空格，其余空格属于替换内容
    function parseReplace(raw) {
        return raw.charAt(0) === ' ' ? raw.substring(1) : raw
    }

    function hasSelectionOrConfirm(title) {
        const selection = api.getSelection()
        if (api.hasSelection(selection)) return true
        return confirmIf('您未选定范围，将执行全局操作。\n继续执行“' + title + '”？')
    }

    function wordReplace(wildcard, findText, replaceText, selectionOnly) {
        const target = selectionOnly ? api.getSelection() : api.getDocument().Content
        const find = target.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()
        return !!find.Execute(findText, false, false, wildcard, false, false, true, selectionOnly ? 0 : 1, false, replaceText, 2)
    }

    function removeAllSpaces() {
        if (!hasSelectionOrConfirm('删除所有空白')) return
        const selectionOnly = api.hasSelection(api.getSelection())
        bulk('删除所有空白', function () {
            // WPS 的 ^w 在查找替换里不生效，改为逐类删除普通空格、制表符和全角空格
            wordReplace(false, ' ', '', selectionOnly)
            wordReplace(false, '^t', '', selectionOnly)
            wordReplace(false, '　', '', selectionOnly)
            wordReplace(false, '\u00a0', '', selectionOnly)
        })
    }

    function removeEmptyLines() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !confirmIf('您未选定范围，将删除全文空行。\n继续执行？')) return

        if (!selectionOnly) {
            const xmlCount = runXmlSingle('removeEmptyLines', '删除空行')
            if (xmlCount !== null) return
        }

        bulk('删除空行', function () {
            const paragraphs = selectionOnly ? selection.Paragraphs : api.getDocument().Paragraphs
            for (let i = paragraphs.Count; i >= 1; i--) {
                if (i === paragraphs.Count) continue
                const paragraph = paragraphs.Item(i)
                const text = paragraph.Range.Text || ''
                // 分页符、软换行和制表符单独成段时不算空行，删掉会改变分页或缩进
                if (/[\f\v\t]/.test(text)) continue
                if (text.replace(/[\s\u3000]/g, '')) continue
                try {
                    if (paragraph.Range.Information(api.ENUM.informationInTable)) continue
                } catch (e) { }
                if (paragraph.Range.InlineShapes.Count > 0) continue
                try {
                    if (paragraph.Range.Bookmarks && paragraph.Range.Bookmarks.Count > 0) continue
                } catch (e) { }
                paragraph.Range.Delete()
            }
        })
    }

    function removeHyperlinks() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !confirmIf('未选定范围，将删除全文超链接（保留页码、目录等其他域）。继续？')) return

        bulk('删除超链接', function () {
            const doc = api.getDocument()
            const fields = selectionOnly ? selection.Fields : doc.Fields
            for (let i = fields.Count; i >= 1; i--) {
                const field = fields.Item(i)
                if (field.Type !== api.ENUM.fieldHyperlink) continue
                try {
                    field.Unlink()
                } catch (e) {
                    try {
                        field.Delete()
                    } catch (err) {
                        console.warn('删除超链接域失败', err)
                    }
                }
            }

            const links = selectionOnly ? selection.Range.Hyperlinks : doc.Hyperlinks
            for (let i = links.Count; i >= 1; i--) {
                try {
                    links.Item(i).Delete()
                } catch (e) {
                    console.warn('删除超链接失败', e)
                }
            }
        })
    }

    function removeGraphics() {
        if (!hasSelectionOrConfirm('删除图片图表')) return
        const selectionOnly = api.hasSelection(api.getSelection())
        bulk('删除图片图表', function () {
            wordReplace(false, '^g', '', selectionOnly)
        })
    }

    function punctuationToChinese() {
        const started = Date.now()
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const target = selectionOnly ? selection.Range : api.getDocument().Content
        let text = ''
        try { text = target.Text } catch (e) { }
        if (text && !/[.,;:?~!()\[\]]/.test(text)) {
            notify('未发现需要转换为中文的标点')
            return
        }

        if (!selectionOnly) {
            const xmlCount = runXmlSingle('punctuationToChinese', '标点符号英转中')
            if (xmlCount !== null) {
                if (!xmlCount) notify('未发现需要转换为中文的标点')
                if (api.perfLog) api.perfLog('标点符号英转中', Date.now() - started, 'XML ' + xmlCount + '处')
                return
            }
        }

        bulk('标点符号英转中', function () {
            wordReplace(true, '([!0-9])\\.([!0-9])', '\\1。\\2', selectionOnly)
            wordReplace(true, '([!0-9])\\.([!0-9])', '\\1。\\2', selectionOnly)
            const pairs = [
                [',', '，'], [';', '；'], [':', '：'], ['?', '？'], ['!', '！'],
                ['~', '～'], ['(', '（'], [')', '）'], ['[', '［'], [']', '］']
            ]
            pairs.forEach(function (pair) {
                wordReplace(false, pair[0], pair[1], selectionOnly)
            })
        })
        if (api.perfLog) api.perfLog('标点符号英转中', Date.now() - started, selectionOnly ? '选区' : '全文')
    }

    const BRACKET_TARGETS = {
        six: { open: '〔', close: '〕', label: '〔〕' },
        square: { open: '【', close: '】', label: '【】' },
        ascii: { open: '[', close: ']', label: '[]' }
    }

    function bracketEdits(text, spec) {
        const regex = /[\[【〔]((?:[0-9]{1,8})|(?:[0-9]{4}[.\-/年][0-9]{1,2}(?:[.\-/月](?:[0-9]{1,2}日?)?)?))[\]】〕]/g
        const edits = []
        let match
        while ((match = regex.exec(text))) {
            const replacement = spec.open + match[1] + spec.close
            if (match[0] === replacement) continue
            edits.push({ start: match.index, end: match.index + match[0].length, text: replacement })
        }
        return edits
    }

    function convertBrackets(target) {
        const spec = BRACKET_TARGETS[target]
        if (!spec) return
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)

        const xmlCount = runXmlRewrite('括号转换', function (text) {
            return bracketEdits(text, spec)
        })
        if (xmlCount !== null) {
            if (!xmlCount) notify('未找到可转换的括号')
            return
        }

        const doc = api.getDocument()
        const scope = selectionOnly ? selection.Range : doc.Content
        const scopeStart = scope.Start
        const scopeEnd = scope.End
        const paragraphs = scope.Paragraphs
        const regex = /[\[【〔]((?:[0-9]{1,8})|(?:[0-9]{4}[.\-/年][0-9]{1,2}(?:[.\-/月](?:[0-9]{1,2}日?)?)?))[\]】〕]/g
        let count = 0

        bulk('括号转换', function () {
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                const start = paragraph.Range.Start
                const text = paragraph.Range.Text
                const matches = []
                regex.lastIndex = 0
                let match
                while ((match = regex.exec(text))) {
                    matches.push({ start: match.index, length: match[0].length, content: match[1] })
                }

                for (let j = matches.length - 1; j >= 0; j--) {
                    const item = matches[j]
                    const from = start + item.start
                    if (from < scopeStart || from + item.length > scopeEnd) continue
                    const replacement = spec.open + item.content + spec.close
                    if (text.substr(item.start, item.length) === replacement) continue
                    doc.Range(from, from + item.length).Text = replacement
                    count++
                }
            }
        })

        if (!count) notify('未找到可转换的括号')
    }

    function convertBracketsToSix() {
        convertBrackets('six')
    }

    function convertBracketsToSquare() {
        convertBrackets('square')
    }

    function convertBracketsToAscii() {
        convertBrackets('ascii')
    }

    function autoReplace() {
        const settings = api.getSettings()
        const rules = parseCustomRules((settings.replaceRules || []).join('\n'))
        if (!rules.length) return { total: 0, hits: 0 }

        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const target = selectionOnly ? selection.Range : api.getDocument().Content
        let hits = 0
        bulk('自定义替换', function () {
            rules.forEach(function (rule) {
                // 每条规则前重读当前文本，上一条替换产生的新文本（A=>B、B=>C）才能接上
                let text = ''
                try { text = target.Text } catch (e) { }
                if (!rule.wildcard && text && rule.find && text.indexOf(rule.find) < 0) return
                if (wordReplace(rule.wildcard, rule.find, rule.replace, selectionOnly)) hits++
            })
        })
        return { total: rules.length, hits: hits, selectionOnly: selectionOnly }
    }

    function removePageBreaks() {
        if (!confirmIf('删除文档中的手动分页符？')) return
        bulk('删除分页符', function () {
            wordReplace(false, '^m', '', false)
        })
    }

    function removeSectionBreaks() {
        if (!confirmIf('删除分节符会合并前后节，可能影响页眉页脚和页面设置。\n继续执行？')) return
        bulk('删除分节符', function () {
            wordReplace(false, '^b', '', false)
        })
    }

    function removeBlankPages() {
        if (!confirmIf('将清理空白页产生的多余分页符和文末空段落，正文中有内容的分页符不动。\n继续执行？')) return

        const xmlCount = runXmlSingle('removeBlankPages', '删除空白页')
        if (xmlCount !== null) return

        // 复杂文档退回保守路径：只删文末纯空段落，不碰任何分页符和分节符
        const doc = api.getDocument()
        bulk('删除空白页', function () {
            const paragraphs = doc.Paragraphs
            for (let i = paragraphs.Count - 1; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                let inTable = false
                try {
                    inTable = !!paragraph.Range.Information(api.ENUM.informationInTable)
                } catch (e) { }
                if (inTable) break
                if (paragraph.Range.InlineShapes.Count > 0) break
                const text = paragraph.Range.Text
                if (text.replace(/[\s\r\u0007\u3000]/g, '')) break
                if (/[\f\v\t]/.test(text)) break
                paragraph.Range.Delete()
            }
        })
    }

    function removeParagraphLeadingSpaces() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const xmlCount = runXmlSingle('removeParagraphLeadingSpaces', '删除段前空格')
        if (xmlCount !== null) return

        const doc = api.getDocument()

        bulk('删除段前空格', function () {
            // 选中时只处理选区覆盖的段落，不能退化成全文
            const paragraphs = selectionOnly ? selection.Paragraphs : doc.Paragraphs
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                const text = paragraph.Range.Text
                if (!text.replace(/[\s\u3000\r\u0007]/g, '')) continue
                const match = text.match(/^[ \t\u3000]+/)
                if (!match) continue
                doc.Range(paragraph.Range.Start, paragraph.Range.Start + match[0].length).Delete()
            }
        })
    }

    function removeTableEmptyRows() {
        if (!confirmIf('将删除全文表格中的空行，是否继续？')) return
        const doc = api.getDocument()
        let count = 0
        let failed = 0

        bulk('删除表中空行', function () {
            const tables = doc.Tables
            for (let t = tables.Count; t >= 1; t--) {
                try {
                    const rows = tables.Item(t).Rows
                    for (let r = rows.Count; r >= 1; r--) {
                        const row = rows.Item(r)
                        let empty = true
                        for (let c = 1; c <= row.Cells.Count; c++) {
                            if (row.Cells.Item(c).Range.Text.replace(/[\s\r\u0007\u3000]/g, '')) {
                                empty = false
                                break
                            }
                        }
                        if (empty) {
                            row.Delete()
                            count++
                        }
                    }
                } catch (e) {
                    failed++
                    console.warn('跳过无法处理的表格', e)
                }
            }
        })
        if (failed) {
            notify('已删除 ' + count + ' 个空行，' + failed + ' 个表格跳过')
        }
    }

    // WPS 的 Header.Shapes 真机返回空集合，页眉图形实际挂在 Document.Shapes。
    // 从整包 WordOpenXML 的 headerN.xml 中取图形 id，再按 Shape.ID 精准删除。
    function headerShapeIds(doc) {
        const ids = {}
        let xml = ''
        try { xml = String(doc.Content.WordOpenXML || '') } catch (e) { return ids }
        const partRe = /pkg:name="\/word\/(header\d+\.xml)"[\s\S]*?<\/pkg:part>/g
        let part
        while ((part = partRe.exec(xml))) {
            const idRe = /<wp:docPr[^>]*\sid="(\d+)"/g
            let match
            while ((match = idRe.exec(part[0]))) ids[match[1]] = true
        }
        return ids
    }

    function removeHeaderWatermark() {
        if (!confirmIf('将删除所有节页眉中的图形（含水印、Logo 等），是否继续？')) return
        const doc = api.getDocument()
        let count = 0

        bulk('删除页眉水印', function () {
            const ids = headerShapeIds(doc)
            const shapes = doc.Shapes
            for (let s = shapes.Count; s >= 1; s--) {
                try {
                    const shape = shapes.Item(s)
                    // 只按 WordOpenXML 里页眉部件的 wp:docPr id 删；
                    // 不能靠“锚点在首段/左上角 0,0”猜，正文首段的浮动图片也会命中。
                    if (ids[String(shape.ID)]) {
                        shape.Delete()
                        count++
                    }
                } catch (e) {
                    console.warn('删除页眉水印失败', e)
                }
            }

            // 兼容能正常暴露 Header.Shapes 的版本
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                for (let j = 1; j <= 3; j++) {
                    try {
                        const headerShapes = sections.Item(i).Headers.Item(j).Shapes
                        for (let s = headerShapes.Count; s >= 1; s--) {
                            headerShapes.Item(s).Delete()
                            count++
                        }
                    } catch (e) {
                        console.warn('删除页眉水印失败', e)
                    }
                }
            }
        })
        notify('已删除 ' + count + ' 个页眉图形')
    }

    function removeMessyFormatting() {
        if (!confirmIf('将清除所选范围（未选中则全文）的直接格式，恢复为样式格式。\n继续执行？')) return
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const range = selectionOnly ? selection.Range : api.getDocument().Content

        bulk('删除混乱格式', function () {
            try { range.Font.Reset() } catch (e) { console.warn('重置字体格式失败', e) }
            try { range.ParagraphFormat.Reset() } catch (e) { console.warn('重置段落格式失败', e) }
        })
    }

    function reflowParagraphs() {
        if (!hasSelectionOrConfirm('断行重排')) return
        const selectionOnly = api.hasSelection(api.getSelection())
        bulk('断行重排', function () {
            wordReplace(true, '([!。：！？])^13@', '\\1', selectionOnly)
        })
    }

    function removeSelectionSpaces() {
        const selection = api.getSelection()
        if (!api.hasSelection(selection)) {
            alert('请先选定要删除空格的范围')
            return
        }
        bulk('删除选定空格', function () {
            wordReplace(false, ' ', '', true)
        })
    }

    function convertLineBreaksToParagraphs() {
        if (!hasSelectionOrConfirm('换行符转回车')) return
        const selectionOnly = api.hasSelection(api.getSelection())
        bulk('换行符转回车', function () {
            wordReplace(false, '^l', '^p', selectionOnly)
        })
    }

    function addSpaceEdits(text) {
        const edits = []
        for (let i = 0; i < text.length - 1; i++) {
            const current = text.charAt(i)
            const next = text.charAt(i + 1)
            if ((isChineseChar(current) && isLatinChar(next)) ||
                (isLatinChar(current) && isChineseChar(next))) {
                edits.push({ start: i + 1, end: i + 1, text: ' ' })
            }
        }
        return edits
    }

    function removeSpaceEdits(text) {
        const edits = []
        for (let i = 1; i < text.length - 1; i++) {
            if (!isSpaceChar(text.charAt(i))) continue
            let end = i
            while (end < text.length && isSpaceChar(text.charAt(end))) end++
            if (end >= text.length) break
            const prev = text.charAt(i - 1)
            const next = text.charAt(end)
            if ((isChineseChar(prev) && isLatinChar(next)) ||
                (isLatinChar(prev) && isChineseChar(next))) {
                edits.push({ start: i, end: end, text: '' })
            }
            i = end - 1
        }
        return edits
    }

    // Range.Text 会省略域代码/域结束符，表格单元格结束标记 '\r\x07' 两个字符只占一个位置。
    // 从 Fields 收集被隐藏的文档位置，再按 Range.Text 逐字符推进，得到每个文本边界对应的真实位置。
    function fieldHiddenIntervals(doc) {
        const intervals = []
        let fields = null
        let count = 0
        try {
            fields = doc.Fields
            count = fields ? fields.Count : 0
        } catch (e) {
            return null
        }
        for (let i = 1; i <= count; i++) {
            try {
                const field = fields.Item(i)
                const code = field.Code
                const result = field.Result
                const codeStart = code.Start
                const resultStart = result.Start
                const resultEnd = result.End
                if (resultStart > codeStart) {
                    // 域起始符、域代码、域结果分隔符
                    intervals.push({ start: codeStart - 1, end: resultStart, head: true })
                }
                if (resultEnd >= 0) {
                    // 域结束符
                    intervals.push({ start: resultEnd, end: resultEnd + 1, head: false })
                }
            } catch (e) { }
        }
        intervals.sort(function (a, b) {
            return a.start - b.start || (a.head === b.head ? 0 : (a.head ? -1 : 1))
        })
        return intervals
    }

    function rangeTextBoundaries(doc, range) {
        const text = String(range.Text == null ? '' : range.Text)
        const end = range.End
        if (typeof end !== 'number') return null
        const intervals = fieldHiddenIntervals(doc)
        if (intervals === null) return null
        const start = range.Start
        const boundaries = new Array(text.length + 1)
        const starts = new Array(text.length)
        let pos = start
        let intervalIndex = 0

        function skipDone() {
            while (intervalIndex < intervals.length && intervals[intervalIndex].end <= pos) intervalIndex++
        }

        let i = 0
        while (i < text.length) {
            skipDone()
            let boundary = pos
            while (intervalIndex < intervals.length &&
                intervals[intervalIndex].start <= pos && pos < intervals[intervalIndex].end) {
                const interval = intervals[intervalIndex]
                if (interval.head && pos === interval.start) {
                    // 域结果首字符的插入/删除边界必须停在域起始符之前，不能改到域结果内部
                    boundary = interval.start
                }
                pos = interval.end
                intervalIndex++
                skipDone()
                if (!interval.head) boundary = pos
            }
            if (pos < start || pos >= end) return null
            boundaries[i] = boundary
            starts[i] = pos
            const ch = text.charAt(i)
            if (ch === '\r' && text.charAt(i + 1) === '\x07') {
                boundaries[i + 1] = boundary
                starts[i + 1] = pos
                pos += 1
                i += 2
                continue
            }
            pos += 1
            i += 1
        }
        skipDone()
        while (intervalIndex < intervals.length &&
            intervals[intervalIndex].start <= pos && pos < intervals[intervalIndex].end) {
            pos = intervals[intervalIndex].end
            intervalIndex++
            skipDone()
        }
        if (pos !== end) return null
        boundaries[text.length] = end
        return { text: text, starts: starts, boundaries: boundaries }
    }

    function targetTextModel(doc, range) {
        const model = rangeTextBoundaries(doc, range)
        if (model) return model
        // 无 End/Fields 的简化测试环境保持旧的“起点 + 下标”语义
        const text = String(range.Text == null ? '' : range.Text)
        const boundaries = new Array(text.length + 1)
        for (let i = 0; i <= text.length; i++) boundaries[i] = range.Start + i
        return { text: text, starts: boundaries.slice(0, text.length), boundaries: boundaries }
    }

    function addSpaceBetweenChineseAndLatin() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const xmlCount = runXmlRewrite('中英文之间加空格', addSpaceEdits)
        if (xmlCount !== null) {
            if (!xmlCount) notify('未发现需要加空格的中英文边界')
            return { summary: '已添加 ' + xmlCount + ' 处空格' }
        }

        const doc = api.getDocument()
        const range = selectionOnly ? selection.Range : doc.Content
        const model = targetTextModel(doc, range)
        const text = model.text

        const positions = []
        for (let i = 0; i < text.length - 1; i++) {
            const current = text.charAt(i)
            const next = text.charAt(i + 1)
            if ((isChineseChar(current) && isLatinChar(next)) ||
                (isLatinChar(current) && isChineseChar(next))) {
                positions.push(model.boundaries[i + 1])
            }
        }
        if (!positions.length) {
            notify('未发现需要加空格的中英文边界')
            return
        }

        function replace(ctx) {
            bulk('中英文之间加空格', function () {
                positions.sort(function (a, b) { return b - a })
                for (let i = 0; i < positions.length; i++) {
                    doc.Range(positions[i], positions[i]).Text = ' '
                }
            })
            return { summary: '已添加 ' + positions.length + ' 处空格' }
        }

        // 1–2s 的操作直接执行，不再为它弹模态进度窗
        return replace()
    }

    function removeSpaceBetweenChineseAndLatin() {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const xmlCount = runXmlRewrite('中英文之间去空格', removeSpaceEdits)
        if (xmlCount !== null) {
            if (!xmlCount) notify('未发现中英文之间的空格')
            return { summary: '已删除 ' + xmlCount + ' 处空格' }
        }

        const doc = api.getDocument()
        const range = selectionOnly ? selection.Range : doc.Content
        const model = targetTextModel(doc, range)
        const text = model.text

        const ranges = []
        for (let i = 1; i < text.length - 1; i++) {
            if (!isSpaceChar(text.charAt(i))) continue
            let end = i
            while (end < text.length && isSpaceChar(text.charAt(end))) end++
            if (end >= text.length) break
            const prev = text.charAt(i - 1)
            const next = text.charAt(end)
            if ((isChineseChar(prev) && isLatinChar(next)) ||
                (isLatinChar(prev) && isChineseChar(next))) {
                ranges.push([model.boundaries[i], model.boundaries[end]])
            }
            i = end - 1
        }
        if (!ranges.length) {
            notify('未发现中英文之间的空格')
            return
        }

        function replace(ctx) {
            bulk('中英文之间去空格', function () {
                ranges.sort(function (a, b) { return b[0] - a[0] })
                for (let i = 0; i < ranges.length; i++) {
                    doc.Range(ranges[i][0], ranges[i][1]).Text = ''
                }
            })
            return { summary: '已删除 ' + ranges.length + ' 处空格' }
        }

        // 1–3s 的操作直接执行，不再为它弹模态进度窗
        return replace()
    }

    function punctuationToEnglishXml() {
        if (!global.GwDocXml || api.hasSelection(api.getSelection())) return null
        let session = null
        try {
            session = global.GwDocXml.open()
            if (global.GwDocXml.hasRiskyMarkup(session, { allowComments: true, allowDrawings: true })) return null
            if (sessionHasCrossRunPunctuation(session, 'english')) return null
            const pairs = [
                ['，', ','], ['。', '.'], ['；', ';'], ['：', ':'], ['？', '?'], ['！', '!'],
                ['（', '('], ['）', ')'], ['【', '['], ['】', ']'], ['［', '['], ['］', ']'],
                ['“', '"'], ['”', '"'], ['‘', "'"], ['’', "'"],
                ['——', '--'], ['—', '-'], ['……', '...'], ['～', '~'], ['、', ',']
            ]
            const result = global.GwDocXml.transformText(session, function (text) {
                let next = text
                let count = 0
                pairs.forEach(function (pair) {
                    if (next.indexOf(pair[0]) < 0) return
                    const parts = next.split(pair[0])
                    count += parts.length - 1
                    next = parts.join(pair[1])
                })
                return { text: next, count: count }
            })
            if (!result.count) {
                // 域、修订已在 hasRiskyMarkup 阶段整篇回退；主文档里没有可转换标点就直接返回，
                // 不再用整个 fullText 判 “还有标点”，否则 `1.`、小数、URL 会让旧路径白跑。
                return 0
            }
            const expected = global.GwDocXml.fullText(session.documentNode)
            global.GwDocXml.markDirty(session)
            api.withUndo('标点符号中转英', function () {
                global.GwDocXml.write(session, expected, { formatSample: 5 })
            })
            return result.count
        } catch (e) {
            if (e && e.fatal) throw e
            console.warn('XML 标点转换失败，回退逐项替换', e)
            return null
        }
    }

    function punctuationToEnglish() {
        const started = Date.now()
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        const target = selectionOnly ? selection.Range : api.getDocument().Content
        let text = ''
        try { text = target.Text } catch (e) { }
        if (text && !/[，。；：？！（）【】［］“”‘’—～、…]/.test(text)) {
            notify('未发现需要转换为英文的标点')
            return
        }

        const xmlCount = punctuationToEnglishXml()
        if (xmlCount !== null) {
            if (api.perfLog) api.perfLog('标点符号中转英', Date.now() - started,
                'XML ' + xmlCount + '处')
            if (!xmlCount) notify('未发现需要转换为英文的标点')
            return { summary: '标点符号已转换为英文' }
        }

        function work() {
            bulk('标点符号中转英', function () {
                wordReplace(true, '([0-9])。([0-9])', '\\1.\\2', selectionOnly)
                const pairs = [
                    ['，', ','], ['。', '.'], ['；', ';'], ['：', ':'], ['？', '?'], ['！', '!'],
                    ['（', '('], ['）', ')'], ['【', '['], ['】', ']'], ['［', '['], ['］', ']'],
                    ['“', '"'], ['”', '"'], ['‘', "'"], ['’', "'"],
                    ['——', '--'], ['—', '-'], ['……', '...'], ['～', '~'], ['、', ',']
                ]
                pairs.forEach(function (pair) {
                    wordReplace(false, pair[0], pair[1], selectionOnly)
                })
            })
            if (api.perfLog) api.perfLog('标点符号中转英', Date.now() - started,
                '旧路径 ' + (selectionOnly ? '选区' : '全文'))
            return { summary: '标点符号已转换为英文' }
        }

        return runLongTask('标点符号中转英', work, {
            modal: false,
            total: 0,
            text: '正在转换标点…'
        })
    }

    function clearHeaderFooter(kind) {
        const doc = api.getDocument()
        const label = kind === 'header' ? '页眉' : '页脚'
        if (!confirmIf('将清空所有节的' + label + '内容（含页码），是否继续？')) return

        let count = 0
        bulk('清空' + label, function () {
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                for (let j = 1; j <= 3; j++) {
                    try {
                        const part = kind === 'header' ? sections.Item(i).Headers.Item(j) : sections.Item(i).Footers.Item(j)
                        part.Range.Text = ''
                        try { part.Range.Borders.Item(-3).LineStyle = api.ENUM.lineStyleNone } catch (e) { }
                        count++
                    } catch (e) {
                        console.warn('清空' + label + '失败', e)
                    }
                }
            }
        })
        notify('已清空 ' + count + ' 处' + label)
    }

    function clearHeaders() {
        clearHeaderFooter('header')
    }

    function clearFooters() {
        clearHeaderFooter('footer')
    }

    function openCleanGuide() {
        api.showDialog('/ui/clean-guide.html', '清理向导', 520, 560)
    }

    global.GwClean = {
        removeAllSpaces: removeAllSpaces,
        removeEmptyLines: removeEmptyLines,
        removeHyperlinks: removeHyperlinks,
        removeGraphics: removeGraphics,
        removePageBreaks: removePageBreaks,
        removeSectionBreaks: removeSectionBreaks,
        removeBlankPages: removeBlankPages,
        removeParagraphLeadingSpaces: removeParagraphLeadingSpaces,
        removeTableEmptyRows: removeTableEmptyRows,
        removeHeaderWatermark: removeHeaderWatermark,
        removeMessyFormatting: removeMessyFormatting,
        reflowParagraphs: reflowParagraphs,
        removeSelectionSpaces: removeSelectionSpaces,
        clearHeaders: clearHeaders,
        clearFooters: clearFooters,
        convertLineBreaksToParagraphs: convertLineBreaksToParagraphs,
        addSpaceBetweenChineseAndLatin: addSpaceBetweenChineseAndLatin,
        removeSpaceBetweenChineseAndLatin: removeSpaceBetweenChineseAndLatin,
        punctuationToChinese: punctuationToChinese,
        punctuationToEnglish: punctuationToEnglish,
        convertBracketsToSix: convertBracketsToSix,
        convertBracketsToSquare: convertBracketsToSquare,
        convertBracketsToAscii: convertBracketsToAscii,
        autoReplace: autoReplace,
        runBatch: runBatch,
        openCleanGuide: openCleanGuide
    }
})(window)
