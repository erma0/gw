(function (global) {
    const TYPE_PRIORITY = { typo: 1, punct: 2, format: 3, spacing: 4, ai: 5 }
    const CATEGORY_LABEL = {
        typo: '错别字',
        punct: '标点',
        format: '格式',
        spacing: '中英文空格',
        ai: 'AI'
    }
    const CN_DIGITS = {
        '〇': 0, '零': 0, '一': 1, '二': 2, '三': 3, '四': 4,
        '五': 5, '六': 6, '七': 7, '八': 8, '九': 9
    }
    const ASCII_PUNCT = { ',': '，', ';': '；', ':': '：', '?': '？', '!': '！', '.': '。' }

    function hashText(text) {
        const value = String(text == null ? '' : text)
        let hash = 5381
        for (let i = 0; i < value.length; i++) {
            hash = ((hash << 5) + hash + value.charCodeAt(i)) | 0
        }
        return (hash >>> 0).toString(36)
    }

    function contextSlice(text, start, end) {
        return {
            ctxBefore: text.slice(Math.max(0, start - 8), start),
            ctxAfter: text.slice(end, end + 8)
        }
    }

    function countBefore(text, original, start) {
        let count = 0
        let index = 0
        while (original && index < start) {
            const found = text.indexOf(original, index)
            if (found < 0 || found >= start) break
            count++
            index = found + Math.max(1, original.length)
        }
        return count
    }

    function ctxHashOf(issue) {
        return hashText(String(issue.ctxBefore || '') + '\u0001' + String(issue.ctxAfter || ''))
    }

    function identityKey(issue) {
        if (issue.source === 'ai') {
            const diffHash = hashText((issue.original || '') + '\u0001' + (issue.suggestion || '') +
                '\u0001' + ctxHashOf(issue))
            return ['ai', issue.paraHash || '', diffHash, issue.occurrence || 0].join('|')
        }
        return [
            issue.source || 'base',
            issue.ruleId || issue.rule || '',
            issue.original || '',
            issue.suggestion || '',
            ctxHashOf(issue),
            issue.occurrence || 0
        ].join('|')
    }

    function issueId(issue) {
        const prefix = issue.source === 'ai' ? 'ai' : 'base'
        return prefix + ':' + (issue.ruleId || 'ai') + ':' + hashText(identityKey(issue))
    }

    function finishIssue(base) {
        const text = base._text
        delete base._text
        const ctx = contextSlice(text, base.start, base.end)
        base.ctxBefore = ctx.ctxBefore
        base.ctxAfter = ctx.ctxAfter
        base.occurrence = countBefore(text, base.original, base.start)
        base.manualOnly = base.manualOnly === true
        if (!base.rule) base.rule = base.ruleId || ''
        base.key = identityKey(base)
        base.id = issueId(base)
        return base
    }

    function chineseToNumber(text) {
        const chars = String(text || '').split('')
        if (!chars.length) return 0
        if (chars.length === 1) return CN_DIGITS[chars[0]] || 0
        if (chars[0] === '十') return 10 + (CN_DIGITS[chars[1]] || 0)
        if (chars[1] === '十') {
            const tens = (CN_DIGITS[chars[0]] || 0) * 10
            return tens + (chars[2] ? (CN_DIGITS[chars[2]] || 0) : 0)
        }
        return 0
    }

    function chineseDateToArabic(match) {
        let year = ''
        for (let i = 0; i < match[1].length; i++) year += String(CN_DIGITS[match[1].charAt(i)])
        const month = chineseToNumber(match[2])
        const day = chineseToNumber(match[3])
        if (!month || !day) return ''
        return year + '年' + month + '月' + day + '日'
    }

    function normalizeBySpecial(rule, match, text, category) {
        const result = []
        if (rule.special === 'ascii') {
            const ch = match[2]
            const replacement = ASCII_PUNCT[ch]
            if (!replacement) return result
            const start = match.index + 1
            result.push({
                ruleId: rule.id,
                type: category || 'punct',
                level: 'fix',
                confidence: rule.confidence || 'high',
                start: start,
                end: start + 1,
                original: ch,
                suggestion: replacement,
                reason: rule.reason
            })
            return result
        }
        if (rule.special === 'docNumber') {
            const prefix = match[1]
            const start = match.index + prefix.length
            const original = text.slice(start, match.index + match[0].length)
            result.push({
                ruleId: rule.id,
                type: 'format',
                level: rule.level || 'fix',
                manualOnly: rule.manualOnly === true,
                confidence: rule.confidence || 'high',
                start: start,
                end: start + original.length,
                original: original,
                suggestion: '〔' + match[2] + '〕',
                reason: rule.reason
            })
            return result
        }
        if (rule.special === 'chineseDate') {
            const suggestion = chineseDateToArabic(match)
            if (!suggestion) return result
            result.push({
                ruleId: rule.id,
                type: 'format',
                level: rule.level || 'fix',
                manualOnly: rule.manualOnly === true,
                confidence: rule.confidence || 'high',
                start: match.index,
                end: match.index + match[0].length,
                original: match[0],
                suggestion: suggestion,
                reason: rule.reason
            })
            return result
        }
        if (rule.special === 'levelParen') {
            const original = '(' + match[2] + ')'
            const start = match.index + match[1].length
            result.push({
                ruleId: rule.id,
                type: 'format',
                level: rule.level || 'fix',
                manualOnly: rule.manualOnly === true,
                confidence: rule.confidence || 'high',
                start: start,
                end: start + original.length,
                original: original,
                suggestion: '（' + match[2] + '）',
                reason: rule.reason
            })
            return result
        }
        return result
    }

    function expandReplacement(template, match) {
        return String(template).replace(/\$(\$|&|\d{1,2})/g, function (whole, token) {
            if (token === '$') return '$'
            if (token === '&') return match[0]
            const index = Number(token)
            if (index > 0 && index < match.length) return match[index] == null ? '' : match[index]
            return whole
        })
    }

    function regexCandidates(rule, text, category) {
        const list = []
        if (!rule.pattern) return list
        const pattern = new RegExp(rule.pattern.source, rule.pattern.flags.indexOf('g') >= 0 ? rule.pattern.flags : rule.pattern.flags + 'g')
        let match
        while ((match = pattern.exec(text))) {
            if (match[0] === '') { pattern.lastIndex++; continue }
            if (rule.special) {
                const items = normalizeBySpecial(rule, match, text, category)
                for (let i = 0; i < items.length; i++) list.push(items[i])
                continue
            }
            let suggestion = match[0]
            if (rule.to) {
                // 用当前匹配的捕获组展开替换模板，依赖 lookaround 的规则也能得到建议
                suggestion = expandReplacement(rule.to, match)
            }
            if (!suggestion || suggestion === match[0]) continue
            list.push({
                ruleId: rule.id,
                type: category,
                level: rule.level || (category === 'spacing' ? 'suggest' : 'fix'),
                manualOnly: rule.manualOnly === true,
                confidence: rule.confidence || 'high',
                start: match.index,
                end: match.index + match[0].length,
                original: match[0],
                suggestion: suggestion,
                reason: rule.reason
            })
        }
        return list
    }

    function overlaps(aStart, aEnd, bStart, bEnd) {
        return aStart < bEnd && bStart < aEnd
    }

    function whitelisted(text, start, end, whitelist) {
        if (!Array.isArray(whitelist) || !whitelist.length) return false
        const original = text.slice(start, end)
        for (let i = 0; i < whitelist.length; i++) {
            const term = String(whitelist[i] || '').trim()
            if (!term) continue
            if (term === original) return true
            let index = 0
            while (true) {
                const found = text.indexOf(term, index)
                if (found < 0) break
                if (overlaps(found, found + term.length, start, end)) return true
                index = found + Math.max(1, term.length)
            }
        }
        return false
    }

    function excepted(text, start, end, except) {
        if (!Array.isArray(except) || !except.length) return false
        for (let i = 0; i < except.length; i++) {
            const term = except[i]
            if (!term) continue
            let index = 0
            while (true) {
                const found = text.indexOf(term, index)
                if (found < 0) break
                if (overlaps(found, found + term.length, start, end)) return true
                index = found + Math.max(1, term.length)
            }
        }
        return false
    }

    function spacingCandidates(text) {
        const list = []
        const rules = [
            /([\u4e00-\u9fff])([A-Za-z0-9])/g,
            /([A-Za-z0-9])([\u4e00-\u9fff])/g
        ]
        for (let r = 0; r < rules.length; r++) {
            let match
            while ((match = rules[r].exec(text))) {
                const start = match.index
                list.push({
                    ruleId: 'spacing.cjk-latin',
                    type: 'spacing',
                    level: 'suggest',
                    confidence: 'high',
                    start: start,
                    end: start + 2,
                    original: match[0],
                    suggestion: match[1] + ' ' + match[2],
                    reason: '中文与西文、数字之间建议加空格。'
                })
            }
        }
        return list
    }

    function scanParagraphText(text, paragraph, config) {
        const cfg = config || {}
        const base = cfg.base || cfg
        const whitelist = Array.isArray(cfg.whitelist) ? cfg.whitelist : (Array.isArray(base.whitelist) ? base.whitelist : [])
        const disabled = new Set(Array.isArray(cfg.disabledRules) ? cfg.disabledRules : (Array.isArray(base.disabledRules) ? base.disabledRules : []))
        const words = global.GwProofWords || {}
        const raw = []
        const spacingEnabled = base.spacing === true

        if (base.typo !== false) {
            const wordRules = words.WORD_RULES || []
            for (let i = 0; i < wordRules.length; i++) {
                const rule = wordRules[i]
                if (disabled.has(rule.id)) continue
                let index = 0
                while (true) {
                    const found = text.indexOf(rule.from, index)
                    if (found < 0) break
                    index = found + Math.max(1, rule.from.length)
                    const start = found
                    const end = found + rule.from.length
                    if (whitelist.length && whitelisted(text, start, end, whitelist)) continue
                    raw.push({
                        ruleId: rule.id,
                        type: 'typo',
                        level: 'fix',
                        confidence: rule.confidence || 'high',
                        start: start,
                        end: end,
                        original: rule.from,
                        suggestion: rule.to,
                        reason: rule.reason
                    })
                }
            }
            const contextRules = words.CONTEXT_RULES || []
            for (let i = 0; i < contextRules.length; i++) {
                const rule = contextRules[i]
                if (disabled.has(rule.id)) continue
                const pattern = new RegExp(rule.pattern.source, rule.pattern.flags.indexOf('g') >= 0 ? rule.pattern.flags : rule.pattern.flags + 'g')
                let match
                while ((match = pattern.exec(text))) {
                    if (match[0] === '') { pattern.lastIndex++; continue }
                    const start = match.index
                    const end = start + match[0].length
                    if (excepted(text, start, end, rule.except)) continue
                    if (whitelisted(text, start, end, whitelist)) continue
                    const suggestion = rule.to ? expandReplacement(rule.to, match) : match[0]
                    raw.push({
                        ruleId: rule.id,
                        type: 'typo',
                        level: rule.level || 'fix',
                        manualOnly: rule.manualOnly === true,
                        confidence: rule.confidence || 'high',
                        start: start,
                        end: end,
                        original: match[0],
                        suggestion: suggestion,
                        reason: rule.reason
                    })
                }
            }
        }

        if (base.punct !== false) {
            const rules = words.PUNCT_RULES || []
            for (let i = 0; i < rules.length; i++) {
                if (disabled.has(rules[i].id)) continue
                const items = regexCandidates(rules[i], text, 'punct')
                for (let j = 0; j < items.length; j++) {
                    if (whitelisted(text, items[j].start, items[j].end, whitelist)) continue
                    raw.push(items[j])
                }
            }
        }

        if (base.format !== false) {
            const rules = words.FORMAT_RULES || []
            for (let i = 0; i < rules.length; i++) {
                if (disabled.has(rules[i].id)) continue
                const items = regexCandidates(rules[i], text, 'format')
                for (let j = 0; j < items.length; j++) {
                    if (whitelisted(text, items[j].start, items[j].end, whitelist)) continue
                    raw.push(items[j])
                }
            }
        }

        if (spacingEnabled) {
            const items = spacingCandidates(text)
            for (let i = 0; i < items.length; i++) {
                if (whitelisted(text, items[i].start, items[i].end, whitelist)) continue
                raw.push(items[i])
            }
        }

        const valid = raw.filter(function (candidate) {
            if (!candidate.original || !candidate.suggestion || candidate.original === candidate.suggestion) return false
            if (candidate.end <= candidate.start) return false
            if (candidate.end > text.length) return false
            if (/[\n\t/]/.test(candidate.original)) return false
            return true
        })
        const offsetRisk = !!(paragraph.flags && paragraph.flags.offsetRisk)
        const accepted = pickNonOverlapping(valid).map(function (candidate) {
            candidate.para = paragraph.para
            candidate.paraHash = paragraph.hash
            candidate.source = 'base'
            candidate.status = 'open'
            candidate.offsetRisk = offsetRisk
            candidate._text = text
            return finishIssue(candidate)
        })
        return accepted
    }

    function priorityCompare(a, b) {
        const pa = TYPE_PRIORITY[a.type] || 9
        const pb = TYPE_PRIORITY[b.type] || 9
        if (pa !== pb) return pa - pb
        const ca = a.confidence === 'low' ? 1 : 0
        const cb = b.confidence === 'low' ? 1 : 0
        if (ca !== cb) return ca - cb
        return (b.end - b.start) - (a.end - a.start)
    }

    // 按优先级贪心保留互不重叠的条目，结果再按 start 排序
    function pickNonOverlapping(list) {
        const byPriority = list.slice().sort(priorityCompare)
        const accepted = []
        for (let i = 0; i < byPriority.length; i++) {
            const item = byPriority[i]
            let conflict = false
            for (let j = 0; j < accepted.length; j++) {
                if (overlaps(item.start, item.end, accepted[j].start, accepted[j].end)) {
                    conflict = true
                    break
                }
            }
            if (!conflict) accepted.push(item)
        }
        accepted.sort(function (a, b) { return a.start - b.start })
        return accepted
    }

    function computeBaseIssues(paragraphs, config) {
        const issues = []
        for (let i = 0; i < paragraphs.length; i++) {
            const paragraph = paragraphs[i]
            if (!paragraph || !paragraph.text || !paragraph.text.trim()) continue
            const found = scanParagraphText(paragraph.text, paragraph, config)
            for (let j = 0; j < found.length; j++) issues.push(found[j])
        }
        return issues
    }

    // 轻量 diff：先裁公共前后缀，中间区域用 LCS；过长时整体替换
    function diffTexts(oldText, newText) {
        const a = String(oldText == null ? '' : oldText)
        const b = String(newText == null ? '' : newText)
        if (a === b) return []
        let prefix = 0
        const maxPrefix = Math.min(a.length, b.length)
        while (prefix < maxPrefix && a.charAt(prefix) === b.charAt(prefix)) prefix++
        let suffix = 0
        while (suffix < a.length - prefix && suffix < b.length - prefix &&
            a.charAt(a.length - 1 - suffix) === b.charAt(b.length - 1 - suffix)) suffix++
        const aMid = a.slice(prefix, a.length - suffix)
        const bMid = b.slice(prefix, b.length - suffix)
        if (!aMid.length || !bMid.length) {
            return [{
                start: prefix,
                end: prefix + aMid.length,
                original: aMid,
                suggestion: bMid
            }]
        }
        if (aMid.length * bMid.length > 200000) {
            return [{
                start: prefix,
                end: prefix + aMid.length,
                original: aMid,
                suggestion: bMid
            }]
        }
        const n = aMid.length
        const m = bMid.length
        const dp = new Array(n + 1)
        for (let i = 0; i <= n; i++) {
            dp[i] = new Uint16Array(m + 1)
        }
        for (let i = n - 1; i >= 0; i--) {
            for (let j = m - 1; j >= 0; j--) {
                if (aMid.charAt(i) === bMid.charAt(j)) dp[i][j] = dp[i + 1][j + 1] + 1
                else dp[i][j] = Math.max(dp[i + 1][j], dp[i][j + 1])
            }
        }
        const ops = []
        let i = 0
        let j = 0
        while (i < n && j < m) {
            if (aMid.charAt(i) === bMid.charAt(j)) {
                ops.push({ type: 'equal', a: i, b: j })
                i++
                j++
            } else if (dp[i + 1][j] >= dp[i][j + 1]) {
                ops.push({ type: 'delete', a: i, b: j })
                i++
            } else {
                ops.push({ type: 'insert', a: i, b: j })
                j++
            }
        }
        while (i < n) { ops.push({ type: 'delete', a: i, b: j }); i++ }
        while (j < m) { ops.push({ type: 'insert', a: i, b: j }); j++ }

        const hunks = []
        let current = null
        function flush() {
            if (!current) return
            hunks.push({
                start: prefix + current.aStart,
                end: prefix + current.aEnd,
                original: a.slice(prefix + current.aStart, prefix + current.aEnd),
                suggestion: b.slice(prefix + current.bStart, prefix + current.bEnd)
            })
            current = null
        }
        for (let k = 0; k < ops.length; k++) {
            const op = ops[k]
            if (op.type === 'equal') {
                flush()
                continue
            }
            if (!current) {
                current = { aStart: op.a, aEnd: op.a, bStart: op.b, bEnd: op.b }
            }
            if (op.type === 'delete') {
                current.aEnd = op.a + 1
                current.bEnd = Math.max(current.bEnd, op.b)
            } else {
                current.bEnd = op.b + 1
                current.aEnd = Math.max(current.aEnd, op.a)
            }
        }
        flush()
        // 修正插入区间：insert 时 aStart/aEnd 为插入点
        return hunks.filter(function (hunk) { return hunk.original !== hunk.suggestion })
    }

    function parseAiResponse(rawText) {
        let text = String(rawText == null ? '' : rawText).trim()
        if (!text) return { items: [], dropped: 0, error: '模型返回为空' }
        text = text.replace(/^\uFEFF/, '')
        const fence = /^```(?:json)?\s*([\s\S]*?)\s*```$/i.exec(text)
        if (fence) text = fence[1].trim()
        let parsed = null
        try {
            parsed = JSON.parse(text)
        } catch (e) {
            const start = text.indexOf('{')
            const end = text.lastIndexOf('}')
            if (start >= 0 && end > start) {
                try { parsed = JSON.parse(text.slice(start, end + 1)) } catch (err) { parsed = null }
            }
        }
        if (!parsed) return { items: [], dropped: 0, error: '模型返回内容不是合法 JSON' }
        let list = null
        if (Array.isArray(parsed)) list = parsed
        else if (Array.isArray(parsed.items)) list = parsed.items
        else if (Array.isArray(parsed.issues)) list = parsed.issues
        else if (Array.isArray(parsed.results)) list = parsed.results
        if (!list) return { items: [], dropped: 0, error: '模型返回 JSON 缺少 items 数组' }
        const items = []
        const seen = new Set()
        let dropped = 0
        for (let i = 0; i < list.length; i++) {
            const entry = list[i]
            if (!entry || typeof entry !== 'object') { dropped++; continue }
            const id = entry.id == null ? '' : String(entry.id)
            const fixed = typeof entry.fixed === 'string' ? entry.fixed
                : (typeof entry.replacement === 'string' ? entry.replacement
                    : (typeof entry.text === 'string' ? entry.text : ''))
            if (!id || typeof fixed !== 'string' || seen.has(id)) { dropped++; continue }
            seen.add(id)
            items.push({
                id: id,
                fixed: fixed,
                reason: typeof entry.reason === 'string' ? entry.reason : '',
                confidence: entry.confidence === 'low' ? 'low' : 'high'
            })
        }
        return { items: items, dropped: dropped, error: null }
    }

    function hasStructuralChars(text) {
        return /[\n\t/]/.test(text)
    }

    function buildAiIssues(paragraphs, rawText, options) {
        const opts = options || {}
        const parsed = parseAiResponse(rawText)
        if (parsed.error) return { issues: [], dropped: parsed.dropped, error: parsed.error }
        const byId = {}
        for (let i = 0; i < paragraphs.length; i++) {
            const p = paragraphs[i]
            if (p.batchId) {
                byId[String(p.batchId)] = p
                byId[String(p.batchId).replace(/^p/i, '')] = p
            }
            if (p.para != null) byId[String(p.para)] = p
        }
        const issues = []
        let dropped = parsed.dropped
        for (let i = 0; i < parsed.items.length; i++) {
            const item = parsed.items[i]
            const rawId = String(item.id == null ? '' : item.id).trim()
            const bareId = rawId.replace(/^p/i, '')
            const paragraph = byId[rawId] || byId[bareId] || byId['p' + bareId]
            if (!paragraph) { dropped++; continue }
            const originalText = paragraph.text
            let fixed = item.fixed.replace(/\r\n/g, '\n')
            if (fixed === originalText) continue
            if (!fixed.trim() && originalText.trim()) { dropped++; continue }
            const hasObject = !!(paragraph.flags && paragraph.flags.object)
            const hunks = diffTexts(originalText, fixed)
            if (!hunks.length) continue
            const tooLarge = originalText.length > 0 &&
                Math.abs(fixed.length - originalText.length) / originalText.length > 0.6
            const countNewlines = function (value) { return (String(value).match(/\n/g) || []).length }
            const newlineChanged = countNewlines(fixed) !== countNewlines(originalText)
            let reason = item.reason || 'AI 建议'
            let confidence = item.confidence === 'low' ? 'low' : 'high'
            if (tooLarge || newlineChanged) {
                confidence = 'low'
                reason += '（模型改动过大，请核对）'
            }
            let useWhole = false
            for (let h = 0; h < hunks.length; h++) {
                const hunk = hunks[h]
                if (hasStructuralChars(hunk.original) || hasStructuralChars(hunk.suggestion)) {
                    useWhole = true
                }
            }
            if (useWhole) {
                if (hasObject) { dropped++; continue }
                if (!fixed.trim()) { dropped++; continue }
                issues.push(finishIssue({
                    source: 'ai',
                    ruleId: 'ai',
                    rule: 'ai',
                    type: 'ai',
                    level: 'suggest',
                    confidence: confidence,
                    para: paragraph.para,
                    paraHash: paragraph.hash,
                    start: 0,
                    end: originalText.length,
                    original: originalText,
                    suggestion: fixed,
                    reason: reason,
                    status: 'open',
                    wholeParagraph: true,
                    offsetRisk: !!(paragraph.flags && paragraph.flags.offsetRisk),
                    _text: originalText
                }))
                continue
            }
            if (hasObject) {
                let skipped = false
                for (let h = 0; h < hunks.length; h++) {
                    if (/[/]/.test(hunks[h].original) || /[/]/.test(hunks[h].suggestion)) skipped = true
                }
                if (skipped) { dropped++; continue }
            }
            for (let h = 0; h < hunks.length; h++) {
                const hunk = hunks[h]
                if (!hunk.original && !hunk.suggestion) continue
                const issue = finishIssue({
                    source: 'ai',
                    ruleId: 'ai',
                    rule: 'ai',
                    type: 'ai',
                    level: 'suggest',
                    confidence: confidence,
                    para: paragraph.para,
                    paraHash: paragraph.hash,
                    start: hunk.start,
                    end: hunk.end,
                    original: hunk.original,
                    suggestion: hunk.suggestion,
                    reason: reason,
                    status: 'open',
                    offsetRisk: !!(paragraph.flags && paragraph.flags.offsetRisk),
                    _text: originalText
                })
                issues.push(issue)
            }
        }
        return { issues: issues, dropped: dropped, error: null }
    }

    function mergeIssues(existingOpen, newOpen) {
        const combined = (existingOpen || []).concat(newOpen || [])
        const wholeByPara = {}
        for (let i = 0; i < combined.length; i++) {
            const issue = combined[i]
            if (issue.source === 'ai' && issue.wholeParagraph) {
                if (!wholeByPara[issue.para]) wholeByPara[issue.para] = issue
            }
        }
        const candidates = []
        const folded = []
        for (let i = 0; i < combined.length; i++) {
            const issue = combined[i]
            if (issue.source === 'base') {
                if (issue.foldedBy) delete issue.foldedBy
                const whole = wholeByPara[issue.para]
                if (whole) {
                    issue.foldedBy = whole.id
                    folded.push(issue)
                    continue
                }
                candidates.push(issue)
                continue
            }
            const whole = wholeByPara[issue.para]
            if (whole && whole !== issue) continue
            candidates.push(issue)
        }
        const foldedCount = {}
        for (let i = 0; i < folded.length; i++) {
            const para = folded[i].para
            foldedCount[para] = (foldedCount[para] || 0) + 1
        }
        for (let para in wholeByPara) {
            if (Object.prototype.hasOwnProperty.call(wholeByPara, para)) {
                wholeByPara[para].folded = foldedCount[para] || 0
            }
        }
        const byPara = {}
        for (let i = 0; i < candidates.length; i++) {
            const issue = candidates[i]
            if (!byPara[issue.para]) byPara[issue.para] = []
            byPara[issue.para].push(issue)
        }
        const accepted = []
        for (let para in byPara) {
            if (!Object.prototype.hasOwnProperty.call(byPara, para)) continue
            const picked = pickNonOverlapping(byPara[para])
            for (let i = 0; i < picked.length; i++) accepted.push(picked[i])
        }
        return accepted.concat(folded)
    }

    function withAiIssues(existingIssues, aiIssues, batchParagraphs) {
        const batchParas = new Set()
        const batchHashes = new Set()
        for (let i = 0; i < (batchParagraphs || []).length; i++) {
            batchParas.add(batchParagraphs[i].para)
            batchHashes.add(batchParagraphs[i].hash)
        }
        const kept = []
        const baseOpen = []
        for (let i = 0; i < existingIssues.length; i++) {
            const issue = existingIssues[i]
            if (issue.status === 'open' && issue.source === 'ai' && (batchParas.has(issue.para) || batchHashes.has(issue.paraHash))) {
                continue
            }
            if (issue.status === 'open' && issue.source === 'base') {
                baseOpen.push(issue)
                continue
            }
            kept.push(issue)
        }
        const open = mergeIssues(baseOpen, (aiIssues || []).slice())
        return kept.concat(open)
    }

    function sortIssues(issues) {
        return issues.slice().sort(function (a, b) {
            const pa = a.para == null ? 999999 : a.para
            const pb = b.para == null ? 999999 : b.para
            if (pa !== pb) return pa - pb
            if (a.start !== b.start) return a.start - b.start
            return String(a.id || '').localeCompare(String(b.id || ''))
        })
    }

    function applyOrder(issues) {
        return issues.slice().sort(function (a, b) {
            if (a.para !== b.para) return a.para - b.para
            if (a.start !== b.start) return b.start - a.start
            return (b.end - b.start) - (a.end - a.start)
        })
    }

    // 增量重锚与重算：
    // - applied 归档原样保留（不重算、不失效）
    // - 未变段落的 open 项按段落哈希重锚
    // - 变动段落重跑基础规则；AI open 项转 stale
    // - ignored 按身份键保留
    function reconcile(prev, paragraphs, config, options) {
        const opts = options || {}
        const full = opts.full === true
        const prevList = (prev && Array.isArray(prev.paragraphs)) ? prev.paragraphs : []
        const prevIssues = (prev && Array.isArray(prev.issues)) ? prev.issues : []
        const prevHashSet = new Set(prevList.map(function (p) { return p.hash }))

        // 段落重映射：同一哈希按顺序匹配
        const pending = {}
        const paraByIndex = {}
        for (let i = 0; i < paragraphs.length; i++) {
            const p = paragraphs[i]
            if (!pending[p.hash]) pending[p.hash] = []
            pending[p.hash].push(p.para)
            paraByIndex[p.para] = p
        }
        const oldParaToNew = {}
        for (let i = 0; i < prevList.length; i++) {
            const oldPara = prevList[i]
            const queue = pending[oldPara.hash]
            if (queue && queue.length) oldParaToNew[oldPara.para] = queue.shift()
        }
        const dirtyParas = {}
        if (full) {
            for (let i = 0; i < paragraphs.length; i++) dirtyParas[paragraphs[i].para] = paragraphs[i]
        } else {
            for (let i = 0; i < paragraphs.length; i++) {
                const p = paragraphs[i]
                if (!prevHashSet.has(p.hash)) dirtyParas[p.para] = p
            }
        }

        const applied = []
        const appliedGroups = {}
        const appliedOrder = []
        const appliedClaimed = {}
        const ignoredPool = {}
        const ignoredList = []
        const stale = []
        const prevBaseOpen = []
        const prevAiOpen = []

        for (let i = 0; i < prevIssues.length; i++) {
            const issue = prevIssues[i]
            if (issue.status === 'applied') {
                let group = appliedGroups[issue.para]
                if (!group) {
                    group = { oldPara: issue.para, issues: [], afterText: '', appliedAt: -1 }
                    appliedGroups[issue.para] = group
                    appliedOrder.push(group)
                }
                group.issues.push(issue)
                const appliedAt = Number(issue.appliedAt) || 0
                if (issue.afterText && appliedAt >= group.appliedAt) {
                    group.appliedAt = appliedAt
                    group.afterText = issue.afterText
                }
                continue
            }
            if (issue.status === 'ignored') {
                ignoredPool[issue.key || identityKey(issue)] = issue
                ignoredList.push(issue)
                continue
            }
            if (issue.status === 'stale') {
                if (!full) stale.push(issue)
                continue
            }
            if (issue.status !== 'open') continue
            const mapped = oldParaToNew[issue.para]
            if (issue.source === 'ai') {
                const target = mapped != null ? paraByIndex[mapped] : null
                if (!target || issue.paraHash !== target.hash) {
                    stale.push(Object.assign({}, issue, {
                        status: 'stale',
                        staleReason: target ? '段落已修改' : '段落已删除'
                    }))
                } else {
                    prevAiOpen.push(Object.assign({}, issue, { para: mapped }))
                }
            } else {
                if (mapped != null && !dirtyParas[mapped]) {
                    prevBaseOpen.push(Object.assign({}, issue, { para: mapped }))
                }
            }
        }

        // 优先保留原位的修正结果，避免移位记录抢占另一段的撤回位置。
        for (const group of appliedOrder) {
            const current = paraByIndex[group.oldPara]
            if (group.afterText && current && current.text === group.afterText) {
                group.target = group.oldPara
                appliedClaimed[group.target] = true
            }
        }
        for (const group of appliedOrder) {
            let target = group.target
            if (target == null) {
                target = oldParaToNew[group.oldPara]
                if (group.afterText && (target == null || paraByIndex[target].text !== group.afterText)) {
                    // 原文可能在其他段重复，仅从尚未配对的段落中查找修正后的文本。
                    const candidates = pending[hashText(group.afterText)] || []
                    target = candidates.find(function (para) {
                        return !appliedClaimed[para] && paraByIndex[para].text === group.afterText
                    })
                }
                if (target == null || appliedClaimed[target]) continue
            }
            appliedClaimed[target] = true
            for (let k = 0; k < group.issues.length; k++) {
                applied.push(Object.assign({}, group.issues[k], { para: target }))
            }
        }

        // 重跑变动段落的基础规则
        const freshBase = []
        const dirtyList = Object.keys(dirtyParas).map(function (key) { return dirtyParas[key] })
        const computed = computeBaseIssues(dirtyList, config)
        const computedByKey = {}
        for (let i = 0; i < computed.length; i++) {
            computedByKey[computed[i].key] = computed[i]
        }
        for (let i = 0; i < computed.length; i++) {
            const issue = computed[i]
            if (ignoredPool[issue.key]) continue
            freshBase.push(issue)
        }
        const seenIgnored = new Set()
        const ignored = []
        for (let i = 0; i < ignoredList.length; i++) {
            const issue = ignoredList[i]
            const key = issue.key || identityKey(issue)
            if (seenIgnored.has(key)) continue
            seenIgnored.add(key)
            const fresh = computedByKey[key]
            if (fresh) {
                ignored.push(Object.assign({}, issue, {
                    para: fresh.para,
                    paraHash: fresh.paraHash,
                    start: fresh.start,
                    end: fresh.end,
                    ctxBefore: fresh.ctxBefore,
                    ctxAfter: fresh.ctxAfter,
                    occurrence: fresh.occurrence
                }))
                continue
            }
            const mapped = oldParaToNew[issue.para]
            if (mapped != null && dirtyParas[mapped]) continue
            if (mapped != null) ignored.push(Object.assign({}, issue, { para: mapped }))
        }

        const open = mergeIssues(prevBaseOpen.concat(freshBase), prevAiOpen.filter(function (ia) {
            return ia.status !== 'stale'
        }))
        const issueList = sortIssues(applied.concat(ignored, open, dedupeStale(stale)))
        return {
            issues: issueList,
            dirtyCount: dirtyList.length,
            stats: {
                dirty: dirtyList.length,
                reused: prevBaseOpen.length,
                added: freshBase.length,
                stale: stale.length
            }
        }
    }

    function dedupeStale(list) {
        const seen = new Set()
        return list.filter(function (issue) {
            const key = issue.id || identityKey(issue)
            if (seen.has(key)) return false
            seen.add(key)
            return true
        })
    }

    function splitBatches(paragraphs, maxChars) {
        const limit = Math.max(300, Number(maxChars) || 1500)
        const batches = []
        let current = []
        let length = 0
        for (let i = 0; i < paragraphs.length; i++) {
            const paragraph = paragraphs[i]
            if (!paragraph.text || !paragraph.text.trim()) continue
            const cost = paragraph.text.length + 8
            if (current.length && length + cost > limit) {
                batches.push(current)
                current = []
                length = 0
            }
            current.push(paragraph)
            length += cost
        }
        if (current.length) batches.push(current)
        return batches
    }

    function countByType(issues, status) {
        const result = { typo: 0, punct: 0, format: 0, spacing: 0, ai: 0, total: 0 }
        for (let i = 0; i < (issues || []).length; i++) {
            const issue = issues[i]
            if (status && issue.status !== status) continue
            if (issue.foldedBy) continue
            result[issue.type] = (result[issue.type] || 0) + 1
            result.total++
        }
        return result
    }

    function locateOccurrence(text, issue) {
        const original = issue.original
        if (!original) return -1
        const matches = []
        let index = 0
        while (true) {
            const found = text.indexOf(original, index)
            if (found < 0) break
            matches.push(found)
            index = found + Math.max(1, original.length)
        }
        if (!matches.length) return -1
        const ctxBefore = String(issue.ctxBefore || '')
        const ctxAfter = String(issue.ctxAfter || '')
        const contextual = matches.filter(function (found) {
            const before = text.slice(Math.max(0, found - ctxBefore.length), found)
            const after = text.slice(found + original.length, found + original.length + ctxAfter.length)
            const beforeOk = !ctxBefore || before.endsWith(ctxBefore) || ctxBefore.endsWith(before) || before === ctxBefore.slice(ctxBefore.length - before.length)
            const afterOk = !ctxAfter || after.startsWith(ctxAfter) || ctxAfter.startsWith(after) || after === ctxAfter.slice(0, after.length)
            return beforeOk && afterOk
        })
        const pool = contextual.length ? contextual : matches
        if (pool.length === 1) return pool[0]
        const occurrence = Number(issue.occurrence) || 0
        if (occurrence < pool.length) return pool[occurrence]
        if (issue.start >= 0 && issue.start + original.length <= text.length &&
            text.substr(issue.start, original.length) === original) return issue.start
        return pool[0]
    }

    const api = {
        TYPE_PRIORITY: TYPE_PRIORITY,
        CATEGORY_LABEL: CATEGORY_LABEL,
        hashText: hashText,
        identityKey: identityKey,
        issueId: issueId,
        contextSlice: contextSlice,
        countBefore: countBefore,
        chineseToNumber: chineseToNumber,
        scanParagraphText: scanParagraphText,
        computeBaseIssues: computeBaseIssues,
        diffTexts: diffTexts,
        parseAiResponse: parseAiResponse,
        buildAiIssues: buildAiIssues,
        mergeIssues: mergeIssues,
        withAiIssues: withAiIssues,
        sortIssues: sortIssues,
        applyOrder: applyOrder,
        reconcile: reconcile,
        splitBatches: splitBatches,
        countByType: countByType,
        locateOccurrence: locateOccurrence
    }

    global.GwProof = api
})(window)
