(function (global) {
    const api = global.GwApi
    const TEMPLATE_PREFIX = 'XKL_GW_HEADING_L'

    const LEVEL_SPECS = {
        1: { style: 39, format: '%1、' },
        2: { style: 39, format: '（%1）' },
        3: { style: 0, format: '%1.' },
        4: { style: 0, format: '（%1）' }
    }

    const NUMBER_PATTERNS = {
        1: /^[ \t\u3000]*[一二三四五六七八九十百零〇两]+、[ \t\u3000]*/,
        2: /^[ \t\u3000]*[（(][一二三四五六七八九十百零〇两]+[）)][ \t\u3000]*/,
        3: /^[ \t\u3000]*\d+(?:[．](?!\d)|、|\.(?!\d))[ \t\u3000]*/,
        4: /^[ \t\u3000]*[（(]\d+[）)][ \t\u3000]*/
    }

    const MANUAL_PATTERNS = [
        {
            level: 1,
            regex: /^([ \t\u3000]*)([一二三四五六七八九十百零〇两]+)、[ \t\u3000]*/,
            format: function (space, number) { return space + number + '、' }
        },
        {
            level: 2,
            regex: /^([ \t\u3000]*)[（(]([一二三四五六七八九十百零〇两]+)[）)][ \t\u3000]*/,
            format: function (space, number) { return space + '（' + number + '）' }
        },
        {
            level: 3,
            regex: /^([ \t\u3000]*)(\d+)(?:[．](?!\d)|、|\.(?!\d))[ \t\u3000]*/,
            format: function (space, number) { return space + number + '.' }
        },
        {
            level: 4,
            regex: /^([ \t\u3000]*)[（(](\d+)[）)][ \t\u3000]*/,
            format: function (space, number) { return space + '（' + number + '）' }
        }
    ]

    let cachedDoc = null
    let cachedTemplates = {}
    let cachedSignatures = {}

    function templateSignature(level) {
        const spec = LEVEL_SPECS[level]
        const font = api.FONTS && api.FONTS['title' + level]
        return [
            spec.style,
            spec.format,
            font ? font.name : '',
            font ? font.size : '',
            font && font.bold ? 1 : 0,
            font && font.italic ? 1 : 0
        ].join('|')
    }

    function applyTemplateProps(template, level, includeStartAt) {
        const spec = LEVEL_SPECS[level]
        try {
            const listLevel = template.ListLevels.Item(1)
            listLevel.NumberStyle = spec.style
            listLevel.NumberFormat = spec.format
            listLevel.TrailingCharacter = api.ENUM.trailingNone
            listLevel.NumberPosition = 0
            listLevel.TextPosition = 0
            listLevel.Alignment = 0
            if (includeStartAt) listLevel.StartAt = 1

            const font = api.FONTS && api.FONTS['title' + level]
            if (font) {
                listLevel.Font.Name = font.name
                listLevel.Font.NameFarEast = font.name
                listLevel.Font.Size = font.size
                listLevel.Font.Bold = font.bold ? 1 : 0
                listLevel.Font.Italic = font.italic ? 1 : 0
            }
        } catch (e) {
            console.warn('设置' + level + '级编号模板失败', e)
        }
    }

    function getHeadingTemplate(doc, level) {
        if (cachedDoc !== doc) {
            cachedDoc = doc
            cachedTemplates = {}
            cachedSignatures = {}
        }

        const signature = templateSignature(level)
        if (cachedTemplates[level] && cachedSignatures[level] === signature) {
            return cachedTemplates[level]
        }

        const name = TEMPLATE_PREFIX + level
        const templates = doc.ListTemplates

        for (let i = 1; i <= templates.Count; i++) {
            const template = templates.Item(i)
            try {
                if (template.Name === name) {
                    applyTemplateProps(template, level, false)
                    cachedTemplates[level] = template
                    cachedSignatures[level] = signature
                    return template
                }
            } catch (e) {
                // 内置模板可能没有可读名称
            }
        }

        let template
        let created = false
        try {
            template = templates.Add(true, name)
            created = true
        } catch (e) {
            template = templates.Add(true)
        }
        applyTemplateProps(template, level, created)
        cachedTemplates[level] = template
        cachedSignatures[level] = signature
        return template
    }

    function syncAutoNumberFont(paragraph, level) {
        try {
            const template = paragraph.Range.ListFormat.ListTemplate
            if (!template || template.Name !== TEMPLATE_PREFIX + level) return
            const font = api.FONTS && api.FONTS['title' + level]
            const listLevel = template.ListLevels.Item(1)
            if (font && (listLevel.Font.Name !== font.name || listLevel.Font.Size !== font.size)) {
                applyTemplateProps(template, level, false)
            }
            cachedTemplates[level] = template
            cachedSignatures[level] = templateSignature(level)
        } catch (e) { }
    }

    function hasAutoNumber(paragraph) {
        try {
            const format = paragraph.Range.ListFormat
            const listString = format.ListString
            if (listString && String(listString).trim()) return true
            return typeof format.ListType === 'number' && format.ListType > 0
        } catch (e) {
            return false
        }
    }

    function stripManualNumber(paragraph) {
        if (hasAutoNumber(paragraph)) return
        const text = paragraph.Range.Text
        const info = parseManual(text)
        if (!info) return

        const doc = api.getDocument()
        const start = paragraph.Range.Start
        doc.Range(start, start + info.length).Delete()
    }

    function setParagraphFont(paragraph, font) {
        if (!font) return
        api.setRangeFont(paragraph.Range.Font, font)
    }

    function applyParagraphFormat(paragraph, level) {
        const font = api.FONTS && api.FONTS['title' + level]
        setParagraphFont(paragraph, font)
        paragraph.OutlineLevel = level + 1
        paragraph.Alignment = 3
        try {
            paragraph.CharacterUnitLeftIndent = 0
            paragraph.LeftIndent = 0
        } catch (e) { }
        try {
            paragraph.CharacterUnitFirstLineIndent = 2
        } catch (e) { }
        try {
            paragraph.Format.SpaceBefore = 0
            paragraph.Format.SpaceAfter = 0
        } catch (e) { }
    }

    function readListValue(paragraph) {
        try {
            const value = Number(paragraph.Range.ListFormat.ListValue)
            return value > 0 ? value : 0
        } catch (e) {
            return 0
        }
    }

    // WPS 的 ApplyListTemplate 不认 ContinuePreviousList，单段套用都会新建列表从 1 开始；
    // 续号改为先找前一个同级自动编号段落，再用模板 StartAt 指定本段起始序号
    function findPreviousNumberedValue(paragraph, level) {
        let current = paragraph
        for (let guard = 0; guard < 100000; guard++) {
            let previous = null
            try { previous = current.Previous(1) } catch (e) { break }
            if (!previous) break
            if (hasAutoNumber(previous) && currentLevel(previous) === level) {
                const value = readListValue(previous)
                if (value > 0) return value
            }
            current = previous
        }
        return 0
    }

    function applyNumberRun(doc, template, items, run, startNumber) {
        const first = items[run.start]
        const last = items[run.end]
        let target = null
        if (run.start === run.end) {
            target = first.Range
        } else {
            try {
                target = doc.Range(first.Range.Start, last.Range.End)
            } catch (e) {
                target = null
            }
        }
        if (!target) target = first.Range
        let listLevel = null
        let previousStart = 1
        try {
            listLevel = template.ListLevels.Item(1)
            previousStart = Number(listLevel.StartAt) || 1
            if (startNumber > 1) listLevel.StartAt = startNumber
        } catch (e) { listLevel = null }
        try {
            target.ListFormat.ApplyListTemplate(template, false)
        } finally {
            if (listLevel && startNumber > 1) {
                try { listLevel.StartAt = previousStart } catch (e) { }
            }
        }
    }

    function applyToRange(range, level, options) {
        if (!LEVEL_SPECS[level]) return
        const opts = options || {}
        const doc = api.getDocument()
        const paragraphs = range.Paragraphs
        const count = paragraphs.Count || 0
        if (!count) return

        const items = []
        for (let i = 1; i <= count; i++) items.push(paragraphs.Item(i))

        // 从后往前清理手工编号，避免前段删字后后续段落定位偏移
        for (let i = items.length - 1; i >= 0; i--) {
            stripManualNumber(items[i])
        }

        const template = getHeadingTemplate(doc, level)
        if (opts.restart) applyTemplateProps(template, level, true)
        const restart = opts.restart === true
        const keep = []
        for (let i = 0; i < items.length; i++) {
            keep.push(!restart && hasAutoNumber(items[i]) && currentLevel(items[i]) === level)
        }
        // 旧版本逐段套用会留下每段都从 1 开始的断号列表；连续保留段序号不能递增时重排整组
        let groupStart = 0
        while (groupStart < items.length) {
            if (!keep[groupStart]) { groupStart++; continue }
            let groupEnd = groupStart
            while (groupEnd + 1 < items.length && keep[groupEnd + 1]) groupEnd++
            if (groupEnd > groupStart) {
                let previous = readListValue(items[groupStart])
                let continuous = previous > 0
                for (let k = groupStart + 1; k <= groupEnd; k++) {
                    const value = readListValue(items[k])
                    if (value !== previous + 1) {
                        continuous = false
                        break
                    }
                    previous = value
                }
                if (!continuous) {
                    for (let k = groupStart; k <= groupEnd; k++) keep[k] = false
                }
            }
            groupStart = groupEnd + 1
        }

        for (let i = 0; i < items.length; i++) {
            if (keep[i] || !hasAutoNumber(items[i])) continue
            try { items[i].Range.ListFormat.RemoveNumbers(1) } catch (e) { }
        }

        // 连续未编号段一次套用整段 Range，WPS 才会按顺序连续编号；
        // 已带目标层级自动编号的段落保留原编号，后续段落接着它的序号继续
        let previousValue = restart ? 0 : findPreviousNumberedValue(items[0], level)
        let i = 0
        while (i < items.length) {
            if (keep[i]) {
                previousValue = readListValue(items[i])
                i++
                continue
            }
            let end = i
            while (end + 1 < items.length && !keep[end + 1]) end++
            let startNumber = restart ? 1 : previousValue + 1
            if (startNumber < 1) startNumber = 1
            applyNumberRun(doc, template, items, { start: i, end: end }, startNumber)
            previousValue = startNumber + (end - i)
            i = end + 1
        }

        for (let k = 0; k < items.length; k++) {
            applyParagraphFormat(items[k], level)
        }
    }

    function setLevel(level) {
        if (!LEVEL_SPECS[level]) return
        api.withBulk('设置' + level + '级标题', function () {
            applyToRange(api.getSelection().Range, level)
        })
    }

    function currentLevel(paragraph) {
        let outline = 0
        try { outline = Number(paragraph.OutlineLevel) || 0 } catch (e) { }
        if (outline === 1) return 0
        if (outline >= 2 && outline <= 5) return outline - 1

        const text = paragraph.Range.Text || ''
        for (let level = 1; level <= 4; level++) {
            if (NUMBER_PATTERNS[level].test(text)) return level
        }
        return 0
    }

    function changeSelectionLevel(delta) {
        const paragraphs = api.getSelection().Paragraphs
        const count = paragraphs.Count || 0
        const plan = []
        let boundary = 0

        for (let i = 1; i <= count; i++) {
            const paragraph = paragraphs.Item(i)
            if (hasAutoNumber(paragraph)) {
                const base = currentLevel(paragraph)
                if (!base) continue
                const target = Math.max(1, Math.min(4, base + delta))
                if (target === base) {
                    if (!boundary) boundary = base
                    continue
                }
                plan.push({ type: 'auto', paragraph: paragraph, target: target })
                continue
            }
            const info = parseManual(paragraph.Range.Text)
            if (!info) continue
            const target = Math.max(1, Math.min(4, info.level + delta))
            if (target === info.level) {
                if (!boundary) boundary = info.level
                continue
            }
            plan.push({ type: 'manual', paragraph: paragraph, info: info, target: target })
        }

        if (!plan.length) {
            if (boundary) api.notify('当前已是' + boundary + '级标题')
            else api.notify('当前段落不是标题，无法调整级别')
            return
        }

        api.withBulk('调整标题级别', function () {
            for (let i = 0; i < plan.length; i++) {
                const item = plan[i]
                if (item.type === 'manual') {
                    const number = convertNumberForLevel(item.info.number, item.target)
                    const next = MANUAL_PATTERNS[item.target - 1].format(item.info.space, number)
                    replaceParagraphPrefix(item.paragraph, item.info.length, next)
                    applyParagraphFormat(item.paragraph, item.target)
                } else {
                    applyToRange(item.paragraph.Range, item.target)
                }
            }
        })
    }

    function parseManual(text) {
        for (let i = 0; i < MANUAL_PATTERNS.length; i++) {
            const pattern = MANUAL_PATTERNS[i]
            const match = text.match(pattern.regex)
            if (match) {
                return {
                    level: pattern.level,
                    space: match[1] || '',
                    number: match[2],
                    length: match[0].length,
                    format: pattern.format
                }
            }
        }
        return null
    }

    function replaceParagraphPrefix(paragraph, length, text) {
        const start = paragraph.Range.Start
        api.getDocument().Range(start, start + length).Text = text
    }

    function replacePrefixInXml(paragraph, length, text) {
        const xml = global.GwDocXml
        if (!xml || typeof xml.textNodes !== 'function') return false
        const nodes = xml.textNodes(paragraph)
        if (!nodes.length) return false
        const firstText = nodes[0].textContent || ''
        // 前缀跨越制表符或拆到多个 run 时，不强行拼，交给旧路径
        const original = xml.paragraphText(paragraph)
        if (!original.slice(0, length) || firstText.indexOf(original.slice(0, length)) !== 0) return false
        let remaining = length
        let first = true
        for (let i = 0; i < nodes.length && remaining > 0; i++) {
            const nodeText = nodes[i].textContent || ''
            if (remaining >= nodeText.length) {
                nodes[i].textContent = first ? text : ''
                remaining -= nodeText.length
                first = false
            } else {
                nodes[i].textContent = (first ? text : '') + nodeText.slice(remaining)
                remaining = 0
                first = false
            }
        }
        return remaining === 0
    }

    function correctNumbersXml() {
        const xml = global.GwDocXml
        if (!xml || typeof xml.open !== 'function') return null
        const started = Date.now()
        try {
            const session = xml.open()
            if (xml.hasRiskyMarkup(session, { allowComments: true, allowDrawings: true })) {
                api.perfLog('标题编号修正', 0, 'XML跳过 risky')
                return null
            }
            const paragraphs = xml.paragraphs(session, true)
            let changed = 0
            let autoSkipped = 0
            for (let i = 0; i < paragraphs.length; i++) {
                const paragraph = paragraphs[i]
                if (xml.hasNumbering(paragraph)) {
                    autoSkipped++
                    continue
                }
                const text = xml.paragraphText(paragraph)
                const fixed = normalizeManualNumber(text)
                if (!fixed || fixed.text === text.slice(0, fixed.length)) continue
                if (!replacePrefixInXml(paragraph, fixed.length, fixed.text)) return null
                changed++
            }
            if (!changed) return { changed: 0, autoSkipped: autoSkipped }
            const expected = xml.fullText(session.documentNode)
            xml.markDirty(session)
            xml.write(session, expected, { formatSample: 5 })
            api.perfLog('标题编号修正', Date.now() - started,
                'XML changed=' + changed + ' auto=' + autoSkipped)
            return { changed: changed, autoSkipped: autoSkipped }
        } catch (e) {
            if (e && e.fatal) throw e
            api.perfLog('标题编号修正回退', 0, 'exception:' + ((e && e.message) || e))
            return null
        }
    }

    function chineseToNumber(text) {
        if (/^\d+$/.test(text)) return Number(text)
        const digits = { '零': 0, '〇': 0, '一': 1, '二': 2, '两': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9 }
        let total = 0
        let section = 0
        let number = 0

        for (let i = 0; i < text.length; i++) {
            const ch = text.charAt(i)
            if (digits[ch] !== undefined) {
                number = digits[ch]
            } else if (ch === '十') {
                section += (number || 1) * 10
                number = 0
            } else if (ch === '百') {
                section += (number || 1) * 100
                number = 0
            }
        }
        total += section + number
        return total
    }

    function numberToChinese(value) {
        const digits = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九']
        if (value <= 10) return value === 10 ? '十' : digits[value]
        if (value < 20) return '十' + digits[value % 10]
        if (value < 100) {
            const tens = Math.floor(value / 10)
            const ones = value % 10
            return digits[tens] + '十' + (ones ? digits[ones] : '')
        }
        return String(value)
    }

    function convertNumberForLevel(number, targetLevel) {
        const value = chineseToNumber(number)
        if (!value || value < 1) return number
        return targetLevel <= 2 ? numberToChinese(value) : String(value)
    }

    function normalizeManualNumber(text) {
        let match = text.match(/^([ \t\u3000]*)([一二三四五六七八九十百零〇两]+)[．.。，,][ \t\u3000]*/)
        if (match) return { length: match[0].length, text: match[1] + match[2] + '、' }

        match = text.match(/^([ \t\u3000]*)[（(]([一二三四五六七八九十百零〇两]+)[）)][、，,．.]?[ \t\u3000]*/)
        if (match) return { length: match[0].length, text: match[1] + '（' + match[2] + '）' }

        match = text.match(/^([ \t\u3000]*)(\d+)[、。．][ \t\u3000]*(?!\d)/)
        if (match) return { length: match[0].length, text: match[1] + match[2] + '.' }

        match = text.match(/^([ \t\u3000]*)[（(](\d+)[）)][、，,．.]?[ \t\u3000]*/)
        if (match) return { length: match[0].length, text: match[1] + '（' + match[2] + '）' }

        return null
    }

    function correctNumbers() {
        if (!confirm('将检查并修正全文中的手工标题编号，是否继续？')) return

        const xmlResult = correctNumbersXml()
        if (xmlResult) {
            if (!xmlResult.changed) {
                api.notify(xmlResult.autoSkipped
                    ? '未发现需要修正的手工编号，自动编号由列表模板控制'
                    : '未发现需要修正的编号')
            } else {
                api.notify('已修正 ' + xmlResult.changed + ' 处标题编号')
            }
            return
        }

        const doc = api.getDocument()
        let changed = 0
        let autoSkipped = 0

        function work() {
            api.withBulk('标题编号修正', function () {
                const paragraphs = doc.Paragraphs
                for (let i = paragraphs.Count; i >= 1; i--) {
                    const paragraph = paragraphs.Item(i)
                    if (hasAutoNumber(paragraph)) {
                        autoSkipped++
                        continue
                    }

                    const text = paragraph.Range.Text
                    const fixed = normalizeManualNumber(text)
                    if (!fixed || fixed.text === text.slice(0, fixed.length)) continue
                    replaceParagraphPrefix(paragraph, fixed.length, fixed.text)
                    changed++
                }
            })
            return {
                summary: changed
                    ? '修正 ' + changed + ' 处'
                    : (autoSkipped ? '未发现需要修正的手工编号' : '未发现需要修正的编号')
            }
        }

        const total = doc.Paragraphs.Count || 0
        if (api.runTask && total > 200) {
            return api.runTask({
                title: '标题编号修正',
                total: total,
                delay: 0,
                cancelable: false,
                doneText: '标题编号修正完成',
                work: work
            })
        }

        work()
        if (!changed) {
            api.notify(autoSkipped
                ? '未发现需要修正的手工编号，自动编号由列表模板控制'
                : '未发现需要修正的编号')
        }
    }

    function promote() {
        changeSelectionLevel(-1)
    }

    function demote() {
        changeSelectionLevel(1)
    }

    global.GwHeading = {
        setLevel: setLevel,
        applyToRange: applyToRange,
        currentLevel: currentLevel,
        promote: promote,
        demote: demote,
        parseManual: parseManual,
        syncAutoNumberFont: syncAutoNumberFont,
        correctNumbers: correctNumbers
    }
})(window)
