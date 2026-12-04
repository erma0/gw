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
        1: /^\s*[一二三四五六七八九十百零〇两]+、\s*/,
        2: /^\s*[（(][一二三四五六七八九十百零〇两]+[）)]\s*/,
        3: /^\s*\d+[.．、]\s*/,
        4: /^\s*[（(]\d+[）)]\s*/
    }

    const MANUAL_PATTERNS = [
        {
            level: 1,
            regex: /^(\s*)([一二三四五六七八九十百零〇两]+)、\s*/,
            format: function (space, number) { return space + number + '、' }
        },
        {
            level: 2,
            regex: /^(\s*)[（(]([一二三四五六七八九十百零〇两]+)[）)]\s*/,
            format: function (space, number) { return space + '（' + number + '）' }
        },
        {
            level: 3,
            regex: /^(\s*)(\d+)[.．、]\s*/,
            format: function (space, number) { return space + number + '.' }
        },
        {
            level: 4,
            regex: /^(\s*)[（(](\d+)[）)]\s*/,
            format: function (space, number) { return space + '（' + number + '）' }
        }
    ]

    function applyTemplateProps(template, level) {
        const spec = LEVEL_SPECS[level]
        try {
            const listLevel = template.ListLevels.Item(1)
            listLevel.NumberStyle = spec.style
            listLevel.NumberFormat = spec.format
            listLevel.TrailingCharacter = api.ENUM.trailingNone
            listLevel.NumberPosition = 0
            listLevel.TextPosition = 0
            listLevel.Alignment = 0
            listLevel.StartAt = 1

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
        const name = TEMPLATE_PREFIX + level
        const templates = doc.ListTemplates

        for (let i = 1; i <= templates.Count; i++) {
            const template = templates.Item(i)
            try {
                if (template.Name === name) {
                    applyTemplateProps(template, level)
                    return template
                }
            } catch (e) {
                // 内置模板可能没有可读名称
            }
        }

        let template
        try {
            template = templates.Add(true, name)
        } catch (e) {
            template = templates.Add(true)
        }
        applyTemplateProps(template, level)
        return template
    }

    function syncAutoNumberFont(paragraph, level) {
        try {
            const template = paragraph.Range.ListFormat.ListTemplate
            if (template && template.Name === TEMPLATE_PREFIX + level) {
                applyTemplateProps(template, level)
            }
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

    function stripManualNumber(paragraph, level) {
        if (hasAutoNumber(paragraph)) return
        const pattern = NUMBER_PATTERNS[level]
        if (!pattern) return

        const text = paragraph.Range.Text
        const match = text.match(pattern)
        if (!match) return

        const doc = api.getDocument()
        const start = paragraph.Range.Start
        doc.Range(start, start + match[0].length).Delete()
    }

    function setParagraphFont(paragraph, font) {
        const rangeFont = paragraph.Range.Font
        rangeFont.Name = font.name
        rangeFont.NameFarEast = font.name
        rangeFont.Size = font.size
        rangeFont.Bold = font.bold ? 1 : 0
        rangeFont.Italic = font.italic ? 1 : 0
    }

    function applyToRange(range, level) {
        if (!LEVEL_SPECS[level]) return
        const doc = api.getDocument()
        const paragraphs = range.Paragraphs

        for (let i = 1; i <= paragraphs.Count; i++) {
            stripManualNumber(paragraphs.Item(i), level)
        }

        const template = getHeadingTemplate(doc, level)

        let needReset = false
        for (let i = 1; i <= paragraphs.Count; i++) {
            const paragraph = paragraphs.Item(i)
            if (hasAutoNumber(paragraph) && currentLevel(paragraph) !== level) {
                needReset = true
                break
            }
        }
        if (needReset) {
            try { range.ListFormat.RemoveNumbers(1) } catch (e) { }
        }

        range.ListFormat.ApplyListTemplate(template, true)

        const font = api.FONTS['title' + level]
        for (let i = 1; i <= paragraphs.Count; i++) {
            const paragraph = paragraphs.Item(i)
            setParagraphFont(paragraph, font)
            paragraph.OutlineLevel = level
            paragraph.Alignment = 0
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
    }

    function setLevel(level) {
        if (!LEVEL_SPECS[level]) return
        api.withUndo('设置' + level + '级标题', function () {
            applyToRange(api.getSelection().Range, level)
        })
        api.getApp().StatusBar = '已设置为' + level + '级标题（自动编号）'
    }

    function currentLevel(paragraph) {
        let outline = 0
        try { outline = paragraph.OutlineLevel } catch (e) { }
        if (outline >= 1 && outline <= 4) return outline

        const text = paragraph.Range.Text || ''
        for (let level = 1; level <= 4; level++) {
            if (NUMBER_PATTERNS[level].test(text)) return level
        }
        return 0
    }

    function changeLevel(delta) {
        const selection = api.getSelection()
        const first = selection.Paragraphs.Item(1)
        const base = currentLevel(first)

        if (!base) {
            api.getApp().StatusBar = '当前段落不是标题，无法调整级别'
            return
        }

        const target = Math.max(1, Math.min(4, base + delta))
        if (target === base) {
            api.getApp().StatusBar = '当前已是' + base + '级标题'
            return
        }
        setLevel(target)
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

    function changeManualLevel(delta) {
        const paragraphs = api.getSelection().Paragraphs
        let changed = 0

        api.withUndo('调整标题编号', function () {
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                if (hasAutoNumber(paragraph)) continue
                const info = parseManual(paragraph.Range.Text)
                if (!info) continue

                const target = Math.max(1, Math.min(4, info.level + delta))
                if (target === info.level) continue
                const number = convertNumberForLevel(info.number, target)
                const next = MANUAL_PATTERNS[target - 1].format(info.space, number)
                replaceParagraphPrefix(paragraph, info.length, next)
                changed++
            }
        })

        api.getApp().StatusBar = changed
            ? '已调整 ' + changed + ' 个标题编号'
            : '未找到可调整的手工标题编号'
    }

    function normalizeManualNumber(text) {
        let match = text.match(/^(\s*)([一二三四五六七八九十百零〇两]+)[．.。，,]/)
        if (match) return { length: match[0].length, text: match[1] + match[2] + '、' }

        match = text.match(/^(\s*)[（(]([一二三四五六七八九十百零〇两]+)[）)][、，,．.]?/)
        if (match) return { length: match[0].length, text: match[1] + '（' + match[2] + '）' }

        match = text.match(/^(\s*)(\d+)[、。．]/)
        if (match) return { length: match[0].length, text: match[1] + match[2] + '.' }

        match = text.match(/^(\s*)[（(](\d+)[）)][、，,．.]?/)
        if (match) return { length: match[0].length, text: match[1] + '（' + match[2] + '）' }

        return null
    }

    function correctNumbers() {
        const doc = api.getDocument()
        let changed = 0
        let autoSkipped = 0

        api.withUndo('标题编号修正', function () {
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

        api.getApp().StatusBar = changed
            ? '标题编号修正完成，共 ' + changed + ' 处'
            : autoSkipped
                ? '未发现需要修正的手工编号，自动编号由列表模板控制'
                : '未发现需要修正的编号'
    }

    function promote() {
        const first = api.getSelection().Paragraphs.Item(1)
        if (!hasAutoNumber(first) && parseManual(first.Range.Text)) {
            changeManualLevel(-1)
            return
        }
        changeLevel(-1)
    }

    function demote() {
        const first = api.getSelection().Paragraphs.Item(1)
        if (!hasAutoNumber(first) && parseManual(first.Range.Text)) {
            changeManualLevel(1)
            return
        }
        changeLevel(1)
    }

    global.GwHeading = {
        setLevel: setLevel,
        applyToRange: applyToRange,
        promote: promote,
        demote: demote,
        syncAutoNumberFont: syncAutoNumberFont,
        correctNumbers: correctNumbers
    }
})(window)
