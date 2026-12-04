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

    function hasAutoNumber(paragraph) {
        try {
            return !!paragraph.Range.ListFormat.ListString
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
                paragraph.CharacterUnitFirstLineIndent = 0
                paragraph.FirstLineIndent = 0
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

        api.withUndo('调整标题序号', function () {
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
            ? '已调整 ' + changed + ' 个标题序号'
            : '未找到可调整的手工标题序号'
    }

    function correctNumbers() {
        const doc = api.getDocument()
        let changed = 0

        api.withUndo('标题序号修正', function () {
            const paragraphs = doc.Paragraphs
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                if (hasAutoNumber(paragraph)) continue
                const text = paragraph.Range.Text

                let match = text.match(/^(\s*)\(([一二三四五六七八九十百零〇两]+)\)\s*/)
                if (match) {
                    replaceParagraphPrefix(paragraph, match[0].length, match[1] + '（' + match[2] + '）')
                    changed++
                    continue
                }

                match = text.match(/^(\s*)(\d+)[、。]\s*/)
                if (match) {
                    replaceParagraphPrefix(paragraph, match[0].length, match[1] + match[2] + '.')
                    changed++
                    continue
                }

                match = text.match(/^(\s*)[（(](\d+)[）)]\s*/)
                if (match) {
                    replaceParagraphPrefix(paragraph, match[0].length, match[1] + '（' + match[2] + '）')
                    changed++
                }
            }
        })

        api.getApp().StatusBar = '标题序号修正完成，共 ' + changed + ' 处'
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

    function getRule(id) {
        try {
            return GwRules.getRules().find(function (rule) { return rule.id === id })
        } catch (e) {
            return null
        }
    }

    function stripAnyManualNumber(paragraph) {
        if (hasAutoNumber(paragraph)) return false
        const text = paragraph.Range.Text
        for (let i = 0; i < MANUAL_PATTERNS.length; i++) {
            const match = text.match(MANUAL_PATTERNS[i].regex)
            if (!match) continue
            replaceParagraphPrefix(paragraph, match[0].length, '')
            return true
        }
        return false
    }

    function convertLevel(sourceLevel, targetLevel) {
        const selection = api.getSelection()
        const paragraphs = selection.Paragraphs
        let autoCount = 0
        let manualCount = 0

        for (let i = 1; i <= paragraphs.Count; i++) {
            const paragraph = paragraphs.Item(i)
            if (hasAutoNumber(paragraph)) {
                autoCount++
                continue
            }
            const info = parseManual(paragraph.Range.Text)
            if (info && info.level === sourceLevel) manualCount++
        }

        if (!autoCount && !manualCount) {
            api.getApp().StatusBar = '未找到可转换的' + sourceLevel + '级标题'
            return
        }

        api.withUndo('标题转为' + targetLevel + '级', function () {
            if (autoCount) {
                applyToRange(selection.Range, targetLevel)
                return
            }

            const rule = getRule('title' + targetLevel)
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                const info = parseManual(paragraph.Range.Text)
                if (!info || info.level !== sourceLevel) continue
                const number = convertNumberForLevel(info.number, targetLevel)
                const next = MANUAL_PATTERNS[targetLevel - 1].format(info.space, number)
                replaceParagraphPrefix(paragraph, info.length, next)
                if (rule) GwRules.applyRule(rule, paragraph)
            }
        })

        api.getApp().StatusBar = '已将' + sourceLevel + '级标题转换为' + targetLevel + '级'
    }

    function convertToBody() {
        const selection = api.getSelection()
        const paragraphs = selection.Paragraphs
        const rule = getRule('body')
        let count = 0

        api.withUndo('标题转正文', function () {
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                if (!currentLevel(paragraph)) continue
                try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                stripAnyManualNumber(paragraph)
                if (rule) GwRules.applyRule(rule, paragraph)
                count++
            }
        })

        api.getApp().StatusBar = count
            ? '已将 ' + count + ' 个标题转为正文'
            : '未找到可转换的标题'
    }

    global.GwHeading = {
        setLevel: setLevel,
        applyToRange: applyToRange,
        promote: promote,
        demote: demote,
        correctNumbers: correctNumbers,
        convertLevel: convertLevel,
        convertToBody: convertToBody
    }
})(window)
