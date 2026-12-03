(function (global) {
    const api = global.GwApi
    const TEMPLATE_NAME = 'XKL_GW_HEADING'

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

    function getHeadingTemplate(doc) {
        const templates = doc.ListTemplates
        for (let i = 1; i <= templates.Count; i++) {
            const template = templates.Item(i)
            try {
                if (template.Name === TEMPLATE_NAME) return template
            } catch (e) {
                // 某些内置模板没有可读名称
            }
        }

        const template = templates.Add(true, TEMPLATE_NAME)
        const specs = [
            { level: 1, style: 39, format: '%1、' },
            { level: 2, style: 39, format: '（%2）' },
            { level: 3, style: 0, format: '%3．' },
            { level: 4, style: 0, format: '（%4）' }
        ]

        specs.forEach(function (spec) {
            const listLevel = template.ListLevels.Item(spec.level)
            listLevel.NumberStyle = spec.style
            listLevel.NumberFormat = spec.format
            listLevel.TrailingCharacter = 2
            listLevel.NumberPosition = 0
            listLevel.TextPosition = 0
            listLevel.Alignment = 0
            listLevel.StartAt = 1
            if (spec.level > 1) {
                try { listLevel.ResetOnHigher = 1 } catch (e) { }
            }
        })

        return template
    }

    function stripManualNumber(paragraph, level) {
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
        const paragraphs = range.Paragraphs
        const font = api.FONTS['title' + level]

        for (let i = 1; i <= paragraphs.Count; i++) {
            const paragraph = paragraphs.Item(i)
            stripManualNumber(paragraph, level)
            setParagraphFont(paragraph, font)
            paragraph.OutlineLevel = level
        }

        const template = getHeadingTemplate(api.getDocument())
        range.ListFormat.ApplyListTemplateWithLevel(template, true, 2, 0, level)
    }

    function setLevel(level) {
        if (level < 1 || level > 4) return
        api.withUndo('设置' + level + '级标题', function () {
            applyToRange(api.getSelection().Range, level)
        })
        api.getApp().StatusBar = '已设置为' + level + '级标题（自动编号）'
    }

    function currentLevel(paragraph) {
        let level = 0
        try { level = paragraph.Range.ListFormat.ListLevelNumber } catch (e) { }
        if (!(level >= 1 && level <= 9)) level = paragraph.OutlineLevel
        return level >= 1 && level <= 9 ? level : 0
    }

    function changeLevel(delta) {
        const selection = api.getSelection()
        const first = selection.Paragraphs.Item(1)
        const base = currentLevel(first)

        if (!base && delta > 0) {
            api.getApp().StatusBar = '当前段落不是标题，无法降级'
            return
        }

        let target = base ? base + delta : 1
        target = Math.max(1, Math.min(4, target))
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

    function changeManualLevel(delta) {
        const paragraphs = api.getSelection().Paragraphs
        let changed = 0

        api.withUndo('调整标题序号', function () {
            for (let i = paragraphs.Count; i >= 1; i--) {
                const paragraph = paragraphs.Item(i)
                const info = parseManual(paragraph.Range.Text)
                if (!info) continue

                const target = Math.max(1, Math.min(4, info.level + delta))
                const next = MANUAL_PATTERNS[target - 1].format(info.space, info.number)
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

                match = text.match(/^(\s*)（(\d+)）\s*/)
                if (match) {
                    replaceParagraphPrefix(paragraph, match[0].length, match[1] + '(' + match[2] + ')')
                    changed++
                }
            }
        })

        api.getApp().StatusBar = '标题序号修正完成，共 ' + changed + ' 处'
    }

    function promote() {
        const first = api.getSelection().Paragraphs.Item(1)
        if (parseManual(first.Range.Text)) {
            changeManualLevel(-1)
            return
        }
        changeLevel(-1)
    }

    function demote() {
        const first = api.getSelection().Paragraphs.Item(1)
        if (parseManual(first.Range.Text)) {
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
        correctNumbers: correctNumbers
    }
})(window)
