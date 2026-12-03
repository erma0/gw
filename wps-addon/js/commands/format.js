(function (global) {
    const api = global.GwApi

    function applyFontRole(role, undoName, extra) {
        api.withUndo(undoName, function () {
            api.setFont(api.FONTS[role])
            if (extra) extra()
        })
    }

    function setBodyFormat() {
        GwRules.applyBuiltin('body')
    }

    function setTitleFormat() {
        GwRules.applyBuiltin('title')
    }

    function setHeadFormat() {
        applyFontRole('head', '三号黑体')
    }

    function setNameFormat() {
        applyFontRole('name', '三号楷体')
    }

    function setFootFormat() {
        applyFontRole('foot', '四号仿宋')
    }

    function toggleEmphasisMark() {
        api.withUndo('着重号', function () {
            const font = api.getSelection().Font
            font.EmphasisMark = font.EmphasisMark === api.ENUM.emphasisUnderSolidCircle
                ? api.ENUM.emphasisNone
                : api.ENUM.emphasisUnderSolidCircle
        })
    }

    function toggleHidden() {
        api.withUndo('隐藏文字', function () {
            const font = api.getSelection().Font
            font.Hidden = font.Hidden !== 0 ? 0 : -1
        })
    }

    function isEmphasisMarkPressed() {
        try {
            return api.getSelection().Font.EmphasisMark === api.ENUM.emphasisUnderSolidCircle
        } catch (e) {
            return false
        }
    }

    function isHiddenPressed() {
        try {
            return api.getSelection().Font.Hidden !== 0
        } catch (e) {
            return false
        }
    }

    function applyTitleLevel(level, startAt) {
        api.withUndo('设置标题序号', function () {
            const selection = api.getSelection()
            const doc = api.getDocument()
            const template = doc.ListTemplates.Add(false)
            const listLevel = template.ListLevels.Item(1)

            listLevel.TrailingCharacter = 2
            listLevel.TextPosition = 0
            listLevel.NumberPosition = 0
            listLevel.StartAt = startAt > 0 ? startAt : 1

            switch (level) {
                case 1:
                    listLevel.NumberStyle = 39
                    listLevel.NumberFormat = '%1、'
                    selection.ParagraphFormat.OutlineLevel = 1
                    break
                case 2:
                    listLevel.NumberStyle = 39
                    listLevel.NumberFormat = '（%1）'
                    selection.ParagraphFormat.OutlineLevel = 2
                    break
                case 3:
                    listLevel.NumberFormat = '%1．'
                    selection.ParagraphFormat.OutlineLevel = 3
                    break
                case 4:
                    listLevel.NumberFormat = '（%1）'
                    selection.ParagraphFormat.OutlineLevel = 4
                    break
                default:
                    return
            }

            selection.Range.ListFormat.ApplyListTemplate(template)
        })
    }

    function setTitleWithLevel(level, startAt) {
        api.withUndo('所选文字设为标题', function () {
            api.setFont(api.FONTS['title' + level])
        })
        applyTitleLevel(level, startAt)
    }

    function fontSwitch(oldFont, newFont) {
        api.withUndo('替换字体', function () {
            const find = api.getSelection().Find
            find.ClearFormatting()
            find.Font.NameFarEast = oldFont
            find.Replacement.ClearFormatting()
            find.Replacement.Font.NameFarEast = newFont
            find.Execute('', false, false, false, false, false, true, 1, true, '', 2)
        })
        api.getApp().StatusBar = '字体' + oldFont + '已替换为' + newFont
    }

    function replaceAsciiFont(findText, fontName, undoName) {
        if (!fontName) return
        api.withUndo(undoName, function () {
            const find = api.getSelection().Find
            find.ClearFormatting()
            find.Replacement.ClearFormatting()
            find.Replacement.Font.Name = fontName
            try { find.Replacement.Font.NameAscii = fontName } catch (e) { }
            find.Execute(findText, false, false, true, false, false, true, 1, true, '^&', 2)
        })
        api.getApp().StatusBar = undoName + '完成：' + fontName
    }

    function replaceNumberFont(fontName) {
        replaceAsciiFont('[0-9]', fontName, '数字字体替换')
    }

    function replaceLetterFont(fontName) {
        replaceAsciiFont('[a-zA-Z]', fontName, '字母字体替换')
    }

    function openFontChangeDialog() {
        const dpr = global.devicePixelRatio || 1
        api.getApp().ShowDialog(
            api.getUrlPath() + '/ui/font-change.html',
            '字体替换',
            Math.round(520 * dpr),
            Math.round(520 * dpr),
            true
        )
    }

    global.GwFormat = {
        setBodyFormat: setBodyFormat,
        setTitleFormat: setTitleFormat,
        setHeadFormat: setHeadFormat,
        setNameFormat: setNameFormat,
        setFootFormat: setFootFormat,
        toggleEmphasisMark: toggleEmphasisMark,
        toggleHidden: toggleHidden,
        isEmphasisMarkPressed: isEmphasisMarkPressed,
        isHiddenPressed: isHiddenPressed,
        applyTitleLevel: applyTitleLevel,
        setTitleWithLevel: setTitleWithLevel,
        fontSwitch: fontSwitch,
        replaceNumberFont: replaceNumberFont,
        replaceLetterFont: replaceLetterFont,
        openFontChangeDialog: openFontChangeDialog
    }
})(window)
