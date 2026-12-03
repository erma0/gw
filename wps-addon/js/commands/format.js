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

    function fontSwitch(oldFont, newFont) {
        const selection = api.getSelection()
        const target = selection.Characters.Count > 1 ? selection : api.getDocument().Content

        api.withUndo('替换字体', function () {
            const find = target.Find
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
        const selection = api.getSelection()
        const target = selection.Characters.Count > 1 ? selection : api.getDocument().Content

        api.withUndo(undoName, function () {
            const find = target.Find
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
        fontSwitch: fontSwitch,
        replaceNumberFont: replaceNumberFont,
        replaceLetterFont: replaceLetterFont,
        openFontChangeDialog: openFontChangeDialog
    }
})(window)
