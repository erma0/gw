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

    function replaceInRange(target, findText, replaceText, wildcard, fontName) {
        const find = target.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()
        if (fontName) {
            find.Replacement.Font.Name = fontName
            try { find.Replacement.Font.NameAscii = fontName } catch (e) { }
        }
        find.Execute(findText, false, false, !!wildcard, false, false, true, 0, true, replaceText, 2)
    }

    function fontSwitch(oldFont, newFont) {
        const selection = api.getSelection()
        const selectionOnly = selection.Characters.Count > 1
        const target = selectionOnly ? selection : api.getDocument().Content

        api.withUndo('替换字体', function () {
            const find = target.Find
            find.ClearFormatting()
            find.Font.NameFarEast = oldFont
            find.Replacement.ClearFormatting()
            find.Replacement.Font.NameFarEast = newFont
            find.Execute('', false, false, false, false, false, true, selectionOnly ? 0 : 1, true, '', 2)
        })
        api.getApp().StatusBar = '字体' + oldFont + '已替换为' + newFont
    }

    function replaceAsciiFont(findText, fontName, undoName) {
        if (!fontName) return
        const selection = api.getSelection()
        const selectionOnly = selection.Characters.Count > 1
        const target = selectionOnly ? selection : api.getDocument().Content

        api.withUndo(undoName, function () {
            replaceInRange(target, findText, '^&', true, fontName)
        })
        api.getApp().StatusBar = undoName + '完成：' + fontName
    }

    function replaceNumberFont(fontName) {
        replaceAsciiFont('[0-9]', fontName, '数字字体替换')
    }

    function replaceLetterFont(fontName) {
        replaceAsciiFont('[a-zA-Z]', fontName, '字母字体替换')
    }

    const FONT_PRESETS = {
        fsG2fs: [['仿宋_GB2312', '仿宋']],
        fs2fsG: [['仿宋', '仿宋_GB2312']],
        ktG2kt: [['楷体_GB2312', '楷体']],
        kt2ktG: [['楷体', '楷体_GB2312']],
        xbs2ht: [['方正小标宋_GBK', '黑体'], ['方正小标宋简体', '黑体']],
        ht2xbs: [['黑体', '方正小标宋_GBK']],
        fs2fsGbk: [['仿宋', '方正仿宋_GBK']],
        kt2ktGbk: [['楷体', '方正楷体_GBK']],
        ht2htGbk: [['黑体', '方正黑体_GBK']],
        xbs2xbsGbk: [['方正小标宋简体', '方正小标宋_GBK']],
        fsGbk2fs: [['方正仿宋_GBK', '仿宋']],
        ktGbk2kt: [['方正楷体_GBK', '楷体']],
        htGbk2ht: [['方正黑体_GBK', '黑体']],
        xbsGbk2xbs: [['方正小标宋_GBK', '方正小标宋简体']]
    }

    function applyFontPreset(key) {
        const pairs = FONT_PRESETS[key]
        if (!pairs) return
        pairs.forEach(function (pair) {
            fontSwitch(pair[0], pair[1])
        })
    }

    function applyWesternFont(fontName) {
        if (!fontName) return

        const selection = api.getSelection()
        const selectionOnly = selection.Characters.Count > 1
        const target = selectionOnly ? selection : api.getDocument().Content

        api.withUndo('西文字体替换', function () {
            replaceInRange(target, '[A-Za-z]', '^&', true, fontName)
            replaceInRange(target, '[0-9]', '^&', true, fontName)
        })

        const settings = GwSettings.get()
        settings.general.latinFont = fontName
        settings.general.numberFont = fontName
        GwSettings.save(settings)

        if (!selectionOnly) {
            try {
                const normal = api.getDocument().Styles.Item(-1)
                normal.Font.NameAscii = fontName
                normal.Font.NameOther = fontName
            } catch (e) { }
        }

        api.getApp().StatusBar = '西文与数字字体已改为 ' + fontName
    }

    function openFontChangeDialog() {
        const dpr = global.devicePixelRatio || 1
        api.getApp().ShowDialog(
            api.getUrlPath() + '/ui/font-change.html',
            '指定字体替换',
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
        applyFontPreset: applyFontPreset,
        applyWesternFont: applyWesternFont,
        replaceNumberFont: replaceNumberFont,
        replaceLetterFont: replaceLetterFont,
        openFontChangeDialog: openFontChangeDialog
    }
})(window)
