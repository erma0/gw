(function (global) {
    const api = global.GwApi

    function setBodyFormat() {
        api.withUndo('公文正文格式', function () {
            api.setFont(api.FONTS.body)
            const selection = api.getSelection()
            try {
                selection.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers)
            } catch (e) {
                console.warn('取消编号失败', e)
            }
            selection.ParagraphFormat.OutlineLevel = api.ENUM.outlineBodyText
        })
    }

    function setTitleFormat() {
        api.withUndo('公文标题格式', function () {
            api.setFont(api.FONTS.title)
            api.getSelection().ParagraphFormat.Alignment = api.ENUM.alignCenter
        })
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

    global.GwFormat = {
        setBodyFormat: setBodyFormat,
        setTitleFormat: setTitleFormat,
        toggleEmphasisMark: toggleEmphasisMark,
        toggleHidden: toggleHidden,
        isEmphasisMarkPressed: isEmphasisMarkPressed,
        isHiddenPressed: isHiddenPressed
    }
})(window)
