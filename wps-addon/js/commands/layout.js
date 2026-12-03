(function (global) {
    const api = global.GwApi

    function openSettings(tab) {
        const app = api.getApp()
        const dpr = global.devicePixelRatio || 1
        const url = api.getUrlPath() + '/ui/settings.html' + (tab ? '?tab=' + encodeURIComponent(tab) : '')
        app.ShowDialog(url, '公文设置', Math.round(620 * dpr), Math.round(720 * dpr), true)
    }

    function applyPageSetup(options) {
        api.applyPageSetup(options)
        api.getApp().StatusBar = '已应用公文页面设置'
    }

    function indentFirstLine() {
        api.withUndo('首行缩进2字符', function () {
            api.getSelection().ParagraphFormat.CharacterUnitFirstLineIndent = 2
        })
    }

    function alignTop() {
        api.withUndo('段落顶格', function () {
            const format = api.getSelection().ParagraphFormat
            format.CharacterUnitFirstLineIndent = 0
            format.FirstLineIndent = 0
            format.LeftIndent = 0
            format.CharacterUnitLeftIndent = 0
        })
    }

    function removeHeaderLine() {
        api.withUndo('删除页眉横线', function () {
            const app = api.getApp()
            const view = app.ActiveWindow.ActivePane.View
            app.ScreenUpdating = false
            try {
                if (view.SeekView !== 9) view.SeekView = 9
                app.Selection.WholeStory()
                app.Selection.Borders.Item(-3).LineStyle = api.ENUM.lineStyleNone
                view.SeekView = 0
            } finally {
                app.ScreenUpdating = true
            }
        })
    }

    function convertNumbersToText() {
        if (!confirm('编号转换为文字后，现有项目将无法自动编号。\n确定要继续吗？')) return
        api.withUndo('编号转为文字', function () {
            api.getDocument().Content.ListFormat.ConvertNumbersToText()
        })
        api.getApp().StatusBar = '编号已全部转为文字形式'
    }

    function insertLandscapePage() {
        api.withUndo('插入横页', function () {
            const app = api.getApp()
            const selection = api.getSelection()
            app.ActiveWindow.ActivePane.View.SeekView = 0
            selection.InsertBreak(api.ENUM.sectionBreakNextPage)
            selection.PageSetup.Orientation = api.ENUM.orientLandscape
            selection.InsertBreak(api.ENUM.sectionBreakNextPage)
            selection.PageSetup.Orientation = api.ENUM.orientPortrait
        })
    }

    global.GwLayout = {
        openSettings: openSettings,
        applyPageSetup: applyPageSetup,
        indentFirstLine: indentFirstLine,
        alignTop: alignTop,
        removeHeaderLine: removeHeaderLine,
        convertNumbersToText: convertNumbersToText,
        insertLandscapePage: insertLandscapePage
    }
})(window)
