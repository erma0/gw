(function (global) {
    const api = global.GwApi

    function openSettings(tab) {
        const app = api.getApp()
        const dpr = global.devicePixelRatio || 1
        const url = api.getUrlPath() + '/ui/settings.html' + (tab ? '?tab=' + encodeURIComponent(tab) : '')
        app.ShowDialog(url, '公文页面设置', Math.round(860 * dpr), Math.round(720 * dpr), true)
    }

    function applyPageSetup(options) {
        api.applyPageSetup(options)
        api.getApp().StatusBar = '已应用公文页面设置'
    }

    function applyAutoMargins() {
        api.applyPageSetup()
        api.getApp().StatusBar = '已按设置应用页边距'
    }

    function apply22x28() {
        api.applyPageSetup({ gongwenLayout: true, chars: 28, lines: 22 })
        api.getApp().StatusBar = '已设置每页22行、每行28字'
    }

    function convertA3ToA4() {
        if (!confirm('将 A3 版面转为 A4 纵向，并改为单栏。是否继续？')) return

        const app = api.getApp()
        const doc = api.getDocument()
        const page = api.getSettings().page

        api.withUndo('A3转A4', function () {
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const pageSetup = sections.Item(i).PageSetup
                const isA3 = pageSetup.PaperSize === 6 ||
                    (pageSetup.PageWidth > app.CentimetersToPoints(35) &&
                        pageSetup.PageHeight > app.CentimetersToPoints(25))
                if (!isA3) continue

                pageSetup.PaperSize = api.ENUM.paperA4
                pageSetup.Orientation = api.ENUM.orientPortrait
                pageSetup.PageWidth = app.CentimetersToPoints(21)
                pageSetup.PageHeight = app.CentimetersToPoints(29.7)
                pageSetup.TopMargin = app.MillimetersToPoints(page.top)
                pageSetup.BottomMargin = app.MillimetersToPoints(page.bottom)
                pageSetup.LeftMargin = app.MillimetersToPoints(page.left)
                pageSetup.RightMargin = app.MillimetersToPoints(page.right)
                try { pageSetup.TextColumns.SetCount(1) } catch (e) { }
            }
        })

        api.getApp().StatusBar = 'A3 已转为 A4'
    }

    function indentFirstLine() {
        api.withUndo('首行缩进2字符', function () {
            const format = api.getSelection().ParagraphFormat
            format.Alignment = 3
            format.CharacterUnitLeftIndent = 0
            format.LeftIndent = 0
            format.CharacterUnitFirstLineIndent = 2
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
        const app = api.getApp()
        const view = app.ActiveWindow.ActivePane.View
        const previousSeekView = view.SeekView

        api.withUndo('删除页眉横线', function () {
            app.ScreenUpdating = false
            try {
                if (previousSeekView !== 9) view.SeekView = 9
                app.Selection.WholeStory()
                app.Selection.Borders.Item(-3).LineStyle = api.ENUM.lineStyleNone
            } finally {
                try { view.SeekView = previousSeekView } catch (e) { }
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
        applyAutoMargins: applyAutoMargins,
        apply22x28: apply22x28,
        convertA3ToA4: convertA3ToA4,
        indentFirstLine: indentFirstLine,
        alignTop: alignTop,
        removeHeaderLine: removeHeaderLine,
        convertNumbersToText: convertNumbersToText,
        insertLandscapePage: insertLandscapePage
    }
})(window)
