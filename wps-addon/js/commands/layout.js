(function (global) {
    const api = global.GwApi

    function applyDefaultPageSetup() {
        api.applyPageSetup()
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
        applyDefaultPageSetup: applyDefaultPageSetup,
        indentFirstLine: indentFirstLine,
        alignTop: alignTop,
        insertLandscapePage: insertLandscapePage
    }
})(window)
