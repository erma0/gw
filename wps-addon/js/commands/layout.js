(function (global) {
    const api = global.GwApi

    function openSettings(tab) {
        const url = '/ui/settings.html' + (tab ? '?tab=' + encodeURIComponent(tab) : '')
        api.showDialog(url, '公文设置', 580, 620)
    }

    function openGeneralSettings() {
        api.showDialog('/ui/general.html', '常规设置', 460, 360)
    }

    function openReplaceSettings() {
        api.showDialog('/ui/replace.html', '替换规则', 520, 420)
    }

    function applyPageSetup(options) {
        api.applyPageSetup(options)
        api.getApp().StatusBar = '已应用公文页面设置'
    }

    function applyGongwenPage() {
        const page = api.getSettings().page
        api.applyPageSetup({ gongwenLayout: true })
        api.getApp().StatusBar = '已应用公文页面：固定行距 ' + page.lineSpacing + ' 磅，不对齐网格'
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

    function alignRight() {
        api.withUndo('右对齐', function () {
            const format = api.getSelection().ParagraphFormat
            format.CharacterUnitFirstLineIndent = 0
            format.FirstLineIndent = 0
            format.CharacterUnitLeftIndent = 0
            format.LeftIndent = 0
            format.Alignment = api.ENUM.alignRight
        })
    }

    function convertNumbersToText() {
        if (!confirm('编号转换为文字后，现有项目将无法自动编号。\n确定要继续吗？')) return
        api.withUndo('编号转为文字', function () {
            api.getDocument().Content.ListFormat.ConvertNumbersToText()
        })
        api.getApp().StatusBar = '编号已全部转为文字形式'
    }

    global.GwLayout = {
        openSettings: openSettings,
        openGeneralSettings: openGeneralSettings,
        openReplaceSettings: openReplaceSettings,
        applyPageSetup: applyPageSetup,
        applyGongwenPage: applyGongwenPage,
        indentFirstLine: indentFirstLine,
        alignTop: alignTop,
        alignRight: alignRight,
        convertNumbersToText: convertNumbersToText
    }
})(window)
