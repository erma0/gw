(function (global) {
    const api = global.GwApi

    function openSettings(tab) {
        const url = '/ui/settings.html' + (tab ? '?tab=' + encodeURIComponent(tab) : '')
        const title = tab === 'fonts' ? '字体设置' : (tab === 'page' ? '公文页面设置' : '公文设置')
        const width = tab === 'fonts' ? 600 : 460
        const height = tab === 'fonts' ? 740 : 620
        api.showDialog(url, title, width, height)
    }

    function openGeneralSettings() {
        const version = global.GwUpdate && global.GwUpdate.version
        const query = version ? '?v=' + encodeURIComponent(version) : ''
        api.showDialog('/ui/general.html' + query, '常规设置', 460, 430)
    }

    function openDiagnose() {
        api.showDialog('/ui/diagnose.html', '环境诊断', 520, 560)
    }

    function openOrgSettings() {
        api.showDialog('/ui/org.html', '单位信息', 500, 580)
    }

    function openTemplates() {
        api.showDialog('/ui/templates.html', '多模板', 480, 520)
    }

    function openReplaceSettings() {
        api.showDialog('/ui/replace.html', '自定义替换', 560, 460)
    }

    function applyPageSetup(options) {
        api.applyPageSetup(options)
    }

    function applyGongwenPage() {
        api.applyPageSetup({ gongwenLayout: true })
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
            format.Alignment = api.ENUM.alignJustify
            format.CharacterUnitFirstLineIndent = 0
            format.FirstLineIndent = 0
            format.LeftIndent = 0
            format.CharacterUnitLeftIndent = 0
        })
    }

    function alignCenter() {
        api.withUndo('居中', function () {
            const format = api.getSelection().ParagraphFormat
            format.CharacterUnitFirstLineIndent = 0
            format.FirstLineIndent = 0
            format.CharacterUnitLeftIndent = 0
            format.LeftIndent = 0
            format.Alignment = api.ENUM.alignCenter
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
    }

    global.GwLayout = {
        openSettings: openSettings,
        openGeneralSettings: openGeneralSettings,
        openDiagnose: openDiagnose,
        openOrgSettings: openOrgSettings,
        openTemplates: openTemplates,
        openReplaceSettings: openReplaceSettings,
        applyPageSetup: applyPageSetup,
        applyGongwenPage: applyGongwenPage,
        indentFirstLine: indentFirstLine,
        alignTop: alignTop,
        alignCenter: alignCenter,
        alignRight: alignRight,
        convertNumbersToText: convertNumbersToText
    }
})(window)
