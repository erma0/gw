(function (global) {
    const ENUM = {
        alignLeft: 0,
        alignCenter: 1,
        orientPortrait: 0,
        orientLandscape: 1,
        paperA4: 7,
        layoutGrid: 1,
        lineSpaceExactly: 4,
        emphasisNone: 0,
        emphasisUnderSolidCircle: 4,
        lineStyleNone: 0,
        lineStyleSingle: 1,
        lineWidth225pt: 18,
        lineWidth100pt: 8,
        colorRed: 255,
        numberAllNumbers: 3,
        trailingNone: 2,
        outlineBodyText: 10,
        sectionBreakNextPage: 2,
        collapseEnd: 0,
        exportFormatPdf: 17,
        exportCreateHeadingBookmarks: 1
    }

    function getApp() {
        return global.Application
    }

    function getSettings() {
        return global.GwSettings.get()
    }

    function getDocument() {
        const doc = getApp().ActiveDocument
        if (!doc) throw new Error('当前没有打开的文档')
        return doc
    }

    function getSelection() {
        const selection = getApp().Selection
        if (!selection) throw new Error('无法获取当前选区')
        return selection
    }

    function withUndo(name, action) {
        const undo = getApp().UndoRecord
        if (undo) undo.StartCustomRecord(name)
        try {
            return action()
        } finally {
            if (undo) undo.EndCustomRecord()
        }
    }

    function setFont(font) {
        if (!font) return
        const selection = getSelection()
        selection.Font.Name = font.name
        selection.Font.NameFarEast = font.name
        selection.Font.Size = font.size
        selection.Font.Bold = font.bold ? 1 : 0
        selection.Font.Italic = font.italic ? 1 : 0
    }

    function mmToPoints(mm) {
        return getApp().MillimetersToPoints(mm)
    }

    function cmToPoints(cm) {
        return getApp().CentimetersToPoints(cm)
    }

    function joinPath(folder, name) {
        if (!folder) return name
        const separator = folder.indexOf('\\') >= 0 ? '\\' : '/'
        return folder.replace(/[\\/]$/, '') + separator + name
    }

    function getDocumentBaseName() {
        const name = getDocument().Name
        const dot = name.lastIndexOf('.')
        return dot > 0 ? name.substring(0, dot) : name
    }

    function getUrlPath() {
        const url = document.location.toString()
        return url.substring(0, url.lastIndexOf('/'))
    }

    function showError(err, title) {
        const text = err && err.message ? err.message : String(err)
        try { getApp().StatusBar = text } catch (e) { }
        alert((title ? title + '\n\n' : '') + text)
    }

    function openUrl(url) {
        try {
            getApp().OAAssist.ShellExecute(url)
        } catch (e) {
            global.open(url)
        }
    }

    function hasSelection() {
        const selection = getSelection()
        return selection.Type === 2 && selection.Text.length > 1
    }

    function applyPageSetup(options) {
        const app = getApp()
        const doc = getDocument()
        const settings = getSettings()
        const cfg = Object.assign({}, settings.page, options)
        const bodyFont = settings.fonts.body

        withUndo('公文页面设置', function () {
            try {
                const normal = doc.Styles.Item(-1)
                normal.Font.NameFarEast = bodyFont.name
                if (settings.general.latinFont) {
                    normal.Font.NameAscii = settings.general.latinFont
                    try { normal.Font.NameOther = settings.general.latinFont } catch (e) { }
                }
                if (cfg.gongwenLayout) normal.Font.Size = bodyFont.size
            } catch (e) {
                console.warn('默认字体设置失败', e)
            }

            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const section = sections.Item(i)
                const pageSetup = section.PageSetup

                pageSetup.TopMargin = app.MillimetersToPoints(cfg.top)
                pageSetup.BottomMargin = app.MillimetersToPoints(cfg.bottom)
                pageSetup.LeftMargin = app.MillimetersToPoints(cfg.left)
                pageSetup.RightMargin = app.MillimetersToPoints(cfg.right)
                pageSetup.FooterDistance = app.MillimetersToPoints(cfg.footer)

                if (pageSetup.Orientation === ENUM.orientPortrait) {
                    pageSetup.PageWidth = app.CentimetersToPoints(21)
                    pageSetup.PageHeight = app.CentimetersToPoints(29.7)

                    if (cfg.gongwenLayout) {
                        pageSetup.LayoutMode = ENUM.layoutGrid
                        pageSetup.CharsLine = cfg.chars
                        pageSetup.LinesPage = cfg.lines
                    }
                    if (cfg.allowLineSpacing) {
                        section.Range.ParagraphFormat.LineSpacingRule = ENUM.lineSpaceExactly
                        section.Range.ParagraphFormat.LineSpacing = cfg.lineSpacing
                    }
                } else {
                    pageSetup.PageWidth = app.CentimetersToPoints(29.7)
                    pageSetup.PageHeight = app.CentimetersToPoints(21)
                }
            }

            if (cfg.embedFonts) {
                doc.EmbedTrueTypeFonts = true
                doc.SaveSubsetFonts = true
            }
        })
    }

    const api = {
        ENUM: ENUM,
        getApp: getApp,
        getSettings: getSettings,
        getDocument: getDocument,
        getSelection: getSelection,
        withUndo: withUndo,
        setFont: setFont,
        mmToPoints: mmToPoints,
        cmToPoints: cmToPoints,
        joinPath: joinPath,
        getDocumentBaseName: getDocumentBaseName,
        getUrlPath: getUrlPath,
        showError: showError,
        openUrl: openUrl,
        hasSelection: hasSelection,
        applyPageSetup: applyPageSetup
    }

    Object.defineProperty(api, 'FONTS', {
        get: function () { return getSettings().fonts }
    })
    Object.defineProperty(api, 'PAGE', {
        get: function () { return getSettings().page }
    })

    global.GwApi = api
})(window)
