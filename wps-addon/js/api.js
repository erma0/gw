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
        outlineBodyText: 10,
        sectionBreakNextPage: 2,
        collapseEnd: 0,
        exportFormatPdf: 17,
        exportCreateHeadingBookmarks: 1
    }

    const DEFAULT_FONTS = {
        title: { name: '方正小标宋简体', size: 21.75 },
        title1: { name: '黑体', size: 15.75 },
        title2: { name: '楷体', size: 15.75 },
        title3: { name: '仿宋', size: 15.75 },
        title4: { name: '仿宋', size: 15.75 },
        body: { name: '仿宋', size: 15.75 },
        head: { name: '黑体', size: 15.75 },
        name: { name: '楷体', size: 15.75 },
        foot: { name: '仿宋', size: 14.25 },
        pageNumber: { name: '宋体', size: 14.25 }
    }

    const DEFAULT_PAGE = {
        top: 37,
        bottom: 35,
        left: 28,
        right: 26,
        footer: 24.7,
        chars: 28,
        lines: 22,
        fixedLineSpacing: 0,
        gongwenLayout: true,
        bodyFont: DEFAULT_FONTS.body.name,
        latinFont: 'Times New Roman'
    }

    function getApp() {
        return global.Application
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
        const cfg = Object.assign({}, DEFAULT_PAGE, options)

        withUndo('公文页面设置', function () {
            try {
                const normal = doc.Styles.Item(-1)
                normal.Font.NameFarEast = cfg.bodyFont
                if (cfg.latinFont) normal.Font.Name = cfg.latinFont
                if (cfg.gongwenLayout) normal.Font.Size = 16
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
                    if (cfg.fixedLineSpacing > 0) {
                        section.Range.ParagraphFormat.LineSpacingRule = ENUM.lineSpaceExactly
                        section.Range.ParagraphFormat.LineSpacing = cfg.fixedLineSpacing
                    }
                } else {
                    pageSetup.PageWidth = app.CentimetersToPoints(29.7)
                    pageSetup.PageHeight = app.CentimetersToPoints(21)
                }
            }
        })
    }

    global.GwApi = {
        ENUM: ENUM,
        FONTS: DEFAULT_FONTS,
        PAGE: DEFAULT_PAGE,
        getApp: getApp,
        getDocument: getDocument,
        getSelection: getSelection,
        withUndo: withUndo,
        setFont: setFont,
        mmToPoints: mmToPoints,
        cmToPoints: cmToPoints,
        joinPath: joinPath,
        getDocumentBaseName: getDocumentBaseName,
        showError: showError,
        openUrl: openUrl,
        hasSelection: hasSelection,
        applyPageSetup: applyPageSetup
    }
})(window)
