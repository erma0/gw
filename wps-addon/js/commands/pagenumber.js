(function (global) {
    const api = global.GwApi
    const EMPTY_FIELD = -1
    const SEEK_MAIN = 0
    const SEEK_PRIMARY_FOOTER = 4
    const SEEK_EVEN_FOOTER = 6
    const SEEK_CURRENT_FOOTER = 10

    function pageFont() {
        return GwSettings.get().fonts.pageNumber
    }

    function applyFont(selection) {
        const font = pageFont()
        try {
            selection.Font.Name = font.name
            selection.Font.NameFarEast = font.name
            selection.Font.Size = font.size
            selection.Font.Bold = font.bold ? 1 : 0
            selection.Font.Italic = font.italic ? 1 : 0
        } catch (e) {
            console.warn('设置页码字体失败', e)
        }
    }

    function insertNumber() {
        const selection = api.getSelection()
        applyFont(selection)
        selection.TypeText('— ')
        selection.Fields.Add(selection.Range, EMPTY_FIELD, 'PAGE \\* Arabic')
        selection.TypeText(' —')
    }

    function isPageField(field) {
        try {
            if (field.Type === 33) return true
        } catch (e) { }
        try {
            return /\b(PAGE|NUMPAGES)\b/i.test(field.Code.Text || '')
        } catch (e) {
            return false
        }
    }

    function isPageDecoration(text) {
        return String(text || '')
            .replace(/[\r\a\t\u3000\u00A0\u200B\u0001-\u0008 ]/g, '')
            .replace(/[—–\-第页共\d]/g, '') === ''
    }

    function cleanupDashParagraphs(doc, footer) {
        let paragraphs
        try { paragraphs = footer.Range.Paragraphs } catch (e) { return }

        for (let i = paragraphs.Count; i >= 1; i--) {
            try {
                const paragraph = paragraphs.Item(i)
                if (!isPageDecoration(paragraph.Range.Text)) continue
                if (paragraphs.Count > 1) {
                    paragraph.Range.Delete()
                } else {
                    doc.Range(paragraph.Range.Start, paragraph.Range.End - 1).Delete()
                }
            } catch (e) {
                console.warn('清理页码残留失败', e)
            }
        }
    }

    function removePageFieldsInFooter(doc, footer) {
        let fields
        try { fields = footer.Range.Fields } catch (e) { return }

        for (let i = fields.Count; i >= 1; i--) {
            const field = fields.Item(i)
            if (!isPageField(field)) continue

            let deleted = false
            try {
                if (typeof field.Delete === 'function') {
                    field.Delete()
                    deleted = true
                }
            } catch (e) {
                console.warn('删除页码域失败', e)
            }
            if (!deleted) {
                try {
                    doc.Range(field.Code.Start, field.Result.End).Delete()
                } catch (e) {
                    console.warn('删除页码域失败', e)
                }
            }
        }

        cleanupDashParagraphs(doc, footer)
    }

    function clearPageNumbers(doc) {
        const sections = doc.Sections
        for (let i = 1; i <= sections.Count; i++) {
            for (let f = 1; f <= 3; f++) {
                let footer
                try { footer = sections.Item(i).Footers.Item(f) } catch (e) { continue }
                removePageFieldsInFooter(doc, footer)
            }
        }
    }

    function withFooter(mode, action) {
        const app = api.getApp()
        const view = app.ActiveWindow.ActivePane.View
        const previous = view.SeekView
        app.ScreenUpdating = false
        try {
            view.SeekView = mode
            action()
        } finally {
            view.SeekView = SEEK_MAIN
            if (previous !== SEEK_MAIN) {
                try { view.SeekView = previous } catch (e) { }
            }
            app.ScreenUpdating = true
        }
    }

    function applyCenter() {
        const doc = api.getDocument()

        api.withUndo('设置居中页码', function () {
            clearPageNumbers(doc)

            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const section = sections.Item(i)
                try { section.PageSetup.OddAndEvenPagesHeaderFooter = false } catch (e) { }
                for (let f = 1; f <= 3; f++) {
                    try {
                        section.Footers.Item(f).Range.ParagraphFormat.Alignment = 1
                    } catch (e) { }
                }
            }

            withFooter(SEEK_CURRENT_FOOTER, function () {
                insertNumber()
            })
        })

        saveMode('center')
        api.getApp().StatusBar = '已设置居中页码'
    }

    function applyOutside() {
        const doc = api.getDocument()
        let pages = 1
        try { pages = doc.ComputeStatistics(2) } catch (e) { }
        if (pages <= 1) {
            alert('文档仅一页时无法设置外侧页码')
            return
        }

        api.withUndo('设置外侧页码', function () {
            clearPageNumbers(doc)
            try { doc.PageSetup.OddAndEvenPagesHeaderFooter = true } catch (e) { }

            withFooter(SEEK_PRIMARY_FOOTER, function () {
                const selection = api.getSelection()
                try {
                    selection.ParagraphFormat.CharacterUnitRightIndent = 1
                    selection.ParagraphFormat.Alignment = 2
                } catch (e) { }
                insertNumber()
            })

            withFooter(SEEK_EVEN_FOOTER, function () {
                const selection = api.getSelection()
                try {
                    selection.ParagraphFormat.CharacterUnitFirstLineIndent = 1
                    selection.ParagraphFormat.Alignment = 0
                } catch (e) { }
                insertNumber()
            })
        })

        saveMode('outside')
        api.getApp().StatusBar = '已设置外侧页码'
    }

    function applyRight() {
        const doc = api.getDocument()

        api.withUndo('设置居右页码', function () {
            clearPageNumbers(doc)

            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const section = sections.Item(i)
                try { section.PageSetup.OddAndEvenPagesHeaderFooter = false } catch (e) { }
                for (let f = 1; f <= 3; f++) {
                    try {
                        section.Footers.Item(f).Range.ParagraphFormat.Alignment = 2
                    } catch (e) { }
                }
            }

            withFooter(SEEK_CURRENT_FOOTER, function () {
                insertNumber()
            })
        })

        saveMode('right')
        api.getApp().StatusBar = '已设置居右页码'
    }

    function saveMode(mode) {
        const settings = GwSettings.get()
        settings.page.pageNumberMode = mode
        GwSettings.save(settings)
    }

    function hasPageNumber(doc) {
        const sections = doc.Sections
        for (let i = 1; i <= sections.Count; i++) {
            const footers = sections.Item(i).Footers
            for (let f = 1; f <= 3; f++) {
                try {
                    const fields = footers.Item(f).Range.Fields
                    for (let k = 1; k <= fields.Count; k++) {
                        const field = fields.Item(k)
                        let code = ''
                        try { code = field.Code.Text || '' } catch (e) { }
                        if (field.Type === 33 || /\bPAGE\b/i.test(code)) return true
                    }
                } catch (e) { }
            }
        }
        return false
    }

    function applyFromSettings() {
        const mode = GwSettings.get().page.pageNumberMode
        if (mode !== 'center' && mode !== 'outside' && mode !== 'right') return
        if (!hasPageNumber(api.getDocument())) return
        if (mode === 'center') applyCenter()
        else if (mode === 'outside') applyOutside()
        else applyRight()
    }

    function remove() {
        const doc = api.getDocument()
        api.withUndo('删除页码', function () {
            clearPageNumbers(doc)
        })
        api.getApp().StatusBar = '已删除页码，页脚其他内容已保留'
    }

    global.GwPageNumber = {
        addCenter: applyCenter,
        addOutside: applyOutside,
        addRight: applyRight,
        applyFromSettings: applyFromSettings,
        remove: remove
    }
})(window)
