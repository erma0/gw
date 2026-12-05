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

    function footerHasPageNumber(footer) {
        try {
            const fields = footer.Range.Fields
            for (let i = 1; i <= fields.Count; i++) {
                if (isPageField(fields.Item(i))) return true
            }
        } catch (e) { }
        return false
    }

    function insertIntoFooter(footer, alignment, indent) {
        const font = pageFont()
        const range = footer.Range
        try { range.ParagraphFormat.Alignment = alignment } catch (e) { }
        if (indent) {
            try { range.ParagraphFormat.CharacterUnitRightIndent = indent.right || 0 } catch (e) { }
            try { range.ParagraphFormat.CharacterUnitLeftIndent = indent.left || 0 } catch (e) { }
            try { range.ParagraphFormat.CharacterUnitFirstLineIndent = indent.first || 0 } catch (e) { }
        }
        try {
            range.Font.Name = font.name
            range.Font.NameFarEast = font.name
            range.Font.Size = font.size
            range.Font.Bold = font.bold ? 1 : 0
            range.Font.Italic = font.italic ? 1 : 0
        } catch (e) { }

        range.InsertAfter('— ')
        const doc = api.getDocument()
        const end = footer.Range.End
        doc.Fields.Add(doc.Range(end - 1, end - 1), EMPTY_FIELD, 'PAGE \\* Arabic')
        footer.Range.InsertAfter(' —')
    }

    function ensureSectionPageNumbers(doc, mode) {
        const types = [1, 2, 3]
        const sections = doc.Sections

        for (let i = 1; i <= sections.Count; i++) {
            for (let j = 0; j < types.length; j++) {
                let footer
                try { footer = sections.Item(i).Footers.Item(types[j]) } catch (e) { continue }

                let linked = false
                try { linked = footer.LinkToPrevious } catch (e) { }
                if (i > 1 && linked) continue
                if (footerHasPageNumber(footer)) continue

                try {
                    if (mode === 'center') insertIntoFooter(footer, 1)
                    else if (mode === 'right') insertIntoFooter(footer, 2)
                    else if (types[j] === 3) insertIntoFooter(footer, 0, { left: 1 })
                    else insertIntoFooter(footer, 2, { right: 1 })
                } catch (e) {
                    console.warn('补充节页码失败', e)
                }
            }
        }
    }

    function isPageField(field) {
        try {
            if (field.Type === api.ENUM.fieldPage) return true
        } catch (e) { }
        try {
            return /\b(PAGE|NUMPAGES)\b/i.test(field.Code.Text || '')
        } catch (e) {
            return false
        }
    }

    function isPageTemplate(text) {
        const clean = String(text || '')
            .replace(/[\r\a\t\u3000\u00A0\u200B\u0001-\u0008 ]/g, '')
        if (!clean) return true
        if (/^[—–\-]*\d*[—–\-]*$/.test(clean)) return true
        return /^第\d*页(共\d*页)?$/.test(clean)
    }

    function paragraphHasPageField(paragraph) {
        try {
            const fields = paragraph.Range.Fields
            for (let i = 1; i <= fields.Count; i++) {
                if (isPageField(fields.Item(i))) return true
            }
        } catch (e) { }
        return false
    }

    function cleanupDashParagraphs(doc, paragraphs, pageParagraphs) {
        if (!paragraphs) return

        for (let i = paragraphs.Count; i >= 1; i--) {
            if (!pageParagraphs[i]) continue
            try {
                const paragraph = paragraphs.Item(i)
                if (!isPageTemplate(paragraph.Range.Text)) continue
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

        let paragraphs = null
        try { paragraphs = footer.Range.Paragraphs } catch (e) { }
        const pageParagraphs = {}
        if (paragraphs) {
            for (let i = 1; i <= paragraphs.Count; i++) {
                try {
                    if (paragraphHasPageField(paragraphs.Item(i))) pageParagraphs[i] = true
                } catch (e) { }
            }
        }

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

        cleanupDashParagraphs(doc, paragraphs, pageParagraphs)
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
        let screenUpdating = true
        try { screenUpdating = app.ScreenUpdating } catch (e) { }
        app.ScreenUpdating = false
        try {
            view.SeekView = mode
            action()
        } finally {
            view.SeekView = SEEK_MAIN
            if (previous !== SEEK_MAIN) {
                try { view.SeekView = previous } catch (e) { }
            }
            try { app.ScreenUpdating = screenUpdating } catch (e) { }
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
            ensureSectionPageNumbers(doc, 'center')
        })

        if (!verifyPageNumbers('居中页码设置失败')) return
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
            ensureSectionPageNumbers(doc, 'outside')
        })

        if (!verifyPageNumbers('外侧页码设置失败')) return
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
            ensureSectionPageNumbers(doc, 'right')
        })

        if (!verifyPageNumbers('居右页码设置失败')) return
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
                        if (isPageField(fields.Item(k))) return true
                    }
                } catch (e) { }
            }
        }
        return false
    }

    function verifyPageNumbers(title) {
        if (hasPageNumber(api.getDocument())) return true
        api.showError(new Error('未能在页脚中找到 PAGE 域，请确认当前文档允许编辑页脚。'), title)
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
