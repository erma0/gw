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

    function removePageFieldsInFooter(doc, footer) {
        let fields
        try { fields = footer.Range.Fields } catch (e) { return }

        const affected = []
        for (let i = fields.Count; i >= 1; i--) {
            const field = fields.Item(i)
            let type = 0
            let code = ''
            try { type = field.Type } catch (e) { }
            try { code = field.Code.Text || '' } catch (e) { }
            if (type !== 33 && !/\bPAGE\b/i.test(code)) continue

            let paragraph = null
            try { paragraph = field.Result.Paragraphs.Item(1) } catch (e) { }
            try {
                doc.Range(field.Code.Start, field.Result.End).Delete()
            } catch (e) {
                console.warn('删除页码域失败', e)
            }
            if (paragraph) affected.push(paragraph)
        }

        affected.forEach(function (paragraph) {
            try {
                const text = paragraph.Range.Text.replace(/[\r\a\t\u3000 ]/g, '')
                if (!/^[—–\-]*$/.test(text)) return
                if (footer.Range.Paragraphs.Count > 1) {
                    paragraph.Range.Delete()
                } else {
                    doc.Range(paragraph.Range.Start, paragraph.Range.End - 1).Delete()
                }
            } catch (e) {
                console.warn('清理页码残留失败', e)
            }
        })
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

    function setSectionStartNumber(doc, startNumber) {
        try {
            const first = doc.Sections.Item(1)
            first.PageNumbers.RestartNumberingAtSection = true
            first.PageNumbers.StartingNumber = startNumber
        } catch (e) {
            console.warn('设置起始页码失败', e)
        }
    }

    function startNumber() {
        return Number(GwSettings.get().page.pageNumberStart) || 1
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

            setSectionStartNumber(doc, startNumber())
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

            setSectionStartNumber(doc, startNumber())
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

            setSectionStartNumber(doc, startNumber())
        })

        saveMode('right')
        api.getApp().StatusBar = '已设置居右页码'
    }

    function insertAtCursor() {
        const doc = api.getDocument()
        api.withUndo('光标处插入页码', function () {
            clearPageNumbers(doc)
            insertNumber()
        })
        api.getApp().StatusBar = '已在光标处插入页码'
    }

    function saveMode(mode) {
        const settings = GwSettings.get()
        settings.page.pageNumberMode = mode
        GwSettings.save(settings)
    }

    function setStartNumber() {
        global.GwLayout.openSettings('page')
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
        insertHere: insertAtCursor,
        setStart: setStartNumber,
        applyFromSettings: applyFromSettings,
        remove: remove
    }
})(window)
