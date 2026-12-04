(function (global) {
    const api = global.GwApi
    const EMPTY_FIELD = -1
    const ALIGN_LEFT = 0
    const ALIGN_CENTER = 1
    const ALIGN_RIGHT = 2

    function bookmarkName(sectionIndex, footerIndex) {
        return 'GW_PAGENUM_' + sectionIndex + '_' + footerIndex
    }

    function removePageFields(doc, footer) {
        const fields = footer.Range.Fields
        for (let i = fields.Count; i >= 1; i--) {
            const field = fields.Item(i)
            let code = ''
            let type = 0
            try { code = field.Code.Text || '' } catch (e) { }
            try { type = field.Type } catch (e) { }
            if (type !== 33 && !/\bPAGE\b/i.test(code)) continue
            try {
                doc.Range(field.Code.Start - 1, field.Result.End).Delete()
            } catch (e) {
                console.warn('删除页码域失败', e)
            }
        }
    }

    function removeOldPageNumber(doc, sectionIndex, footer) {
        const name = bookmarkName(sectionIndex, footer.Index)
        try {
            if (doc.Bookmarks.Exists(name)) {
                const bookmark = doc.Bookmarks.Item(name)
                bookmark.Range.Delete()
                bookmark.Delete()
                return
            }
        } catch (e) {
            console.warn('删除旧页码书签失败', e)
        }
        removePageFields(doc, footer)
    }

    function hasFooterText(footer) {
        return footer.Range.Text.replace(/[\s\r\a\u3000]/g, '').length > 0
    }

    function lastParagraphRange(footer) {
        const paragraphs = footer.Range.Paragraphs
        return paragraphs.Item(paragraphs.Count).Range
    }

    function addPageField(doc, sectionIndex, footer, alignment, rightIndent, firstLineIndent) {
        const font = GwSettings.get().fonts.pageNumber
        if (hasFooterText(footer)) footer.Range.InsertAfter('\r')

        const start = lastParagraphRange(footer).Start
        const paragraphEnd = lastParagraphRange(footer).End - 1

        doc.Range(paragraphEnd, paragraphEnd).InsertAfter('— ')
        const fieldPos = paragraphEnd + 2
        doc.Range(fieldPos, fieldPos).Fields.Add(
            doc.Range(fieldPos, fieldPos), EMPTY_FIELD, 'PAGE \\* Arabic')

        const tailPos = lastParagraphRange(footer).End - 1
        doc.Range(tailPos, tailPos).InsertAfter(' —')

        const pageRange = doc.Range(start, lastParagraphRange(footer).End - 1)
        pageRange.ParagraphFormat.Alignment = alignment
        try {
            pageRange.ParagraphFormat.CharacterUnitLeftIndent = 0
            pageRange.ParagraphFormat.CharacterUnitRightIndent = rightIndent || 0
            pageRange.ParagraphFormat.CharacterUnitFirstLineIndent = firstLineIndent || 0
        } catch (e) { }

        try {
            pageRange.Font.Name = font.name
            pageRange.Font.NameFarEast = font.name
            pageRange.Font.Size = font.size
            pageRange.Font.Bold = font.bold ? 1 : 0
            pageRange.Font.Italic = font.italic ? 1 : 0
        } catch (e) {
            console.warn('设置页码字体失败', e)
        }

        try {
            doc.Bookmarks.Add(bookmarkName(sectionIndex, footer.Index), pageRange)
        } catch (e) {
            console.warn('添加页码书签失败', e)
        }
    }

    function applyPageNumbers(mode) {
        const doc = api.getDocument()
        const settings = GwSettings.get()
        const startNumber = Number(settings.page.pageNumberStart) || 1

        if (mode === 'outside') {
            let pages = 1
            try { pages = doc.ComputeStatistics(2) } catch (e) { }
            if (pages <= 1) {
                alert('文档仅一页时无法设置外侧页码')
                return
            }
        }

        api.withUndo('设置页码', function () {
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const section = sections.Item(i)
                const odd = section.Footers.Item(1)
                const even = section.Footers.Item(3)

                if (i > 1) {
                    try { odd.LinkToPrevious = false } catch (e) { }
                    try { even.LinkToPrevious = false } catch (e) { }
                }

                removeOldPageNumber(doc, i, odd)
                removeOldPageNumber(doc, i, even)

                if (mode === 'center') {
                    section.PageSetup.OddAndEvenPagesHeaderFooter = false
                    addPageField(doc, i, odd, ALIGN_CENTER)
                } else {
                    section.PageSetup.OddAndEvenPagesHeaderFooter = true
                    addPageField(doc, i, odd, ALIGN_RIGHT, 1)
                    addPageField(doc, i, even, ALIGN_LEFT, 0, 1)
                }

                try {
                    section.PageNumbers.RestartNumberingAtSection = i === 1
                    if (i === 1) section.PageNumbers.StartingNumber = startNumber
                } catch (e) {
                    console.warn('设置页码起始值失败', e)
                }
            }
        })

        settings.page.pageNumberMode = mode
        GwSettings.save(settings)
        api.getApp().StatusBar = mode === 'center' ? '已设置居中页码' : '已设置外侧页码'
    }

    function addCenterPageNumbers() {
        applyPageNumbers('center')
    }

    function addOutsidePageNumbers() {
        applyPageNumbers('outside')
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
        if (mode !== 'center' && mode !== 'outside') return
        // 仅在文档已有页码时更新版式，避免保存设置时自动插入页码
        if (!hasPageNumber(api.getDocument())) return
        applyPageNumbers(mode)
    }

    function removePageNumbers() {
        const doc = api.getDocument()
        api.withUndo('删除页码', function () {
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const section = sections.Item(i)
                for (let f = 1; f <= 3; f++) {
                    try { removeOldPageNumber(doc, i, section.Footers.Item(f)) } catch (e) { }
                }
            }
        })
        api.getApp().StatusBar = '已删除页码，页脚其他内容已保留'
    }

    global.GwPageNumber = {
        addCenter: addCenterPageNumbers,
        addOutside: addOutsidePageNumbers,
        setStart: setStartNumber,
        applyFromSettings: applyFromSettings,
        remove: removePageNumbers
    }
})(window)
