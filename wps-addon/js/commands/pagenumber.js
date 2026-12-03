(function (global) {
    const api = global.GwApi
    const EMPTY_FIELD = -1
    const ALIGN_LEFT = 0
    const ALIGN_CENTER = 1
    const ALIGN_RIGHT = 2

    function clearRange(range) {
        try { range.Text = '' } catch (e) { }
    }

    function clearFooters(section) {
        for (let i = 1; i <= 3; i++) {
            try { clearRange(section.Footers.Item(i).Range) } catch (e) { }
        }
    }

    function addPageField(footer, alignment, rightIndent, firstLineIndent) {
        const font = GwSettings.get().fonts.pageNumber
        const range = footer.Range

        clearRange(range)
        range.ParagraphFormat.Alignment = alignment
        try {
            if (rightIndent) range.ParagraphFormat.CharacterUnitRightIndent = rightIndent
            if (firstLineIndent) range.ParagraphFormat.CharacterUnitFirstLineIndent = firstLineIndent
        } catch (e) { }

        range.Text = '— '
        range.Collapse(0)
        range.Fields.Add(range, EMPTY_FIELD, 'PAGE \\* Arabic')

        const tail = footer.Range
        tail.Collapse(0)
        tail.InsertAfter(' —')

        try {
            const full = footer.Range
            full.Font.Name = font.name
            full.Font.NameFarEast = font.name
            full.Font.Size = font.size
            full.Font.Bold = font.bold ? 1 : 0
            full.Font.Italic = font.italic ? 1 : 0
        } catch (e) {
            console.warn('设置页码字体失败', e)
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

        settings.page.pageNumberMode = mode
        GwSettings.save(settings)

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

                clearFooters(section)

                if (mode === 'center') {
                    section.PageSetup.OddAndEvenPagesHeaderFooter = false
                    addPageField(odd, ALIGN_CENTER)
                } else {
                    section.PageSetup.OddAndEvenPagesHeaderFooter = true
                    addPageField(odd, ALIGN_RIGHT, 1)
                    addPageField(even, ALIGN_LEFT, 0, 1)
                }

                try {
                    odd.PageNumbers.RestartNumberingAtSection = i === 1
                    if (i === 1) odd.PageNumbers.StartingNumber = startNumber
                } catch (e) {
                    console.warn('设置页码起始值失败', e)
                }
            }
        })

        api.getApp().StatusBar = mode === 'center' ? '已设置居中页码' : '已设置外侧页码'
    }

    function addCenterPageNumbers() {
        applyPageNumbers('center')
    }

    function addOutsidePageNumbers() {
        applyPageNumbers('outside')
    }

    function setStartNumber() {
        const current = GwSettings.get().page.pageNumberStart || 1
        const value = prompt('设置文档起始页码（第 1 页显示的数字）：', String(current))
        if (value === null) return
        const number = Number(value)
        if (!Number.isFinite(number) || number < 1) {
            alert('请输入大于 0 的页码')
            return
        }
        const settings = GwSettings.get()
        settings.page.pageNumberStart = number
        GwSettings.save(settings)
        applyPageNumbers(settings.page.pageNumberMode || 'outside')
    }

    function removePageNumbers() {
        const doc = api.getDocument()
        api.withUndo('删除页码', function () {
            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                clearFooters(sections.Item(i))
            }
        })
        api.getApp().StatusBar = '已删除页码'
    }

    global.GwPageNumber = {
        addCenter: addCenterPageNumbers,
        addOutside: addOutsidePageNumbers,
        setStart: setStartNumber,
        remove: removePageNumbers
    }
})(window)
