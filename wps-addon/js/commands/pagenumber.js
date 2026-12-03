(function (global) {
    const api = global.GwApi
    const PAGE_FIELD = 33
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

    function addPageField(footer, alignment) {
        const font = GwSettings.get().fonts.pageNumber
        const range = footer.Range

        clearRange(range)
        range.ParagraphFormat.Alignment = alignment
        try {
            footer.PageNumbers.NumberStyle = 57
            footer.PageNumbers.Add(alignment, false)
        } catch (e) {
            range.Collapse(0)
            range.Fields.Add(range, PAGE_FIELD)
            footer.Range.InsertBefore('— ')
            footer.Range.InsertAfter(' —')
        }

        try {
            footer.Range.Font.Name = font.name
            footer.Range.Font.NameFarEast = font.name
            footer.Range.Font.Size = font.size
        } catch (e) { }
    }

    function applyPageNumbers(mode) {
        const doc = api.getDocument()
        const settings = GwSettings.get()
        const startNumber = Number(settings.pageNumberStart) || 1
        settings.pageNumberMode = mode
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
                    addPageField(odd, ALIGN_RIGHT)
                    addPageField(even, ALIGN_LEFT)
                }

                try {
                    odd.PageNumbers.NumberStyle = 0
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
        const value = prompt('从第几页开始，将该页设为第 1 页：', String(GwSettings.get().pageNumberStart || 1))
        if (value === null) return
        const number = Number(value)
        if (!Number.isFinite(number) || number < 1) {
            alert('请输入大于 0 的页码')
            return
        }
        const settings = GwSettings.get()
        settings.pageNumberStart = number
        GwSettings.save(settings)
        applyPageNumbers(settings.pageNumberMode || 'outside')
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
