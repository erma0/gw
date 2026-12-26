(function (global) {
    const api = global.GwApi
    const EMPTY_FIELD = -1

    function pageFont() {
        return GwSettings.get().fonts.pageNumber
    }

    function applyFont(target) {
        const font = pageFont()
        try {
            target.Font.Name = font.name
            target.Font.NameFarEast = font.name
            target.Font.Size = font.size
            target.Font.Bold = font.bold ? 1 : 0
            target.Font.Italic = font.italic ? 1 : 0
        } catch (e) {
            console.warn('设置页码字体失败', e)
        }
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
        const range = footer.Range
        try { range.ParagraphFormat.Alignment = alignment } catch (e) { }
        if (indent) {
            try { range.ParagraphFormat.CharacterUnitRightIndent = indent.right || 0 } catch (e) { }
            try { range.ParagraphFormat.CharacterUnitLeftIndent = indent.left || 0 } catch (e) { }
            try { range.ParagraphFormat.CharacterUnitFirstLineIndent = indent.first || 0 } catch (e) { }
        }
        applyFont(range)

        // 页脚 Range 的 End 包含段落标记，直接 InsertAfter 会被忽略，必须在 End - 1 处插入
        const appended = footer.Range
        appended.SetRange(appended.End - 1, appended.End - 1)
        appended.InsertAfter('—   —')

        const start = footer.Range.End - 6
        const segment = footer.Range
        segment.SetRange(start, start + 5)
        applyFont(segment)

        // PAGE 域必须落在非空 Range 上，折叠 Range 插入的域不会保存
        const target = footer.Range
        target.SetRange(start + 2, start + 3)
        target.Fields.Add(target, EMPTY_FIELD, 'PAGE \\* Arabic')
        applyFont(footer.Range)
    }

    function footerTypes(section, doc) {
        const types = [1]
        let firstPage = false
        let oddEven = false
        try { firstPage = !!section.PageSetup.DifferentFirstPageHeaderFooter } catch (e) { }
        try { oddEven = !!section.PageSetup.OddAndEvenPagesHeaderFooter } catch (e) { }
        // 某些 WPS 版本节对象不暴露页眉页脚开关，回退到文档级 PageSetup
        if (!firstPage && doc && doc.PageSetup) {
            try { firstPage = !!doc.PageSetup.DifferentFirstPageHeaderFooter } catch (e) { }
        }
        if (!oddEven && doc && doc.PageSetup) {
            try { oddEven = !!doc.PageSetup.OddAndEvenPagesHeaderFooter } catch (e) { }
        }
        if (firstPage) types.push(2)
        if (oddEven) types.push(3)
        return types
    }

    function ensureSectionPageNumbers(doc, mode) {
        const sections = doc.Sections

        for (let i = 1; i <= sections.Count; i++) {
            const section = sections.Item(i)
            // 外侧页码需要显式处理首页页脚；居中/居右只处理实际启用的页脚类型
            const types = mode === 'outside' ? [1, 2, 3] : footerTypes(section, doc)
            for (let j = 0; j < types.length; j++) {
                let footer
                try { footer = section.Footers.Item(types[j]) } catch (e) { continue }

                let linked = false
                try { linked = footer.LinkToPrevious } catch (e) { }
                if (i > 1 && linked) continue
                if (footerHasPageNumber(footer)) continue

                try {
                    if (mode === 'center') insertIntoFooter(footer, 1)
                    else if (mode === 'right') insertIntoFooter(footer, 2)
                    // 外侧页码：偶数页靠左，奇数页和首页靠右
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
            .replace(/[\r\u0007\t\u3000\u00A0\u200B\u0001-\u0008 ]/g, '')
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

    function cleanupDashParagraphs(paragraphs, pageParagraphs) {
        if (!paragraphs) return

        for (let i = paragraphs.Count; i >= 1; i--) {
            if (!pageParagraphs[i]) continue
            try {
                const paragraph = paragraphs.Item(i)
                if (!isPageTemplate(paragraph.Range.Text)) continue
                if (paragraphs.Count > 1) {
                    paragraph.Range.Delete()
                } else {
                    const range = paragraph.Range
                    range.SetRange(range.Start, range.End - 1)
                    range.Delete()
                }
            } catch (e) {
                console.warn('清理页码残留失败', e)
            }
        }
    }

    function removePageFieldsInFooter(footer) {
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
                    const whole = footer.Range
                    whole.SetRange(field.Code.Start, field.Result.End)
                    whole.Delete()
                } catch (e) {
                    console.warn('删除页码域失败', e)
                }
            }
        }

        cleanupDashParagraphs(paragraphs, pageParagraphs)
    }

    function clearPageNumbers(doc) {
        const sections = doc.Sections
        for (let i = 1; i <= sections.Count; i++) {
            for (let f = 1; f <= 3; f++) {
                let footer
                try { footer = sections.Item(i).Footers.Item(f) } catch (e) { continue }
                removePageFieldsInFooter(footer)
            }
        }
    }

    function applyCenter() {
        const started = Date.now()
        const doc = api.getDocument()

        api.withUndo('设置居中页码', function () {
            clearPageNumbers(doc)

            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const section = sections.Item(i)
                try { section.PageSetup.OddAndEvenPagesHeaderFooter = false } catch (e) { }
                const types = footerTypes(section, doc)
                for (let j = 0; j < types.length; j++) {
                    try {
                        section.Footers.Item(types[j]).Range.ParagraphFormat.Alignment = 1
                    } catch (e) { }
                }
            }

            ensureSectionPageNumbers(doc, 'center')
        })

        if (!verifyPageNumbers('居中页码设置失败')) return
        saveMode('center')
        if (api.perfLog) api.perfLog('页码居中', Date.now() - started)
    }

    function applyOutside() {
        const started = Date.now()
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

            ensureSectionPageNumbers(doc, 'outside')
        })

        if (!verifyPageNumbers('外侧页码设置失败')) return
        saveMode('outside')
        if (api.perfLog) api.perfLog('页码外侧', Date.now() - started)
    }

    function applyRight() {
        const started = Date.now()
        const doc = api.getDocument()

        api.withUndo('设置居右页码', function () {
            clearPageNumbers(doc)

            const sections = doc.Sections
            for (let i = 1; i <= sections.Count; i++) {
                const section = sections.Item(i)
                try { section.PageSetup.OddAndEvenPagesHeaderFooter = false } catch (e) { }
                const types = footerTypes(section, doc)
                for (let j = 0; j < types.length; j++) {
                    try {
                        section.Footers.Item(types[j]).Range.ParagraphFormat.Alignment = 2
                    } catch (e) { }
                }
            }

            ensureSectionPageNumbers(doc, 'right')
        })

        if (!verifyPageNumbers('居右页码设置失败')) return
        saveMode('right')
        if (api.perfLog) api.perfLog('页码居右', Date.now() - started)
    }

    function saveMode(mode) {
        if (typeof GwSettings.patch === 'function') {
            GwSettings.patch({ page: { pageNumberMode: mode } })
        } else {
            const settings = GwSettings.get()
            settings.page.pageNumberMode = mode
            GwSettings.save(settings)
        }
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
    }

    global.GwPageNumber = {
        addCenter: applyCenter,
        addOutside: applyOutside,
        addRight: applyRight,
        applyFromSettings: applyFromSettings,
        remove: remove
    }
})(window)
