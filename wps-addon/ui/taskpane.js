(function () {
    const actions = {
        fullFormat: function () { GwQuick.fullFormat() },
        removeTrailingBlankPage: function () { GwQuick.removeTrailingBlankPage() },
        removeGhostChars: function () { GwQuick.removeGhostChars() },
        removeHeaders: function () { GwQuick.removeHeaders() },
        removeFooters: function () { GwQuick.removeFooters() },
        selectSimilarFormatting: function () { GwQuick.selectSimilarFormatting() },
        openSettings: function () { GwLayout.openSettings('page') },
        heading1: function () { GwHeading.setLevel(1) },
        heading2: function () { GwHeading.setLevel(2) },
        heading3: function () { GwHeading.setLevel(3) },
        heading4: function () { GwHeading.setLevel(4) },
        headingPromote: function () { GwHeading.promote() },
        headingDemote: function () { GwHeading.demote() },
        bodyFormat: function () { GwFormat.setBodyFormat() },
        titleFormat: function () { GwFormat.setTitleFormat() },
        headFormat: function () { GwFormat.setHeadFormat() },
        nameFormat: function () { GwFormat.setNameFormat() },
        footFormat: function () { GwFormat.setFootFormat() },
        toggleEmphasis: function () { GwFormat.toggleEmphasisMark() },
        toggleHidden: function () { GwFormat.toggleHidden() },
        fontChangeDialog: function () { GwFormat.openFontChangeDialog() },
        indentFirstLine: function () { GwLayout.indentFirstLine() },
        alignTop: function () { GwLayout.alignTop() },
        insertLandscapePage: function () { GwLayout.insertLandscapePage() },
        removeHeaderLine: function () { GwLayout.removeHeaderLine() },
        convertNumbersToText: function () { GwLayout.convertNumbersToText() },
        insertDate: function () { GwInsert.insertDate() },
        insertRedLine: function () { GwInsert.insertRedLine() },
        insertFootSingle: function () { GwInsert.insertSingleFootTable() },
        insertFootDouble: function () { GwInsert.insertDoubleFootTable() },
        removeAllSpaces: function () { GwClean.removeAllSpaces() },
        removeEmptyLines: function () { GwClean.removeEmptyLines() },
        removeHyperlinks: function () { GwClean.removeHyperlinks() },
        removeGraphics: function () { GwClean.removeGraphics() },
        punctuationToChinese: function () { GwClean.punctuationToChinese() },
        autoReplace: function () { GwClean.autoReplace(document.getElementById('replaceRules').value) },
        savePdfCopy: function () { GwExport.savePdfCopy() }
    }

    function showPage(name) {
        document.querySelectorAll('.rail-btn[data-page]').forEach(function (button) {
            button.classList.toggle('active', button.getAttribute('data-page') === name)
        })
        document.querySelectorAll('.page').forEach(function (page) {
            page.classList.toggle('active', page.id === 'page-' + name)
        })
    }

    document.querySelectorAll('.rail-btn[data-page]').forEach(function (button) {
        button.addEventListener('click', function () {
            showPage(button.getAttribute('data-page'))
        })
    })

    document.addEventListener('click', function (event) {
        const button = event.target.closest('[data-action]')
        if (!button) return
        const action = actions[button.getAttribute('data-action')]
        if (!action) return
        try {
            action()
        } catch (e) {
            console.error(e)
            GwApi.showError(e, '执行失败')
        }
    })

    document.getElementById('openSettings').addEventListener('click', function () {
        GwLayout.openSettings('page')
    })

    const rules = GwSettings.get().replaceRules || []
    document.getElementById('replaceRules').value = rules.join('\n')
})(window)
