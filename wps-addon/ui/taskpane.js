(function () {
    const actions = {
        fullFormat: function () { GwQuick.fullFormat() },
        removeTrailingBlankPage: function () { GwQuick.removeTrailingBlankPage() },
        removeGhostChars: function () { GwQuick.removeGhostChars() },
        removeHeaders: function () { GwQuick.removeHeaders() },
        removeFooters: function () { GwQuick.removeFooters() },
        selectSimilarFormatting: function () { GwQuick.selectSimilarFormatting() },
        speakSelection: function () { GwQuick.speakSelection() },
        openHelp: function () { GwQuick.openHelp() },
        openFeedback: function () { GwQuick.openFeedback() },
        openSettings: function () { GwLayout.openSettings('page') },
        heading1: function () { GwHeading.setLevel(1) },
        heading2: function () { GwHeading.setLevel(2) },
        heading3: function () { GwHeading.setLevel(3) },
        heading4: function () { GwHeading.setLevel(4) },
        headingPromote: function () { GwHeading.promote() },
        headingDemote: function () { GwHeading.demote() },
        correctNumbers: function () { GwHeading.correctNumbers() },
        openRules: function () { GwRules.openEditor() },
        bodyFormat: function () { GwFormat.setBodyFormat() },
        titleFormat: function () { GwFormat.setTitleFormat() },
        headFormat: function () { GwFormat.setHeadFormat() },
        nameFormat: function () { GwFormat.setNameFormat() },
        footFormat: function () { GwFormat.setFootFormat() },
        toggleEmphasis: function () { GwFormat.toggleEmphasisMark() },
        toggleHidden: function () { GwFormat.toggleHidden() },
        fontChangeDialog: function () { GwFormat.openFontChangeDialog() },
        fontPresetFsG2Fs: function () { GwFormat.applyFontPreset('fsG2fs') },
        fontPresetFs2FsG: function () { GwFormat.applyFontPreset('fs2fsG') },
        fontPresetKtG2Kt: function () { GwFormat.applyFontPreset('ktG2kt') },
        fontPresetKt2KtG: function () { GwFormat.applyFontPreset('kt2ktG') },
        fontPresetXbs2Ht: function () { GwFormat.applyFontPreset('xbs2ht') },
        fontPresetHt2Xbs: function () { GwFormat.applyFontPreset('ht2xbs') },
        docStyles: function () { GwRules.createDocumentStyles() },
        autoMargins: function () { GwLayout.applyAutoMargins() },
        layout22x28: function () { GwLayout.apply22x28() },
        a3ToA4: function () { GwLayout.convertA3ToA4() },
        indentFirstLine: function () { GwLayout.indentFirstLine() },
        alignTop: function () { GwLayout.alignTop() },
        insertLandscapePage: function () { GwLayout.insertLandscapePage() },
        removeHeaderLine: function () { GwLayout.removeHeaderLine() },
        convertNumbersToText: function () { GwLayout.convertNumbersToText() },
        insertDate: function () { GwInsert.insertDate() },
        insertRedLine: function () { GwInsert.insertRedLine() },
        insertFootSingle: function () { GwInsert.insertSingleFootTable() },
        insertFootDouble: function () { GwInsert.insertDoubleFootTable() },
        redHeaderSingle: function () { GwInsert.insertRedHeaderSingle() },
        redHeaderMulti: function () { GwInsert.insertRedHeaderMulti() },
        topLetterLine: function () { GwInsert.insertTopLetterLine() },
        bottomLetterLine: function () { GwInsert.insertBottomLetterLine() },
        processTail: function () { GwInsert.processTail() },
        openSeal: function () { GwSeal.openDialog() },
        convertSymbolBrackets: function () { GwInsert.convertSymbolBrackets() },
        insertCircledNumber: function () { GwInsert.insertCircledNumber() },
        pageNumberCenter: function () { GwPageNumber.addCenter() },
        pageNumberOutside: function () { GwPageNumber.addOutside() },
        pageNumberStart: function () { GwPageNumber.setStart() },
        pageNumberRemove: function () { GwPageNumber.remove() },
        removeAllSpaces: function () { GwClean.removeAllSpaces() },
        removeSelectionSpaces: function () { GwClean.removeSelectionSpaces() },
        reflowParagraphs: function () { GwClean.reflowParagraphs() },
        removeEmptyLines: function () { GwClean.removeEmptyLines() },
        removeHyperlinks: function () { GwClean.removeHyperlinks() },
        removeGraphics: function () { GwClean.removeGraphics() },
        removePageBreaks: function () { GwClean.removePageBreaks() },
        removeSectionBreaks: function () { GwClean.removeSectionBreaks() },
        removeBlankPages: function () { GwClean.removeBlankPages() },
        removeLeadingSpaces: function () { GwClean.removeParagraphLeadingSpaces() },
        removeTableEmptyRows: function () { GwClean.removeTableEmptyRows() },
        removeHeaderWatermark: function () { GwClean.removeHeaderWatermark() },
        removeMessyFormatting: function () { GwClean.removeMessyFormatting() },
        convertLineBreaks: function () { GwClean.convertLineBreaksToParagraphs() },
        chineseLatinSpace: function () { GwClean.addSpaceBetweenChineseAndLatin() },
        punctuationToChinese: function () { GwClean.punctuationToChinese() },
        punctuationToEnglish: function () { GwClean.punctuationToEnglish() },
        autoReplace: function () { GwClean.autoReplace(document.getElementById('replaceRules').value) },
        savePdfCopy: function () { GwExport.savePdfCopy() },
        saveDocCopy: function () { GwExport.saveDocCopy() },
        protectDocument: function () { GwSecurity.protectDocument() },
        unprotectDocument: function () { GwSecurity.unprotectDocument() },
        setOpenPassword: function () { GwSecurity.setOpenPassword() },
        clearOpenPassword: function () { GwSecurity.clearOpenPassword() },
        setWritePassword: function () { GwSecurity.setWritePassword() },
        clearWritePassword: function () { GwSecurity.clearWritePassword() }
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
        const insertButton = event.target.closest('[data-insert]')
        if (insertButton) {
            try {
                GwInsert.insertText(insertButton.getAttribute('data-insert'))
            } catch (e) {
                console.error(e)
                GwApi.showError(e, '插入失败')
            }
            return
        }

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
