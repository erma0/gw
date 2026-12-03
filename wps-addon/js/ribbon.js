(function (global) {
    const api = global.GwApi

    const IMAGE_MAP = {
        btnFullFormat: 'images/title1.png',
        btnTitleFormat: 'images/title.png',
        btnBodyFormat: 'images/body.png',
        btnPaper: 'images/page-setup.png',
        btnRules: 'images/font-settings.png',
        btnH1: 'images/title1.png',
        btnH2: 'images/title2.png',
        btnH3: 'images/title3.png',
        btnH4: 'images/title4.png',
        btnHead: 'images/head.png',
        btnName: 'images/name.png',
        btnFoot: 'images/foot-format.png',
        btnEmphasis: 'images/emphasis.png',
        btnHidden: 'images/hidden.png',
        btnSettings: 'images/font-settings.png',
        btnIndent: 'images/indent.png',
        btnAlignTop: 'images/align-top.png',
        btnLandscape: 'images/landscape.png',
        btnHeaderLine: 'images/header-line.png',
        btnNumToText: 'images/num2txt.png',
        btnDate: 'images/date.png',
        btnRedLine: 'images/line.png',
        btnPdf: 'images/pdf.png',
        btnHelp: 'images/help.png'
    }

    const ACTIONS = {
        btnFullFormat: function () { global.GwQuick.fullFormat() },
        btnTitleFormat: function () { global.GwFormat.setTitleFormat() },
        btnBodyFormat: function () { global.GwFormat.setBodyFormat() },
        btnPaper: function () { global.GwLayout.openSettings('page') },
        btnSettings: function () { global.GwLayout.openSettings('fonts') },
        btnRules: function () { global.GwRules.openEditor() },
        btnDocStyles: function () { global.GwRules.createDocumentStyles() },

        btnH1: function () { global.GwHeading.setLevel(1) },
        btnH2: function () { global.GwHeading.setLevel(2) },
        btnH3: function () { global.GwHeading.setLevel(3) },
        btnH4: function () { global.GwHeading.setLevel(4) },
        btnPromote: function () { global.GwHeading.promote() },
        btnDemote: function () { global.GwHeading.demote() },
        btnCorrectNumbers: function () { global.GwHeading.correctNumbers() },

        btnHead: function () { global.GwFormat.setHeadFormat() },
        btnName: function () { global.GwFormat.setNameFormat() },
        btnFoot: function () { global.GwFormat.setFootFormat() },
        btnEmphasis: function () { global.GwFormat.toggleEmphasisMark() },
        btnHidden: function () { global.GwFormat.toggleHidden() },
        btnFontChange: function () { global.GwFormat.openFontChangeDialog() },
        btnWesternTimes: function () { global.GwFormat.applyWesternFont('Times New Roman') },

        btnAutoMargins: function () { global.GwLayout.applyAutoMargins() },
        btnLayout22x28: function () { global.GwLayout.apply22x28() },
        btnA3ToA4: function () { global.GwLayout.convertA3ToA4() },
        btnIndent: function () { global.GwLayout.indentFirstLine() },
        btnAlignTop: function () { global.GwLayout.alignTop() },
        btnLandscape: function () { global.GwLayout.insertLandscapePage() },
        btnHeaderLine: function () { global.GwLayout.removeHeaderLine() },
        btnNumToText: function () { global.GwLayout.convertNumbersToText() },

        btnDate: function () { global.GwInsert.insertDate() },
        btnRedLine: function () { global.GwInsert.insertRedLine() },
        btnFootSingle: function () { global.GwInsert.insertSingleFootTable() },
        btnFootDouble: function () { global.GwInsert.insertDoubleFootTable() },
        btnRedHeaderSingle: function () { global.GwInsert.insertRedHeaderSingle() },
        btnRedHeaderMulti: function () { global.GwInsert.insertRedHeaderMulti() },
        btnTopLetterLine: function () { global.GwInsert.insertTopLetterLine() },
        btnBottomLetterLine: function () { global.GwInsert.insertBottomLetterLine() },
        btnProcessTail: function () { global.GwInsert.processTail() },
        btnBrackets: function () { global.GwInsert.convertSymbolBrackets() },
        btnCircled: function () { global.GwInsert.insertCircledNumber() },
        btnSeal: function () { global.GwSeal.openDialog() },

        btnPageCenter: function () { global.GwPageNumber.addCenter() },
        btnPageOutside: function () { global.GwPageNumber.addOutside() },
        btnPageStart: function () { global.GwPageNumber.setStart() },
        btnPageRemove: function () { global.GwPageNumber.remove() },

        btnRemoveTrailingBlank: function () { global.GwQuick.removeTrailingBlankPage() },
        btnRemoveGhost: function () { global.GwQuick.removeGhostChars() },
        btnAutoReplace: function () {
            const saved = global.GwSettings.get().replaceRules || []
            const text = prompt('每行一条规则，格式：查找 => 替换', saved.join('\n'))
            if (text === null) return
            global.GwClean.autoReplace(text)
        },

        btnPdf: function () { global.GwExport.savePdfCopy() },
        btnDoc: function () { global.GwExport.saveDocCopy() },

        btnSimilar: function () { global.GwQuick.selectSimilarFormatting() },
        btnSpeak: function () { global.GwQuick.speakSelection() },
        btnHelp: function () { global.GwQuick.openHelp() },
        btnFeedback: function () { global.GwQuick.openFeedback() }
    }

    ;[
        'removeAllSpaces',
        'removeSelectionSpaces',
        'reflowParagraphs',
        'removeEmptyLines',
        'removeHyperlinks',
        'removeGraphics',
        'removePageBreaks',
        'removeSectionBreaks',
        'removeBlankPages',
        'removeLeadingSpaces',
        'removeTableEmptyRows',
        'removeHeaderWatermark',
        'removeMessyFormatting',
        'convertLineBreaks',
        'chineseLatinSpace',
        'punctuationToChinese',
        'punctuationToEnglish',
        'removeHeaders',
        'removeFooters'
    ].forEach(function (name) {
        ACTIONS['clean.' + name] = function () { global.GwClean[name]() }
    })

    ;[
        'fsG2fs',
        'fs2fsG',
        'ktG2kt',
        'kt2ktG',
        'xbs2ht',
        'ht2xbs',
        'fs2fsGbk',
        'kt2ktGbk',
        'ht2htGbk',
        'xbs2xbsGbk',
        'fsGbk2fs',
        'ktGbk2kt',
        'htGbk2ht',
        'xbsGbk2xbs'
    ].forEach(function (name) {
        ACTIONS['preset.' + name] = function () { global.GwFormat.applyFontPreset(name) }
    })

    ;[
        'protectDocument',
        'unprotectDocument',
        'setOpenPassword',
        'clearOpenPassword',
        'setWritePassword',
        'clearWritePassword'
    ].forEach(function (name) {
        ACTIONS['security.' + name] = function () { global.GwSecurity[name]() }
    })

    ;['㎡', 'm³', '‰', '℃', '·', '……', '、', '——', '～', '〔〕', '《》', '〈〉',
        '×', '÷', '＋', '－', '①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧', '⑨', '⑩', '□', '★'
    ].forEach(function (symbol, index) {
        ACTIONS['sym.' + index] = function () { global.GwInsert.insertText(symbol) }
    })

    function OnAddinLoad(ribbonUI) {
        api.ribbon = ribbonUI
        return true
    }

    function GetImage(control) {
        return IMAGE_MAP[control.Id] || 'images/help.png'
    }

    function OnAction(control) {
        const action = ACTIONS[control.Id]
        if (!action) {
            console.warn('未注册的功能区命令：' + control.Id)
            return true
        }
        try {
            action()
        } catch (e) {
            api.showError(e, '执行失败')
        }
        return true
    }

    global.OnAddinLoad = OnAddinLoad
    global.GetImage = GetImage
    global.OnAction = OnAction
})(window)
