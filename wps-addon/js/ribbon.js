(function (global) {
    const api = global.GwApi

    const ICON_DIR = 'images/icons/'

    const IMAGE_MAP = {
        btnFullFormat: 'wand-sparkles',
        btnTitleFormat: 'heading',
        btnBodyFormat: 'align-left',
        btnPaper: 'file-cog',
        btnRules: 'list-checks',
        btnDocStyles: 'palette',
        btnH1: 'heading-1',
        btnH2: 'heading-2',
        btnH3: 'heading-3',
        btnH4: 'heading-4',
        btnPromote: 'arrow-up',
        btnDemote: 'arrow-down',
        btnCorrectNumbers: 'list-ordered',
        btnHead: 'bold',
        btnName: 'type',
        btnFoot: 'text',
        btnEmphasis: 'circle-dot',
        btnHidden: 'eye-off',
        btnFontChange: 'replace',
        btnWesternTimes: 'languages',
        btnSettings: 'settings',
        btnGongwenPage: 'scan',
        btnIndent: 'indent-increase',
        btnAlignTop: 'align-start-vertical',
        btnNumToText: 'arrow-right-left',
        btnDate: 'calendar-days',
        btnBracket: 'brackets',
        btnRedLine: 'minus',
        btnFootSingle: 'rows-2',
        btnFootDouble: 'rows-3',
        btnRedHeaderSingle: 'flag',
        btnRedHeaderMulti: 'flag',
        btnTopLetterLine: 'separator-horizontal',
        btnBottomLetterLine: 'separator-horizontal',
        btnProcessTail: 'file-check',
        btnSeal: 'stamp',
        btnPageCenter: 'align-center',
        btnPageOutside: 'columns-2',
        btnPageRight: 'align-left',
        btnPageRemove: 'file-x',
        btnSelectPage: 'mouse-pointer-2',
        btnSelectShapes: 'square-dashed-mouse-pointer',
        btnImageFloat: 'image-up',
        btnImageInline: 'image-down',
        btnDeleteShapes: 'trash-2',
        btnRemoveTrailingBlank: 'file-minus',
        btnRemoveGhost: 'ghost',
        btnAutoReplace: 'replace',
        btnPdf: 'file-type',
        btnDoc: 'file-text',
        btnSimilar: 'highlighter',
        btnSpeak: 'volume-2',
        btnHelp: 'circle-help',
        btnFeedback: 'message-square',
        mnuFontPreset: 'replace',
        mnuNumberTools: 'list-ordered',
        mnuHeadingMore: 'file-cog',
        mnuMore: 'file-cog',
        mnuHeading: 'list-ordered',
        mnuTextMore: 'type',
        mnuFoot: 'rows-2',
        mnuRedHeader: 'flag',
        mnuSymbols: 'sigma',
        mnuSelect: 'mouse-pointer-2',
        mnuImage: 'image-up',
        mnuClean: 'sparkles',
        mnuSecurity: 'shield-check',
        mnuHelp: 'circle-help',
        btnInsertSymbols: 'list-checks',
        btnSymbolPanel: 'sigma',
        'clean.removeAllSpaces': 'eraser',
        'clean.removeSelectionSpaces': 'eraser',
        'clean.reflowParagraphs': 'wrap-text',
        'clean.removeEmptyLines': 'list-x',
        'clean.removeHyperlinks': 'unlink',
        'clean.removeGraphics': 'image-off',
        'clean.removePageBreaks': 'scissors',
        'clean.removeSectionBreaks': 'scissors',
        'clean.removeBlankPages': 'file-x',
        'clean.removeLeadingSpaces': 'indent-decrease',
        'clean.removeTableEmptyRows': 'table',
        'clean.removeHeaderWatermark': 'paintbrush',
        'clean.removeMessyFormatting': 'eraser',
        'clean.convertLineBreaks': 'corner-down-left',
        'clean.chineseLatinSpace': 'space',
        'clean.punctuationToChinese': 'languages',
        'clean.punctuationToEnglish': 'languages',
        'clean.removeHeaders': 'remove-formatting',
        'clean.removeFooters': 'remove-formatting',
        'security.protectDocument': 'shield-check',
        'security.unprotectDocument': 'shield-off',
        'security.setOpenPassword': 'key-round',
        'security.clearOpenPassword': 'key-round',
        'security.setWritePassword': 'key',
        'security.clearWritePassword': 'key'
    }

    const ACTIONS = {
        btnFullFormat: function () { global.GwQuick.fullFormat() },
        btnTitleFormat: function () { global.GwFormat.setTitleFormat() },
        btnBodyFormat: function () { global.GwFormat.setBodyFormat() },
        btnPaper: function () { global.GwLayout.openSettings('page') },
        btnSettings: function () { global.GwLayout.openSettings('fonts') },
        btnRules: function () { global.GwRules.openEditor() },
        btnDocStyles: function () { global.GwRules.createDocumentStyles() },
        btnDlgRules: function () { global.GwRules.openEditor() },
        btnDlgFonts: function () { global.GwLayout.openSettings('fonts') },
        btnDlgPage: function () { global.GwLayout.openSettings('page') },

        btnH1: function () { global.GwHeading.setLevel(1) },
        btnH2: function () { global.GwHeading.setLevel(2) },
        btnH3: function () { global.GwHeading.setLevel(3) },
        btnH4: function () { global.GwHeading.setLevel(4) },
        btnPromote: function () { global.GwHeading.promote() },
        btnDemote: function () { global.GwHeading.demote() },
        btnCorrectNumbers: function () { global.GwHeading.correctNumbers() },
        'quick.h1ToH2': function () { global.GwHeading.convertLevel(1, 2) },
        'quick.h2ToH3': function () { global.GwHeading.convertLevel(2, 3) },
        'quick.h3ToH4': function () { global.GwHeading.convertLevel(3, 4) },
        'quick.h4ToBody': function () { global.GwHeading.convertToBody() },
        'quick.bracketToCircle': function () { global.GwInsert.convertBracketsToCircled() },
        'quick.bracketToYear': function () { global.GwInsert.convertSymbolBrackets() },

        btnHead: function () { global.GwFormat.setHeadFormat() },
        btnName: function () { global.GwFormat.setNameFormat() },
        btnFoot: function () { global.GwFormat.setFootFormat() },
        btnEmphasis: function () { global.GwFormat.toggleEmphasisMark() },
        btnHidden: function () { global.GwFormat.toggleHidden() },
        btnFontChange: function () { global.GwFormat.openFontChangeDialog() },
        btnWesternTimes: function () { global.GwFormat.applyWesternFont('Times New Roman') },

        btnGongwenPage: function () { global.GwLayout.applyGongwenPage() },
        btnIndent: function () { global.GwLayout.indentFirstLine() },
        btnAlignTop: function () { global.GwLayout.alignTop() },
        btnNumToText: function () { global.GwLayout.convertNumbersToText() },

        btnDate: function () { global.GwInsert.insertDate() },
        btnBracket: function () { global.GwInsert.insertBracketPair() },
        btnRedLine: function () { global.GwInsert.insertRedLine() },
        btnFootSingle: function () { global.GwInsert.insertSingleFootTable() },
        btnFootDouble: function () { global.GwInsert.insertDoubleFootTable() },
        btnRedHeaderSingle: function () { global.GwInsert.insertRedHeaderSingle() },
        btnRedHeaderMulti: function () { global.GwInsert.insertRedHeaderMulti() },
        btnTopLetterLine: function () { global.GwInsert.insertTopLetterLine() },
        btnBottomLetterLine: function () { global.GwInsert.insertBottomLetterLine() },
        btnProcessTail: function () { global.GwInsert.processTail() },
        btnInsertSymbols: function () { global.GwInsert.insertSelectedSymbols() },
        btnSymbolPanel: function () { global.GwInsert.openSymbolsDialog() },
        btnSeal: function () { global.GwSeal.openDialog() },

        btnPageCenter: function () { global.GwPageNumber.addCenter() },
        btnPageOutside: function () { global.GwPageNumber.addOutside() },
        btnPageRight: function () { global.GwPageNumber.addRight() },
        btnPageRemove: function () { global.GwPageNumber.remove() },

        btnSelectPage: function () { global.GwObjects.selectCurrentPage() },
        btnSelectShapes: function () { global.GwObjects.selectAllShapes() },
        btnImageFloat: function () { global.GwObjects.imagesToFloating() },
        btnImageInline: function () { global.GwObjects.imagesToInline() },
        btnDeleteShapes: function () { global.GwObjects.deleteShapes() },

        btnRemoveTrailingBlank: function () { global.GwQuick.removeTrailingBlankPage() },
        btnRemoveGhost: function () { global.GwQuick.removeGhostChars() },
        btnAutoReplace: function () {
            const saved = global.GwSettings.get().replaceRules || []
            if (!saved.length) {
                global.GwLayout.openSettings('general')
                return
            }
            global.GwClean.autoReplace()
        },

        btnPdf: function () { global.GwExport.savePdfCopy() },
        btnDoc: function () { global.GwExport.saveDocCopy() },

        btnSimilar: function () { global.GwQuick.selectSimilarFormatting() },
        btnSpeak: function () { global.GwQuick.speakSelection() },
        btnHelp: function () { global.GwQuick.openHelp() },
        btnFeedback: function () { global.GwQuick.openFeedback() }
    }

    const CLEAN_ACTIONS = {
        removeAllSpaces: 'removeAllSpaces',
        removeSelectionSpaces: 'removeSelectionSpaces',
        reflowParagraphs: 'reflowParagraphs',
        removeEmptyLines: 'removeEmptyLines',
        removeHyperlinks: 'removeHyperlinks',
        removeGraphics: 'removeGraphics',
        removePageBreaks: 'removePageBreaks',
        removeSectionBreaks: 'removeSectionBreaks',
        removeBlankPages: 'removeBlankPages',
        removeLeadingSpaces: 'removeParagraphLeadingSpaces',
        removeTableEmptyRows: 'removeTableEmptyRows',
        removeHeaderWatermark: 'removeHeaderWatermark',
        removeMessyFormatting: 'removeMessyFormatting',
        convertLineBreaks: 'convertLineBreaksToParagraphs',
        chineseLatinSpace: 'addSpaceBetweenChineseAndLatin',
        punctuationToChinese: 'punctuationToChinese',
        punctuationToEnglish: 'punctuationToEnglish',
        removeHeaders: 'clearHeaders',
        removeFooters: 'clearFooters'
    }

    Object.keys(CLEAN_ACTIONS).forEach(function (id) {
        const method = CLEAN_ACTIONS[id]
        ACTIONS['clean.' + id] = function () { global.GwClean[method]() }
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
        'sym.bracket',
        'sym.circled',
        'sym.square',
        'sym.star',
        'sym.triangle',
        'sym.check',
        'sym.reference',
        'sym.squareMeter',
        'sym.celsius',
        'sym.permille'
    ].forEach(function (id) {
        ACTIONS[id] = function (control) {
            global.GwInsert.toggleSymbol(id, control && control.Pressed)
        }
    })

    ;[
        ['protectDocument', 'protect'],
        ['unprotectDocument', 'unprotect'],
        ['setOpenPassword', 'open'],
        ['setWritePassword', 'write']
    ].forEach(function (item) {
        ACTIONS['security.' + item[0]] = function () { global.GwSecurity.openDialog(item[1]) }
    })

    ACTIONS['security.clearOpenPassword'] = function () { global.GwSecurity.clearOpenPassword() }
    ACTIONS['security.clearWritePassword'] = function () { global.GwSecurity.clearWritePassword() }

    function OnAddinLoad(ribbonUI) {
        api.ribbon = ribbonUI
        return true
    }

    function GetImage(control) {
        const name = IMAGE_MAP[control.Id]
        return name ? ICON_DIR + name + '.png' : ''
    }

    function GetPressed(control) {
        return !!(global.GwInsert && global.GwInsert.isSymbolSelected(control.Id))
    }

    function OnAction(control) {
        const action = ACTIONS[control.Id]
        if (!action) {
            console.warn('未注册的功能区命令：' + control.Id)
            return true
        }
        try {
            action(control)
        } catch (e) {
            api.showError(e, '执行失败')
        }
        return true
    }

    global.OnAddinLoad = OnAddinLoad
    global.GetImage = GetImage
    global.GetPressed = GetPressed
    global.OnAction = OnAction
})(window)
