(function (global) {
    const api = global.GwApi

    const ICON_DIR = 'images/icons/'
    const BLACK_ICON_DIR = 'images/icons/black/'
    const DEV_ID_PREFIX = 'gwdev_'

    function normalizeControlId(control) {
        const id = control && control.Id
        if (typeof id === 'string' && id.indexOf(DEV_ID_PREFIX) === 0) {
            return id.slice(DEV_ID_PREFIX.length)
        }
        return id
    }

    const IMAGE_MAP = {
        btnFullFormat: 'wand-sparkles',
        btnTitleFormat: 'heading',
        btnBodyFormat: 'align-left',
        btnDocStyles: 'palette',
        btnTemplates: 'file-text',
        mnuCompile: 'library-big',
        btnH1: 'heading-1',
        btnH2: 'heading-2',
        btnH3: 'heading-3',
        btnH4: 'heading-4',
        btnPromote: 'arrow-up',
        btnDemote: 'arrow-down',
        btnCorrectNumbers: 'list-ordered',
        btnHead: 'bold',
        btnName: 'type',
        btnFoot: 'letter-text',
        btnEmphasis: 'circle-dot',
        btnHidden: 'eye-off',
        btnGongwenPage: 'scan',
        btnIndent: 'indent-increase',
        btnAlignTop: 'indent-decrease',
        btnAlignCenter: 'align-center',
        btnAlignRight: 'align-right',
        btnNumToText: 'arrow-right-left',
        btnDate: 'calendar-days',
        btnPdfImport: 'file-pdf',
        btnWordImport: 'file-plus',
        btnExcelImport: 'spreadsheet',
        btnIntervalLine: 'paragraph-rule',
        btnBindLine: 'binding-line',
        btnFootSingle: 'rows-2',
        btnFootDouble: 'rows-3',
        btnFillFootTable: 'letter-text',
        btnOrgSettings: 'library-big',
        btnTablesToText: 'table-minus',
        btnRedHeaderSingle: 'flag',
        btnRedHeaderMulti: 'flag-multi',
        btnSimpleRedHeader: 'letter-text',
        btnLetterFormat: 'file-text',
        btnTopLetterLine: 'arrow-up-from-line',
        btnBottomLetterLine: 'arrow-down-to-line',
        btnProcessTail: 'file-plus',
        btnSeal: 'stamp',
        btnPageCenter: 'align-center',
        btnPageOutside: 'columns-2',
        btnPageRight: 'align-right',
        btnPageRemove: 'file-x',
        btnSelectPage: 'mouse-pointer-2',
        btnSelectShapes: 'square-dashed-mouse-pointer',
        btnImageFloat: 'image-up',
        btnImageInline: 'image-down',
        btnDeleteShapes: 'trash-2',
        btnRemoveTrailingBlank: 'file-minus',
        btnRemoveGhost: 'ghost',
        btnCustomReplace: 'replace',
        btnGeneralSettings: 'sparkles',
        btnDiagnose: 'scan',
        mnuCopy: 'file-text',
        btnSpeak: 'volume-2',
        btnHelp: 'circle-help',
        btnCheckUpdate: 'rotate-ccw',
        btnFeedback: 'message-square',
        btnAbout: 'info',
        mnuFontPreset: 'replace',
        mnuNumberConvert: 'replace',
        mnuInsertFile: 'file-plus',
        mnuGongwenParts: 'flag',
        mnuSymbols: 'omega',
        mnuPageNumber: 'file-digit',
        mnuChineseLatin: 'languages',
        mnuClean: 'sparkles',
        btnCleanGuide: 'wand-sparkles',
        btnProofread: 'spell-check',
        btnAiChat: 'message-square',
        mnuSecurity: 'shield-check',
        mnuOptions: 'sparkles',
        'clean.bracketsToSix': 'brackets',
        'clean.bracketsToSquare': 'brackets',
        'clean.bracketsToAscii': 'brackets',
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
        'clean.removeTableEmptyRows': 'table-minus',
        'clean.removeHeaderWatermark': 'image-off',
        'clean.removeMessyFormatting': 'remove-formatting',
        'clean.convertLineBreaks': 'corner-down-left',
        'clean.chineseLatinSpace': 'space',
        'clean.removeChineseLatinSpace': 'space',
        'clean.punctuationToChinese': 'languages',
        'clean.punctuationToEnglish': 'languages',
        btnFixQuoteFont: 'languages',
        'clean.removeHeaders': 'panel-top-close',
        'clean.removeFooters': 'panel-bottom-close',
        'security.protectDocument': 'shield-check',
        'security.unprotectDocument': 'shield-off',
        'security.setOpenPassword': 'lock',
        'security.clearOpenPassword': 'lock-open',
        'security.setWritePassword': 'lock',
        'security.clearWritePassword': 'lock-open'
    }

    const ACTIONS = {
        btnFullFormat: function () { global.GwRules.openFullFormat() },
        btnTitleFormat: function () { global.GwFormat.setTitleFormat() },
        btnBodyFormat: function () { global.GwFormat.setBodyFormat() },
        btnDocStyles: function () { global.GwRules.createDocumentStyles() },
        btnTemplates: function () { global.GwLayout.openTemplates() },
        'compile.merge': function () { global.GwCompile.openMerge() },
        'compile.current': function () { global.GwCompile.openCurrent() },
        btnDlgRules: function () { global.GwRules.openEditor() },
        btnDlgFonts: function () { global.GwLayout.openSettings('fonts') },
        btnDlgPage: function () { global.GwLayout.openSettings('page') },
        btnGeneralSettings: function () { global.GwLayout.openGeneralSettings() },
        btnDiagnose: function () { global.GwLayout.openDiagnose() },
        btnProofread: function () { global.GwProofread.open('result') },
        btnAiChat: function () { global.GwProofread.open('chat') },
        btnProofSettings: function () { global.GwProofread.open('settings') },

        btnH1: function () { global.GwHeading.setLevel(1) },
        btnH2: function () { global.GwHeading.setLevel(2) },
        btnH3: function () { global.GwHeading.setLevel(3) },
        btnH4: function () { global.GwHeading.setLevel(4) },
        btnPromote: function () { global.GwHeading.promote() },
        btnDemote: function () { global.GwHeading.demote() },
        btnCorrectNumbers: function () { global.GwHeading.correctNumbers() },
        'quick.bracketToCircle': function () { global.GwInsert.convertBracketsToCircled() },
        'quick.circleToBracket': function () { global.GwInsert.convertCircledToBrackets() },

        btnHead: function () { global.GwFormat.setHeadFormat() },
        btnName: function () { global.GwFormat.setNameFormat() },
        btnFoot: function () { global.GwFormat.setFootFormat() },
        btnEmphasis: function () { global.GwFormat.toggleEmphasisMark() },
        btnHidden: function () { global.GwFormat.toggleHidden() },
        btnFontChange: function () { global.GwFormat.openFontChangeDialog() },
        btnWesternTimes: function () { global.GwFormat.applyWesternFont('Times New Roman') },
        btnFixQuoteFont: function () { global.GwQuoteFont.repair() },

        btnGongwenPage: function () { global.GwLayout.applyGongwenPage() },
        btnIndent: function () { global.GwLayout.indentFirstLine() },
        btnAlignTop: function () { global.GwLayout.alignTop() },
        btnAlignCenter: function () { global.GwLayout.alignCenter() },
        btnAlignRight: function () { global.GwLayout.alignRight() },
        btnNumToText: function () { global.GwLayout.convertNumbersToText() },

        btnDate: function () { global.GwInsert.insertDate() },
        btnBracket: function () { global.GwInsert.insertBracketPair() },
        btnCheckbox: function () { global.GwInsert.insertCheckbox() },
        btnNoteMark: function () { global.GwInsert.insertNoteMark() },
        btnMoreSymbols: function () { global.GwInsert.openSymbolsDialog() },
        btnPdfImport: function () { global.GwObjects.openPdfImport() },
        btnWordImport: function () { global.GwInsert.insertWordFiles() },
        btnExcelImport: function () { global.GwInsert.insertExcelFile() },
        btnIntervalLine: function () { global.GwInsert.insertIntervalLine() },
        btnBindLine: function () { global.GwInsert.insertBindLine() },
        btnFootSingle: function () { global.GwInsert.insertSingleFootTable() },
        btnFootDouble: function () { global.GwInsert.insertDoubleFootTable() },
        btnFillFootTable: function () { global.GwInsert.fillFootTable() },
        btnOrgSettings: function () { global.GwLayout.openOrgSettings() },
        btnRedHeaderSingle: function () { global.GwInsert.insertRedHeaderSingle() },
        btnRedHeaderMulti: function () { global.GwInsert.insertRedHeaderMulti() },
        btnSimpleRedHeader: function () { global.GwInsert.insertSimpleRedHeader() },
        btnLetterFormat: function () { global.GwInsert.insertLetterFormat() },
        btnTopLetterLine: function () { global.GwInsert.insertTopLetterLine() },
        btnBottomLetterLine: function () { global.GwInsert.insertBottomLetterLine() },
        btnProcessTail: function () { global.GwInsert.processTail() },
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
        btnCustomReplace: function () { global.GwLayout.openReplaceSettings() },

        btnPdf: function () { global.GwExport.savePdfCopy() },
        btnDoc: function () { global.GwExport.saveDocCopy() },
        'imagecopy.png': function () { global.GwExport.saveImageCopy() },
        btnCurrentPageImage: function () { global.GwExport.saveCurrentPageImage() },
        btnBatchPdf: function () { global.GwExport.batchExportPdf() },
        btnTablesToText: function () { global.GwObjects.tablesToText() },

        btnSpeak: function () { global.GwQuick.speakSelection() },
        btnCheckUpdate: function () { global.GwUpdate.check({ manual: true }) },
        btnHelp: function () { global.GwQuick.openHelp() },
        btnFeedback: function () { global.GwQuick.openFeedback() },
        btnAbout: function () { global.GwQuick.openAbout() }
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
        removeChineseLatinSpace: 'removeSpaceBetweenChineseAndLatin',
        punctuationToChinese: 'punctuationToChinese',
        punctuationToEnglish: 'punctuationToEnglish',
        bracketsToSix: 'convertBracketsToSix',
        bracketsToSquare: 'convertBracketsToSquare',
        bracketsToAscii: 'convertBracketsToAscii',
        removeHeaders: 'clearHeaders',
        removeFooters: 'clearFooters'
    }

    Object.keys(CLEAN_ACTIONS).forEach(function (id) {
        const method = CLEAN_ACTIONS[id]
        ACTIONS['clean.' + id] = function () { global.GwClean[method]() }
    })
    ACTIONS['btnCleanGuide'] = function () { global.GwClean.openCleanGuide() }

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
        if (typeof api.cleanupTempFiles === 'function') {
            const cleanup = function () {
                try { api.cleanupTempFiles(24 * 60 * 60 * 1000) } catch (e) { }
            }
            // 临时目录清理放到启动完成后，避免同步 readdir 拖慢 WPS 启动
            if (typeof setTimeout === 'function') setTimeout(cleanup, 1500)
            else cleanup()
        }
        return true
    }

    function iconDir() {
        try {
            const settings = global.GwSettings && typeof global.GwSettings.get === 'function'
                ? global.GwSettings.get() : null
            const theme = settings && settings.general && settings.general.iconTheme
            if (theme === 'black') return BLACK_ICON_DIR
        } catch (e) { }
        return ICON_DIR
    }

    function GetImage(control) {
        const name = IMAGE_MAP[normalizeControlId(control)]
        return name ? iconDir() + name + '.png' : ''
    }

    function GetEnabled(control) {
        const id = normalizeControlId(control)
        if (id === 'mnuCopy') {
            try { return !!api.getDocument().Path } catch (e) { return false }
        }
        return true
    }

    // 这些命令会打开 WPS 原生模态窗口（文件选择、符号对话框），
    // 用户停留时间不应计入命令执行耗时。
    const NATIVE_MODAL_ACTIONS = {
        btnMoreSymbols: true,
        btnPdfImport: true,
        btnWordImport: true,
        btnExcelImport: true
    }

    function OnAction(control) {
        const controlId = normalizeControlId(control)
        const action = ACTIONS[controlId]
        if (!action) {
            console.warn('未注册的功能区命令：' + controlId)
            return true
        }
        const started = Date.now()
        const slow = 200
        const nativeModal = !!NATIVE_MODAL_ACTIONS[controlId]
        let modalWait = 0
        let restored = false
        const originals = {
            confirm: global.confirm,
            alert: global.alert,
            prompt: global.prompt
        }

        function wrapModal(name) {
            const original = originals[name]
            if (typeof original !== 'function') return
            try {
                global[name] = function () {
                    const waitStarted = Date.now()
                    try {
                        return original.apply(global, arguments)
                    } finally {
                        modalWait += Date.now() - waitStarted
                    }
                }
            } catch (e) { }
        }

        function restoreModal() {
            if (restored) return
            restored = true
            Object.keys(originals).forEach(function (name) {
                try { global[name] = originals[name] } catch (e) { }
            })
        }

        wrapModal('confirm')
        wrapModal('alert')
        wrapModal('prompt')

        // 动作执行前取段落数，避免动作关闭文档或弹窗后再次访问文档。
        let paragraphs = 0
        try { paragraphs = Number(api.getDocument().Paragraphs.Count) || 0 } catch (e) { }

        function logIfSlow(status) {
            restoreModal()
            let elapsed = Date.now() - started - modalWait
            if (elapsed < 0) elapsed = 0
            if (nativeModal) elapsed = 0
            const state = status || 'ok'
            const extra = 'paras=' + paragraphs +
                (nativeModal ? ' modal=native' : (modalWait ? ' wait=' + modalWait : ''))
            // 全量点击埋点，用于统计真实入口分布；慢操作再进 perf 日志
            if (api.usageLog) {
                api.usageLog(controlId, elapsed, state, extra)
            }
            if (api.perfLog && !nativeModal && (state !== 'ok' || elapsed >= slow)) {
                api.perfLog('Ribbon:' + controlId, elapsed, state === 'ok' ? '' : state)
            }
        }
        try {
            const result = action(control)
            if (result && typeof result.then === 'function') {
                result.then(function () {
                    logIfSlow()
                }, function () {
                    logIfSlow('失败')
                })
            } else {
                logIfSlow()
            }
        } catch (e) {
            logIfSlow('异常')
            api.showError(e, '执行失败')
        }
        return true
    }

    global.OnAddinLoad = OnAddinLoad
    global.GetImage = GetImage
    global.GetEnabled = GetEnabled
    global.OnAction = OnAction
})(window)
