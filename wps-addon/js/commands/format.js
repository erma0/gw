(function (global) {
    const api = global.GwApi

    function applyFontRole(role, undoName, extra) {
        api.withUndo(undoName, function () {
            api.setFont(api.FONTS[role])
            if (extra) extra()
        })
    }

    function setBodyFormat() {
        GwRules.applyBuiltin('body')
    }

    function setTitleFormat() {
        GwRules.applyBuiltin('title')
    }

    function setHeadFormat() {
        applyFontRole('head', '三号黑体')
    }

    function setNameFormat() {
        applyFontRole('name', '三号楷体')
    }

    function setFootFormat() {
        applyFontRole('foot', '四号仿宋')
    }

    function toggleEmphasisMark() {
        api.withUndo('着重号', function () {
            const font = api.getSelection().Font
            font.EmphasisMark = font.EmphasisMark === api.ENUM.emphasisUnderSolidCircle
                ? api.ENUM.emphasisNone
                : api.ENUM.emphasisUnderSolidCircle
        })
    }

    function toggleHidden() {
        api.withUndo('隐藏文字', function () {
            const font = api.getSelection().Font
            font.Hidden = font.Hidden !== 0 ? 0 : -1
        })
    }

    function replaceInRange(target, findText, replaceText, wildcard, fontName) {
        const find = target.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()
        if (fontName) {
            find.Replacement.Font.Name = fontName
            try { find.Replacement.Font.NameAscii = fontName } catch (e) { }
        }
        find.Execute(findText, false, false, !!wildcard, false, false, true, 0, true, replaceText, 2)
    }

    // 字体替换优先走 XML：一次遍历 rFonts，比整篇 Find 快一个量级。
    // 返回 null 表示没走成（选区、修订跟踪、接口不可用、写回失败），调用方回退旧路径。
    function tryXmlFontRemap(spec, undoName) {
        const doc = api.getDocument()
        if (!global.GwDocXml || typeof global.DOMParser !== 'function') return null
        try {
            if (doc.TrackRevisions === true) return null
        } catch (e) { }
        const started = Date.now()
        let session = null
        try {
            session = global.GwDocXml.open()
        } catch (e) {
            if (api.perfLog) api.perfLog(undoName + '回退', 0, 'open:' + ((e && e.message) || e))
            return null
        }
        const changed = global.GwDocXml.remapFonts(session, spec)
        if (!changed.runs && !changed.fonts) {
            if (api.perfLog) api.perfLog(undoName, Date.now() - started, 'xml 无匹配')
            return { changed: 0 }
        }
        try {
            api.withBulk(undoName, function () {
                global.GwDocXml.write(session, undefined, {})
            })
        } catch (e) {
            if (e && e.fatal) throw e
            if (api.perfLog) api.perfLog(undoName + '回退', 0, 'write:' + ((e && e.message) || e))
            return null
        }
        if (api.perfLog) {
            api.perfLog(undoName, Date.now() - started,
                'xml runs=' + changed.runs + ' fonts=' + changed.fonts +
                ' paras=' + session.paragraphsBefore)
        }
        return { changed: changed.runs || changed.fonts }
    }

    function fontSwitch(oldFont, newFont, skipConfirm) {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !skipConfirm &&
            !confirm('未选定范围，将替换全文中的字体“' + oldFont + '”。\n继续执行？')) return false
        const target = selectionOnly ? selection : api.getDocument().Content

        if (!selectionOnly) {
            const result = tryXmlFontRemap({ eastAsiaFrom: oldFont, eastAsiaTo: newFont }, '替换字体')
            if (result) {
                if (!result.changed && !skipConfirm) api.notify('未找到使用“' + oldFont + '”的文本')
                return true
            }
        }

        api.withBulk('替换字体', function () {
            const find = target.Find
            find.ClearFormatting()
            find.Font.NameFarEast = oldFont
            find.Replacement.ClearFormatting()
            find.Replacement.Font.NameFarEast = newFont
            find.Execute('', false, false, false, false, false, true, selectionOnly ? 0 : 1, true, '', 2)
        })
        return true
    }

    function replaceAsciiFont(findText, fontName, undoName, skipConfirm) {
        if (!fontName) return
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !skipConfirm &&
            !confirm('未选定范围，将对全文执行“' + undoName + '”。\n继续执行？')) return false
        const target = selectionOnly ? selection : api.getDocument().Content

        if (!selectionOnly && findText) {
            const result = tryXmlFontRemap({ charPattern: findText, asciiTo: fontName }, undoName)
            if (result) {
                if (!result.changed) api.notify('未找到需要替换的文本')
                return true
            }
        }

        api.withBulk(undoName, function () {
            replaceInRange(target, findText, '^&', true, fontName)
        })
        return true
    }

    function replaceNumberFont(fontName, skipConfirm) {
        return replaceAsciiFont('[0-9]', fontName, '数字字体替换', skipConfirm)
    }

    function replaceLetterFont(fontName, skipConfirm) {
        return replaceAsciiFont('[a-zA-Z]', fontName, '字母字体替换', skipConfirm)
    }

    const FONT_PRESETS = {
        fsG2fs: [['仿宋_GB2312', '仿宋']],
        fs2fsG: [['仿宋', '仿宋_GB2312']],
        ktG2kt: [['楷体_GB2312', '楷体']],
        kt2ktG: [['楷体', '楷体_GB2312']],
        xbs2ht: [['方正小标宋_GBK', '黑体'], ['方正小标宋简体', '黑体']],
        ht2xbs: [['黑体', '方正小标宋_GBK']],
        fs2fsGbk: [['仿宋', '方正仿宋_GBK']],
        kt2ktGbk: [['楷体', '方正楷体_GBK']],
        ht2htGbk: [['黑体', '方正黑体_GBK']],
        xbs2xbsGbk: [['方正小标宋简体', '方正小标宋_GBK']],
        fsGbk2fs: [['方正仿宋_GBK', '仿宋']],
        ktGbk2kt: [['方正楷体_GBK', '楷体']],
        htGbk2ht: [['方正黑体_GBK', '黑体']],
        xbsGbk2xbs: [['方正小标宋_GBK', '方正小标宋简体']]
    }

    function applyFontPreset(key) {
        const pairs = FONT_PRESETS[key]
        if (!pairs) return
        const started = Date.now()
        const selectionOnly = api.hasSelection(api.getSelection())
        if (!selectionOnly &&
            !confirm('未选定范围，将替换全文中的相关字体。\n继续执行？')) return
        function work(ctx) {
            const update = ctx && ctx.update ? ctx.update : function () { }
            pairs.forEach(function (pair, index) {
                update(index, pairs.length, '正在替换 ' + pair[0] + ' → ' + pair[1])
                fontSwitch(pair[0], pair[1], true)
            })
            if (api.perfLog) api.perfLog('字体预设', Date.now() - started,
                key + ' ' + (selectionOnly ? '选区' : '全文'))
            return { summary: '已处理 ' + pairs.length + ' 组字体' }
        }

        if (typeof api.runTask === 'function') {
            return api.runTask({
                title: '字体预设替换',
                delay: 300,
                modal: false,
                total: pairs.length,
                cancelable: false,
                doneText: '字体替换完成',
                work: work
            })
        }
        work({ update: function () { } })
        api.notify('已处理 ' + pairs.length + ' 组字体')
    }

    function applyWesternFont(fontName) {
        if (!fontName) return

        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !confirm('未选定范围，将把全文西文和数字字体改为 ' + fontName + '。\n继续执行？')) return
        const target = selectionOnly ? selection : api.getDocument().Content

        if (!selectionOnly) {
            const result = tryXmlFontRemap({ charPattern: '[A-Za-z0-9]', asciiTo: fontName }, '西文字体替换')
            if (result) {
                if (!result.changed) api.notify('未找到需要替换的西文或数字')
                applyWesternFontSettings(fontName, selectionOnly)
                return
            }
        }

        api.withBulk('西文字体替换', function () {
            replaceInRange(target, '[A-Za-z]', '^&', true, fontName)
            replaceInRange(target, '[0-9]', '^&', true, fontName)
        })

        applyWesternFontSettings(fontName, selectionOnly)
    }

    function applyWesternFontSettings(fontName, selectionOnly) {
        const settings = GwSettings.get()
        settings.general.latinFont = fontName
        settings.general.numberFont = fontName
        GwSettings.save(settings)

        if (!selectionOnly) {
            try {
                const normal = api.getDocument().Styles.Item(-1)
                normal.Font.NameAscii = fontName
                normal.Font.NameOther = fontName
            } catch (e) { }
        }
    }

    // 原生格式刷：不自己实现取格式/刷格式，直接触发 WPS 功能区的 FormatPainter 命令
    function formatPainter() {
        const app = api.getApp()
        let bars = null
        try { bars = app && app.CommandBars } catch (e) { }
        if (!bars || typeof bars.ExecuteMso !== 'function') {
            api.notify('当前 WPS 版本不支持格式刷')
            return
        }
        try {
            bars.ExecuteMso('FormatPainter')
        } catch (e) {
            api.showError(e, '格式刷')
        }
    }

    function openFontChangeDialog() {
        api.showDialog('/ui/font-change.html', '指定字体替换', 520, 520)
    }

    global.GwFormat = {
        setBodyFormat: setBodyFormat,
        setTitleFormat: setTitleFormat,
        setHeadFormat: setHeadFormat,
        setNameFormat: setNameFormat,
        setFootFormat: setFootFormat,
        toggleEmphasisMark: toggleEmphasisMark,
        toggleHidden: toggleHidden,
        fontSwitch: fontSwitch,
        applyFontPreset: applyFontPreset,
        applyWesternFont: applyWesternFont,
        replaceNumberFont: replaceNumberFont,
        replaceLetterFont: replaceLetterFont,
        formatPainter: formatPainter,
        openFontChangeDialog: openFontChangeDialog
    }
})(window)
