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
        return !!find.Execute(findText, false, false, !!wildcard, false, false, true, 0, true, replaceText, 2)
    }

    function findFontReplace(target, oldFont, newFont, selectionOnly) {
        const find = target.Find
        find.ClearFormatting()
        find.Font.NameFarEast = oldFont
        find.Replacement.ClearFormatting()
        find.Replacement.Font.NameFarEast = newFont
        return !!find.Execute('', false, false, false, false, false, true, selectionOnly ? 0 : 1, true, '', 2)
    }

    // 字体替换优先走 XML：一次遍历 rFonts，比整篇 Find 快一个量级。
    // 返回 null 表示没走成（选区、修订跟踪、接口不可用、写回失败），调用方回退旧路径。
    // options.deferUndo 为 true 时由调用方统一开撤销记录，避免一次操作拆成多条撤销。
    function tryXmlFontRemap(spec, undoName, options) {
        const opts = options || {}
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
        try {
            const changed = global.GwDocXml.remapFonts(session, spec)
            if (!changed.runs && !changed.fonts) {
                if (api.perfLog) api.perfLog(undoName, Date.now() - started, 'xml 无匹配')
                return { changed: 0 }
            }
            const write = function () {
                global.GwDocXml.write(session, undefined, {})
            }
            if (opts.deferUndo) write()
            else api.withBulk(undoName, write)
            if (api.perfLog) {
                api.perfLog(undoName, Date.now() - started,
                    'xml runs=' + changed.runs + ' fonts=' + changed.fonts +
                    ' paras=' + session.paragraphsBefore)
            }
            return { changed: changed.runs || changed.fonts }
        } catch (e) {
            if (e && e.fatal) throw e
            if (api.perfLog) api.perfLog(undoName + '回退', 0, 'write:' + ((e && e.message) || e))
            return null
        }
    }

    // 字体预设优先走 XML：逐组在同一份 DOM 上替换，最后只写回一次、只占一条撤销记录。
    // 返回 { changed, missed }；XML 不可用时返回 null，由调用方整批回退 COM。
    function tryXmlFontPreset(pairs, undoName, replaceMissed) {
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
        try {
            let changed = 0
            const missed = []
            pairs.forEach(function (pair) {
                const result = global.GwDocXml.remapFonts(session, {
                    eastAsiaFrom: pair[0],
                    eastAsiaTo: pair[1]
                }) || {}
                const count = (result.runs || 0) || (result.fonts || 0)
                if (count) changed += count
                else missed.push(pair)
            })
            if (!changed) {
                if (api.perfLog) api.perfLog(undoName, Date.now() - started, 'xml 无匹配')
                return { changed: 0, missed: missed }
            }
            api.withBulk(undoName, function () {
                global.GwDocXml.write(session, undefined, {})
                // 未命中的组可能来自样式继承，写回后在同一条撤销记录里用 COM 补齐
                if (replaceMissed && missed.length) replaceMissed(missed)
            })
            if (api.perfLog) {
                api.perfLog(undoName, Date.now() - started,
                    'xml fonts=' + changed + ' missed=' + missed.length +
                    ' paras=' + session.paragraphsBefore)
            }
            return { changed: changed, missed: missed }
        } catch (e) {
            if (e && e.fatal) throw e
            if (api.perfLog) api.perfLog(undoName + '回退', 0, 'write:' + ((e && e.message) || e))
            return null
        }
    }

    function fontSwitch(oldFont, newFont, skipConfirm) {
        const selection = api.getSelection()
        const selectionOnly = api.hasSelection(selection)
        if (!selectionOnly && !skipConfirm &&
            !confirm('未选定范围，将替换全文中的字体“' + oldFont + '”。\n继续执行？')) return false
        const target = selectionOnly ? selection : api.getDocument().Content

        if (!selectionOnly) {
            const result = tryXmlFontRemap({ eastAsiaFrom: oldFont, eastAsiaTo: newFont }, '替换字体')
            if (result && result.changed) return true
            // XML 只改显式 rFonts；changed=0 时字体可能来自样式继承，继续用 COM Find 判定
        }

        let found = false
        api.withBulk('替换字体', function () {
            found = findFontReplace(target, oldFont, newFont, selectionOnly)
        })
        if (!selectionOnly && !skipConfirm && !found) api.notify('未找到使用“' + oldFont + '”的文本')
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
            if (result && result.changed) return true
        }

        let found = false
        api.withBulk(undoName, function () {
            found = replaceInRange(target, findText, '^&', true, fontName)
        })
        if (!selectionOnly && !found) api.notify('未找到需要替换的文本')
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
            function replaceCom(target, useSelection) {
                api.withBulk('字体预设替换', function () {
                    pairs.forEach(function (pair, index) {
                        update(index, pairs.length, '正在替换 ' + pair[0] + ' → ' + pair[1])
                        findFontReplace(target, pair[0], pair[1], useSelection)
                    })
                })
            }
            update(0, pairs.length, '正在替换字体…')
            if (selectionOnly) {
                replaceCom(api.getSelection(), true)
            } else {
                const result = tryXmlFontPreset(pairs, '字体预设替换', function (missed) {
                    const target = api.getDocument().Content
                    missed.forEach(function (pair) {
                        try { findFontReplace(target, pair[0], pair[1], false) } catch (e) { }
                    })
                })
                if (!result || !result.changed) replaceCom(api.getDocument().Content, false)
            }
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
        let missNotice = false
        // 全文文字替换、样式设置与 Normal 样式修改放在同一条撤销记录里
        api.withBulk('西文字体替换', function () {
            let xmlChanged = 0
            if (!selectionOnly) {
                const result = tryXmlFontRemap(
                    { charPattern: '[A-Za-z0-9]', asciiTo: fontName },
                    '西文字体替换',
                    { deferUndo: true }
                )
                if (result) xmlChanged = result.changed || 0
            }

            if (!xmlChanged) {
                let found = false
                if (replaceInRange(target, '[A-Za-z]', '^&', true, fontName)) found = true
                if (replaceInRange(target, '[0-9]', '^&', true, fontName)) found = true
                if (!selectionOnly && !found) missNotice = true
            }

            applyWesternFontSettings(fontName, selectionOnly)
        })
        if (missNotice) api.notify('未找到需要替换的西文或数字')
    }

    function applyWesternFontSettings(fontName, selectionOnly) {
        if (typeof GwSettings.patch === 'function') {
            GwSettings.patch({ general: { latinFont: fontName, numberFont: fontName } })
        } else {
            const settings = GwSettings.get()
            settings.general.latinFont = fontName
            settings.general.numberFont = fontName
            GwSettings.save(settings)
        }

        if (!selectionOnly) {
            try {
                const normal = api.getDocument().Styles.Item(-1)
                normal.Font.NameAscii = fontName
                normal.Font.NameOther = fontName
            } catch (e) { }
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
        openFontChangeDialog: openFontChangeDialog
    }
})(window)
