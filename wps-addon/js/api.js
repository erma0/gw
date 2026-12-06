(function (global) {
    const ENUM = {
        alignLeft: 0,
        alignCenter: 1,
        alignRight: 2,
        alignJustify: 3,
        orientPortrait: 0,
        orientLandscape: 1,
        paperA4: 7,
        layoutDefault: 0,
        lineSpaceExactly: 4,
        emphasisNone: 0,
        emphasisUnderSolidCircle: 4,
        lineStyleNone: 0,
        lineStyleSingle: 1,
        lineWidth225pt: 18,
        lineWidth100pt: 8,
        colorRed: 255,
        numberAllNumbers: 3,
        trailingNone: 2,
        outlineBodyText: 10,
        sectionBreakNextPage: 2,
        collapseEnd: 0,
        exportFormatPdf: 17,
        selectionNormal: 2,
        fieldPage: 33,
        fieldHyperlink: 88,
        informationInTable: 12,
        pageBreak: 7,
        formatDocument: 0,
        formatDocumentDefault: 16,
        taskPaneFormatting: 0
    }

    function getApp() {
        return global.Application
    }

    function getSettings() {
        return global.GwSettings.get()
    }

    function getDocument() {
        const doc = getApp().ActiveDocument
        if (!doc) throw new Error('当前没有打开的文档')
        return doc
    }

    function getSelection() {
        const selection = getApp().Selection
        if (!selection) throw new Error('无法获取当前选区')
        return selection
    }

    function withUndo(name, action) {
        const undo = getApp().UndoRecord
        if (undo) undo.StartCustomRecord(name)
        try {
            return action()
        } finally {
            if (undo) undo.EndCustomRecord()
        }
    }

    function withBulk(name, action) {
        const app = getApp()
        let previous = true
        try { previous = app.ScreenUpdating } catch (e) { }
        try { app.ScreenUpdating = false } catch (e) { }
        try {
            return withUndo(name, action)
        } finally {
            try { app.ScreenUpdating = previous } catch (e) { }
        }
    }

    async function withUndoAsync(name, action) {
        const undo = getApp().UndoRecord
        if (undo) undo.StartCustomRecord(name)
        try {
            return await action()
        } finally {
            if (undo) undo.EndCustomRecord()
        }
    }

    function setRangeFont(rangeFont, font) {
        if (!rangeFont || !font) return
        const general = getSettings().general || {}
        rangeFont.Name = font.name
        rangeFont.NameFarEast = font.name
        if (general.latinFont) {
            try { rangeFont.NameAscii = general.latinFont } catch (e) { }
            try { rangeFont.NameOther = general.latinFont } catch (e) { }
        }
        rangeFont.Size = font.size
        rangeFont.Bold = font.bold ? 1 : 0
        rangeFont.Italic = font.italic ? 1 : 0
    }

    function setFont(font) {
        if (!font) return
        setRangeFont(getSelection().Font, font)
    }

    function mmToPoints(mm) {
        return getApp().MillimetersToPoints(mm)
    }

    function cmToPoints(cm) {
        return getApp().CentimetersToPoints(cm)
    }

    function joinPath(folder, name) {
        if (!folder) return name
        const separator = folder.indexOf('\\') >= 0 ? '\\' : '/'
        return folder.replace(/[\\/]$/, '') + separator + name
    }

    function getDocumentBaseName() {
        const name = getDocument().Name
        const dot = name.lastIndexOf('.')
        return dot > 0 ? name.substring(0, dot) : name
    }

    function getUrlPath() {
        const url = document.location.toString()
        return url.substring(0, url.lastIndexOf('/'))
    }

    function getDocKey() {
        try {
            const doc = getDocument()
            const full = doc.FullName || doc.Name || ''
            if (!full) return 'default'
            let hash = 0
            for (let i = 0; i < full.length; i++) {
                hash = ((hash << 5) - hash + full.charCodeAt(i)) | 0
            }
            return 'd' + (hash >>> 0).toString(36)
        } catch (e) {
            return 'default'
        }
    }

    function showError(err, title) {
        const text = err && err.message ? err.message : String(err)
        alert((title ? title + '\n\n' : '') + text)
    }

    let notifyTimer = null
    let notifyBaseCaption = null

    function notifyCaption(message, duration) {
        const app = getApp()
        if (notifyBaseCaption === null) {
            try { notifyBaseCaption = app.Caption || '' } catch (e) { notifyBaseCaption = '' }
        }
        if (notifyTimer !== null) {
            try { clearTimeout(notifyTimer) } catch (e) { }
            notifyTimer = null
        }
        try { app.Caption = message } catch (e) {
            notifyBaseCaption = null
            return
        }
        try { app.ScreenRefresh() } catch (e) { }
        if (typeof setTimeout !== 'function') return
        notifyTimer = setTimeout(function () {
            notifyTimer = null
            const base = notifyBaseCaption
            notifyBaseCaption = null
            try { app.Caption = base } catch (e) { }
        }, typeof duration === 'number' ? duration : 2200)
        if (notifyTimer && typeof notifyTimer.unref === 'function') notifyTimer.unref()
    }

    const toastOpenedAt = {}
    const PENDING_TTL = 30000

    function pendingNoticeKey(docKey) {
        return 'gwPendingNotice:' + docKey
    }

    function dialogActiveKey(docKey) {
        return 'gwDialogActive:' + docKey
    }

    function callHostNotify(message, ms) {
        const hosts = [global.opener, global.parent]
        for (let i = 0; i < hosts.length; i++) {
            const host = hosts[i]
            if (!host || host === global) continue
            try {
                if (host.GW_MAIN_PAGE && host.GwApi && typeof host.GwApi.notify === 'function') {
                    host.GwApi.notify(message, ms)
                    return true
                }
            } catch (e) { }
        }
        return false
    }

    function writePendingNotice(storage, docKey, message, ms) {
        if (!storage) return false
        try {
            storage.setItem(pendingNoticeKey(docKey), JSON.stringify({
                text: String(message),
                duration: ms,
                expire: Date.now() + PENDING_TTL
            }))
            return true
        } catch (e) {
            return false
        }
    }

    function notify(message, duration) {
        if (!message) return
        const ms = typeof duration === 'number' ? duration : 2200
        const storage = global.wps && global.wps.PluginStorage
        const docKey = getDocKey()
        if (!global.GW_MAIN_PAGE) {
            // 对话框页面优先直接调用宿主，失败时写入待处理提示由宿主补发
            if (callHostNotify(message, ms)) return
            if (writePendingNotice(storage, docKey, message, ms)) return
            notifyCaption(message, ms)
            return
        }
        if (storage) {
            try {
                const now = Date.now()
                const toastKey = 'gwToast:' + docKey
                const openKey = 'gwToastOpen:' + docKey
                const seenKey = 'gwToastSeen:' + docKey
                let open = storage.getItem(openKey) === '1'
                if (open) {
                    const seen = Number(storage.getItem(seenKey) || 0)
                    if (!seen || now - seen > 900) open = false
                }
                storage.setItem(toastKey, JSON.stringify({
                    id: now + '-' + Math.random().toString(36).slice(2),
                    text: String(message),
                    duration: ms,
                    expire: now + ms
                }))
                if (!open && now - (toastOpenedAt[docKey] || 0) > 600) {
                    toastOpenedAt[docKey] = now
                    showDialog('/ui/toast.html?key=' + encodeURIComponent(docKey),
                        '提示', 420, 72, { modal: false, hasCaption: false })
                }
                return
            } catch (e) { }
        }
        notifyCaption(message, ms)
    }

    let taskSeq = 0

    async function runTask(options) {
        const opts = options || {}
        const work = opts.work
        if (typeof work !== 'function') return null
        const storage = global.wps && global.wps.PluginStorage
        const title = opts.title || '处理中'
        if (!storage) {
            try {
                return await work({ update: function () { }, isCancelled: function () { return false } })
            } catch (e) {
                showError(e, title + '失败')
                return null
            }
        }

        const docKey = getDocKey()
        const id = Date.now() + '-' + (++taskSeq) + '-' + Math.random().toString(36).slice(2, 6)
        const jobKey = 'gwFormatJob:' + docKey + ':' + id
        const cancelKey = 'gwFormatCancel:' + docKey + ':' + id
        const started = Date.now()
        let opened = false
        let lastDone = 0
        let lastTotal = Number(opts.total) || 0
        let lastText = opts.text || '正在处理…'

        function cleanup() {
            try { storage.removeItem(jobKey) } catch (e) { }
            try { storage.removeItem(cancelKey) } catch (e) { }
        }

        function write(state, extra) {
            const job = {
                state: state,
                done: lastDone,
                total: lastTotal,
                text: lastText,
                title: title,
                cancelable: opts.cancelable !== false,
                elapsed: Date.now() - started
            }
            if (extra) Object.assign(job, extra)
            try { storage.setItem(jobKey, JSON.stringify(job)) } catch (e) { }
        }

        function open() {
            if (opened) return
            opened = true
            try {
                showDialog('/ui/format-progress.html?job=' + encodeURIComponent(id) +
                    '&doc=' + encodeURIComponent(docKey) +
                    '&title=' + encodeURIComponent(title),
                    title, 420, 180, { modal: opts.modal !== false, hasCaption: false })
            } catch (e) {
                opened = false
            }
        }

        function update(done, total, text) {
            if (typeof done === 'number') lastDone = done
            if (typeof total === 'number') lastTotal = total
            if (text) lastText = text
            write('running')
            if (!opened && Date.now() - started >= (typeof opts.delay === 'number' ? opts.delay : 350)) {
                open()
            }
        }

        function isCancelled() {
            if (opts.cancelable === false) return false
            try { return storage.getItem(cancelKey) === '1' } catch (e) { return false }
        }

        if (opts.delay === 0) update(0, lastTotal, lastText)

        try {
            const result = await work({ update: update, isCancelled: isCancelled })
            if (isCancelled()) {
                write('cancelled')
                if (!opened) open()
                setTimeout(cleanup, 3000)
                return null
            }
            lastDone = lastTotal || lastDone
            write('done', {
                done: lastDone,
                total: lastTotal,
                summary: (result && result.summary) || opts.summary || '',
                doneText: opts.doneText || '完成',
                elapsed: Date.now() - started
            })
            if (opened) setTimeout(cleanup, 10000)
            else cleanup()
            return result
        } catch (e) {
            lastText = (e && e.message) || String(e)
            write('error')
            if (!opened) open()
            else setTimeout(cleanup, 60000)
            return null
        }
    }

    function dialogWindowActive() {
        const storage = global.wps && global.wps.PluginStorage
        if (!storage) return false
        try {
            const last = Number(storage.getItem(dialogActiveKey(getDocKey())) || 0)
            return !!last && Date.now() - last < 1200
        } catch (e) {
            return false
        }
    }

    function flushPendingNotices() {
        if (!global.GW_MAIN_PAGE) return false
        const storage = global.wps && global.wps.PluginStorage
        if (!storage || dialogWindowActive()) return false
        const key = pendingNoticeKey(getDocKey())
        try {
            const raw = storage.getItem(key)
            if (!raw) return false
            storage.removeItem(key)
            const pending = JSON.parse(raw)
            if (!pending || !pending.text) return false
            if (pending.expire && Date.now() >= pending.expire) return false
            notify(pending.text, pending.duration)
            return true
        } catch (e) {
            return false
        }
    }

    function startPendingPump() {
        if (!global.GW_MAIN_PAGE || typeof setInterval !== 'function') return
        const timer = setInterval(flushPendingNotices, 400)
        if (timer && typeof timer.unref === 'function') timer.unref()
    }

    function startDialogHeartbeat() {
        if (global.GW_MAIN_PAGE || typeof setInterval !== 'function') return
        const storage = global.wps && global.wps.PluginStorage
        if (!storage) return
        const key = dialogActiveKey(getDocKey())
        function beat() {
            try { storage.setItem(key, String(Date.now())) } catch (e) { }
        }
        beat()
        const timer = setInterval(beat, 500)
        if (timer && typeof timer.unref === 'function') timer.unref()
        if (typeof global.addEventListener === 'function') {
            global.addEventListener('beforeunload', function () {
                try { storage.setItem(key, '0') } catch (e) { }
            })
        }
    }

    function openUrl(url) {
        try {
            getApp().OAAssist.ShellExecute(url)
        } catch (e) {
            global.open(url)
        }
    }

    function hasSelection(target) {
        let selection = target
        if (!selection) selection = getSelection()
        if (!selection) return false
        if (typeof selection.Type === 'number') return selection.Type === ENUM.selectionNormal
        return !!(selection.Characters && selection.Characters.Count > 1)
    }

    function assignIfChanged(target, key, value, tolerance) {
        try {
            const current = target[key]
            if (tolerance !== undefined) {
                if (Math.abs(Number(current) - Number(value)) < tolerance) return
            } else if (current === value) {
                return
            }
        } catch (e) { }
        target[key] = value
    }

    function applyBaseFonts(gongwenLayout) {
        const doc = getDocument()
        const settings = getSettings()
        const bodyFont = settings.fonts.body
        if (!bodyFont) return

        const layout = typeof gongwenLayout === 'boolean' ? gongwenLayout : settings.page.gongwenLayout
        const font = doc.Styles.Item(-1).Font
        assignIfChanged(font, 'NameFarEast', bodyFont.name)
        if (settings.general.latinFont) {
            assignIfChanged(font, 'NameAscii', settings.general.latinFont)
            try { assignIfChanged(font, 'NameOther', settings.general.latinFont) } catch (e) { }
        }
        if (layout) assignIfChanged(font, 'Size', bodyFont.size)
    }

    function applyEmbedFonts(enabled) {
        const doc = getDocument()
        try {
            assignIfChanged(doc, 'EmbedTrueTypeFonts', !!enabled)
            assignIfChanged(doc, 'SaveSubsetFonts', !!enabled)
        } catch (e) {
            console.warn('嵌入字体设置失败', e)
        }
    }

    function applyPageSetup(options) {
        const app = getApp()
        const doc = getDocument()
        const settings = getSettings()
        const cfg = Object.assign({}, settings.page, options)
        let previous = true
        try { previous = app.ScreenUpdating } catch (e) { }
        try { app.ScreenUpdating = false } catch (e) { }

        try {
            withUndo('公文页面设置', function () {
                try {
                    applyBaseFonts(cfg.gongwenLayout)
                } catch (e) {
                    console.warn('默认字体设置失败', e)
                }

                const sections = doc.Sections
                for (let i = 1; i <= sections.Count; i++) {
                    const section = sections.Item(i)
                    const pageSetup = section.PageSetup

                    assignIfChanged(pageSetup, 'TopMargin', app.MillimetersToPoints(cfg.top), 0.5)
                    assignIfChanged(pageSetup, 'BottomMargin', app.MillimetersToPoints(cfg.bottom), 0.5)
                    assignIfChanged(pageSetup, 'LeftMargin', app.MillimetersToPoints(cfg.left), 0.5)
                    assignIfChanged(pageSetup, 'RightMargin', app.MillimetersToPoints(cfg.right), 0.5)
                    assignIfChanged(pageSetup, 'FooterDistance', app.MillimetersToPoints(cfg.footer), 0.5)

                    if (pageSetup.Orientation === ENUM.orientPortrait) {
                        assignIfChanged(pageSetup, 'PageWidth', app.CentimetersToPoints(21), 1)
                        assignIfChanged(pageSetup, 'PageHeight', app.CentimetersToPoints(29.7), 1)

                        if (cfg.gongwenLayout) {
                            // 公文版式靠页边距 + 固定行距控制版心，明确关闭自动网格
                            assignIfChanged(pageSetup, 'LayoutMode', ENUM.layoutDefault)
                            const format = section.Range.ParagraphFormat
                            try { assignIfChanged(format, 'SnapToGrid', false) } catch (e) { }
                            assignIfChanged(format, 'LineSpacingRule', ENUM.lineSpaceExactly)
                            assignIfChanged(format, 'LineSpacing', cfg.lineSpacing, 0.5)
                        }
                    } else {
                        assignIfChanged(pageSetup, 'PageWidth', app.CentimetersToPoints(29.7), 1)
                        assignIfChanged(pageSetup, 'PageHeight', app.CentimetersToPoints(21), 1)
                    }
                }

                applyEmbedFonts(cfg.embedFonts)
            })
        } finally {
            try { app.ScreenUpdating = previous } catch (e) { }
        }
    }

    function showDialog(path, title, width, height, options) {
        const opts = options || {}
        const ratio = Number(global.devicePixelRatio)
        const dpr = ratio > 1 ? ratio : 1
        let w = Math.max(1, Math.round(width * dpr))
        let h = Math.max(1, Math.round(height * dpr))
        try {
            const screen = global.screen
            const availW = screen && Number(screen.availWidth)
            const availH = screen && Number(screen.availHeight)
            if (availW > 320) w = Math.min(w, Math.round(availW * 0.95))
            if (availH > 240) h = Math.min(h, Math.round(availH * 0.95))
        } catch (e) { }
        let baseCaption = ''
        let captured = false
        try {
            baseCaption = getApp().Caption
            captured = true
        } catch (e) { }
        try {
            getApp().ShowDialog(getUrlPath() + path, title, w, h,
                opts.modal !== false, opts.hasCaption !== false)
        } finally {
            // 弹窗内调用 notify 时计时器会随窗口销毁，返回后统一恢复标题
            if (captured && opts.modal !== false) {
                if (notifyTimer !== null) {
                    try { clearTimeout(notifyTimer) } catch (e) { }
                    notifyTimer = null
                }
                const base = notifyBaseCaption !== null ? notifyBaseCaption : baseCaption
                notifyBaseCaption = null
                try { getApp().Caption = base } catch (e) { }
            }
        }
    }

    const PERF_LOG_LINES = 200
    const PERF_LOG_BYTES = 64 * 1024

    function perfLog(name, ms, extra) {
        const line = new Date().toISOString() + ' ' + name + ' ' + ms + 'ms' +
            (extra ? ' ' + extra : '')
        try { console.log('[GW Perf] ' + line) } catch (e) { }
        try {
            const fs = getApp().FileSystem
            const path = joinPath(fs.tmpdir(), 'gw-perf.log')
            let old = ''
            try {
                old = (typeof fs.readFileString === 'function'
                    ? fs.readFileString(path)
                    : fs.readAsBinaryString(path)) || ''
            } catch (e) { }
            let lines = (old + '\r\n' + line).split(/\r?\n/).filter(function (item) {
                return !!item
            })
            if (lines.length > PERF_LOG_LINES) lines = lines.slice(-PERF_LOG_LINES)
            let content = lines.join('\r\n') + '\r\n'
            while (content.length > PERF_LOG_BYTES && lines.length > 1) {
                lines.shift()
                content = lines.join('\r\n') + '\r\n'
            }
            if (typeof fs.writeFileString === 'function') fs.writeFileString(path, content)
            else fs.writeAsBinaryString(path, content)
        } catch (e) { }
    }

    function cleanupTempFiles(maxAgeMs) {
        const fs = getApp().FileSystem
        if (!fs || typeof fs.readdirSync !== 'function' || typeof fs.tmpdir !== 'function') return 0
        let dir = ''
        try { dir = fs.tmpdir() } catch (e) { return 0 }
        if (!dir) return 0

        let names = []
        try { names = fs.readdirSync(dir) || [] } catch (e) { return 0 }
        const now = Date.now()
        let removed = 0

        names.forEach(function (name) {
            const isTemp = /^(gw-pdf-|gw-image-|gw-export-).+\.(pdf|png|jpg)$/i.test(name)
            if (!isTemp && name !== 'gw-perf.log') return
            const path = joinPath(dir, name)
            try {
                if (maxAgeMs && typeof fs.stat === 'function') {
                    const stat = fs.stat(path)
                    if (stat && stat.mtimeMs && now - stat.mtimeMs < maxAgeMs) return
                }
                fs.Remove(path)
                removed++
            } catch (e) { }
        })
        return removed
    }

    let installedFonts = null
    let installedFontsRev = ''
    const FONT_CACHE_KEY = 'gwInstalledFonts:v1'
    const FONT_CACHE_TTL = 24 * 60 * 60 * 1000

    function settingsRevision() {
        try {
            return typeof GwSettings !== 'undefined' && typeof GwSettings.revision === 'function'
                ? GwSettings.revision()
                : ''
        } catch (e) {
            return ''
        }
    }

    function readFontCache(rev) {
        const storage = global.wps && global.wps.PluginStorage
        if (!storage) return null
        try {
            const raw = storage.getItem(FONT_CACHE_KEY)
            if (!raw) return null
            const data = JSON.parse(raw)
            if (!data || !Array.isArray(data.names) || !data.names.length) return null
            if (data.rev !== rev) return null
            if (!data.time || Date.now() - data.time > FONT_CACHE_TTL) return null
            return data.names
        } catch (e) {
            return null
        }
    }

    function writeFontCache(rev, names) {
        const storage = global.wps && global.wps.PluginStorage
        if (!storage) return
        try {
            storage.setItem(FONT_CACHE_KEY, JSON.stringify({
                rev: rev,
                time: Date.now(),
                names: names
            }))
        } catch (e) { }
    }

    function getInstalledFonts(force) {
        const rev = settingsRevision()
        if (!force && installedFonts && rev === installedFontsRev) return installedFonts
        if (!force) {
            const cached = readFontCache(rev)
            if (cached) {
                installedFonts = cached
                installedFontsRev = rev
                return cached
            }
        }
        const fallback = []
        try {
            const fontNames = getApp().FontNames
            for (let i = 1; i <= fontNames.Count; i++) fallback.push(String(fontNames.Item(i)))
        } catch (e) {
            console.warn('读取字体列表失败', e)
            return []
        }
        fallback.sort(function (a, b) { return a.localeCompare(b, 'zh-CN') })
        installedFonts = fallback
        installedFontsRev = rev
        writeFontCache(rev, fallback)
        return installedFonts
    }

    function invalidateRibbon() {
        if (api.ribbon && typeof api.ribbon.Invalidate === 'function') {
            try {
                api.ribbon.Invalidate()
                return true
            } catch (e) { }
        }
        return false
    }

    const api = {
        ENUM: ENUM,
        getApp: getApp,
        getSettings: getSettings,
        getDocument: getDocument,
        getSelection: getSelection,
        withUndo: withUndo,
        withBulk: withBulk,
        withUndoAsync: withUndoAsync,
        setFont: setFont,
        setRangeFont: setRangeFont,
        mmToPoints: mmToPoints,
        cmToPoints: cmToPoints,
        joinPath: joinPath,
        getDocumentBaseName: getDocumentBaseName,
        getUrlPath: getUrlPath,
        getDocKey: getDocKey,
        showError: showError,
        notify: notify,
        runTask: runTask,
        flushPendingNotices: flushPendingNotices,
        openUrl: openUrl,
        hasSelection: hasSelection,
        applyBaseFonts: applyBaseFonts,
        applyEmbedFonts: applyEmbedFonts,
        applyPageSetup: applyPageSetup,
        showDialog: showDialog,
        cleanupTempFiles: cleanupTempFiles,
        perfLog: perfLog,
        getInstalledFonts: getInstalledFonts,
        invalidateRibbon: invalidateRibbon
    }

    Object.defineProperty(api, 'FONTS', {
        get: function () { return getSettings().fonts }
    })
    Object.defineProperty(api, 'PAGE', {
        get: function () { return getSettings().page }
    })

    global.GwApi = api
    startPendingPump()
    startDialogHeartbeat()
})(window)
