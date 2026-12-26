(function (global) {
    const ENUM = {
        alignLeft: 0,
        alignCenter: 1,
        alignRight: 2,
        alignJustify: 3,
        alignDistribute: 4,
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
        selectionNone: 0,
        selectionInsertionPoint: 1,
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

    async function withBulkAsync(name, action) {
        const app = getApp()
        let previous = true
        try { previous = app.ScreenUpdating } catch (e) { }
        try { app.ScreenUpdating = false } catch (e) { }
        try {
            return await withUndoAsync(name, action)
        } finally {
            try { app.ScreenUpdating = previous } catch (e) { }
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

    function docKeyOf(doc) {
        try {
            const target = doc || getDocument()
            const full = target.FullName || target.Name || ''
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

    function getDocKey() {
        return docKeyOf(null)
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
            return false
        }
        try { app.ScreenRefresh() } catch (e) { }
        if (typeof setTimeout !== 'function') return true
        notifyTimer = setTimeout(function () {
            notifyTimer = null
            const base = notifyBaseCaption
            notifyBaseCaption = null
            try { app.Caption = base } catch (e) { }
        }, typeof duration === 'number' ? duration : 2200)
        if (notifyTimer && typeof notifyTimer.unref === 'function') notifyTimer.unref()
        return true
    }

    // 亚秒级操作同样只在标题栏提示，不打开任何窗口
    function notifyQuick(message, duration) {
        notify(message, duration)
    }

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

    // 操作反馈统一走标题栏，不再弹提示窗打断用户
    function notify(message, duration) {
        if (!message) return
        const ms = typeof duration === 'number' ? duration : 2200
        if (!global.GW_MAIN_PAGE) {
            // 对话框页面优先直接调用宿主，失败时写入待处理提示由宿主补发
            if (callHostNotify(message, ms)) return
            const storage = global.wps && global.wps.PluginStorage
            if (writePendingNotice(storage, getDocKey(), message, ms)) return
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
        let openTimer = null
        let lastDone = 0
        let lastTotal = Number(opts.total) || 0
        let lastText = opts.text || '正在处理…'

        function clearOpenTimer() {
            if (openTimer === null) return
            try { clearTimeout(openTimer) } catch (e) { }
            openTimer = null
        }

        function cleanup() {
            clearOpenTimer()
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
                    title, 460, 200, { modal: opts.modal !== false, hasCaption: true })
            } catch (e) {
                opened = false
            }
        }

        function update(done, total, text) {
            if (typeof done === 'number') lastDone = done
            if (typeof total === 'number') lastTotal = total
            if (text) lastText = text
            write('running')
            if (!opened && Number(opts.delay) === 0) open()
        }

        function isCancelled() {
            if (opts.cancelable === false) return false
            try { return storage.getItem(cancelKey) === '1' } catch (e) { return false }
        }

        if (opts.delay === 0) update(0, lastTotal, lastText)
        else if (!opened && typeof setTimeout === 'function') {
            // 延迟开窗放到独立定时器，避免在 WPS 同步操作/撤销记录中途调用 ShowDialog
            const delay = typeof opts.delay === 'number' ? opts.delay : 350
            if (delay > 0) {
                openTimer = setTimeout(function () {
                    openTimer = null
                    if (!opened) open()
                }, delay)
                if (openTimer && typeof openTimer.unref === 'function') openTimer.unref()
            }
        }

        try {
            // 让进度窗先完成首帧绘制，再开始同步/半同步的文档操作
            if (opened) {
                const warmup = typeof opts.warmup === 'number' ? opts.warmup : 100
                await new Promise(function (resolve) { setTimeout(resolve, warmup) })
            }
            const workStarted = Date.now()
            const result = await work({ update: update, isCancelled: isCancelled })
            clearOpenTimer()
            const workMs = Date.now() - workStarted
            // 已产出结果说明工作完成，取消只对未完成的工作生效；
            // undefined / null / 空对象视为没产出业务结果，仍按取消处理。
            const finished = result !== undefined && result !== null &&
                (typeof result !== 'object' || Object.keys(result).length > 0)
            if (!finished && isCancelled()) {
                write('cancelled', { cancelText: opts.cancelText || '' })
                if (!opened) open()
                setTimeout(cleanup, 3000)
                return null
            }
            lastDone = lastTotal || lastDone
            const totalMs = Date.now() - started
            if (totalMs >= 200) {
                perfLog('任务', totalMs,
                    'name=' + title + ' work=' + workMs + ' wait=' + (totalMs - workMs))
            }
            // describe 让调用方把业务结果映射成进度窗的终态（跳过/中止等），默认“完成”
            let view = {}
            if (typeof opts.describe === 'function') {
                try { view = opts.describe(result) || {} } catch (e) { view = {} }
            }
            write(view.state || 'done', {
                done: view.done === undefined ? lastDone : view.done,
                total: lastTotal,
                summary: view.summary === undefined
                    ? ((result && result.summary) || opts.summary || '')
                    : view.summary,
                doneText: view.doneText || opts.doneText || '完成',
                text: view.text || lastText,
                cancelText: view.cancelText || opts.cancelText || '',
                details: view.details === undefined ? ((result && result.details) || null) : view.details,
                warning: view.warning === undefined ? ((result && result.warning) || '') : view.warning
            })
            if (opened) setTimeout(cleanup, 10000)
            else cleanup()
            return result
        } catch (e) {
            clearOpenTimer()
            lastText = (e && e.message) || String(e)
            write('error')
            if (!opened) open()
            else setTimeout(cleanup, 60000)
            return null
        }
    }

    function dialogWindowActive(docKey) {
        const storage = global.wps && global.wps.PluginStorage
        if (!storage) return false
        try {
            const last = Number(storage.getItem(dialogActiveKey(docKey || getDocKey())) || 0)
            return !!last && Date.now() - last < 1200
        } catch (e) {
            return false
        }
    }

    function flushPendingNotices() {
        if (!global.GW_MAIN_PAGE) return false
        const storage = global.wps && global.wps.PluginStorage
        if (!storage) return false
        const docKey = getDocKey()
        if (dialogWindowActive(docKey)) return false
        const key = pendingNoticeKey(docKey)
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
        if (global.GW_MAIN_PAGE || global.GW_TASKPANE || typeof setInterval !== 'function') return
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

    // 链接打开失败时降级为复制链接，避免 UOS 等缺少 ShellExecute 的环境无任何反馈
    function copyUrlText(text) {
        if (global.GwPlatform && typeof global.GwPlatform.copyText === 'function') {
            return global.GwPlatform.copyText(text)
        }
        try {
            if (global.navigator && global.navigator.clipboard &&
                typeof global.navigator.clipboard.writeText === 'function') {
                global.navigator.clipboard.writeText(text)
                return true
            }
        } catch (e) { }
        return false
    }

    function openUrl(url) {
        const target = String(url || '')
        if (!/^https?:\/\//i.test(target)) {
            try { console.warn('拒绝打开非 http(s) 链接：' + target) } catch (e) { }
            return false
        }
        let opened = false
        if (global.GwPlatform && typeof global.GwPlatform.openUrl === 'function') {
            const result = global.GwPlatform.openUrl(target)
            opened = !!(result && result.ok)
        } else {
            try {
                getApp().OAAssist.ShellExecute(target)
                opened = true
            } catch (e) {
                try {
                    global.open(target)
                    opened = true
                } catch (err) { }
            }
        }
        if (opened) return true
        if (global.GwPlatform && typeof global.GwPlatform.recordFailure === 'function') {
            global.GwPlatform.recordFailure('link', '无法打开链接：' + target)
        }
        if (copyUrlText(target)) {
            notify('无法直接打开浏览器，链接已复制：' + target, 4000)
            return true
        }
        notify('无法打开浏览器，请手动访问：' + target, 4000)
        return false
    }

    function hasSelection(target) {
        let selection = target
        if (!selection) selection = getSelection()
        if (!selection) return false
        if (typeof selection.Type === 'number') {
            // 0=无选区，1=插入点；文本、单元格、行列、块等其余类型都算选区
            return selection.Type !== ENUM.selectionNone &&
                selection.Type !== ENUM.selectionInsertionPoint
        }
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
        const opts = options || {}
        const overrides = {}
        Object.keys(opts).forEach(function (key) {
            // undo 等调用控制项不能混入页面配置
            if (key !== 'undo') overrides[key] = opts[key]
        })
        const cfg = Object.assign({}, settings.page, overrides)
        const managedUndo = opts.undo === false
        let previous = true
        try { previous = app.ScreenUpdating } catch (e) { }
        try { app.ScreenUpdating = false } catch (e) { }

        try {
            const work = function () {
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
            }
            if (managedUndo) work()
            else withUndo('公文页面设置', work)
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
        let app = null
        let restoreScreen = false
        try {
            app = getApp()
            if (app.ScreenUpdating === false) {
                app.ScreenUpdating = true
                restoreScreen = true
            }
        } catch (e) { app = null }
        try {
            (app || getApp()).ShowDialog(getUrlPath() + path, title, w, h,
                opts.modal !== false, opts.hasCaption !== false)
        } finally {
            if (restoreScreen) {
                try { app.ScreenUpdating = false } catch (e) { }
            }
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

    const PERF_LOG_KEEP_DAYS = 7
    const PERF_LOG_BUFFER_LINES = 200
    const PERF_LOG_MAX_BYTES = 2 * 1024 * 1024
    const PERF_LOG_BUFFER_KEY = 'gwPerfLogBuffer'
    const perfBuffer = []
    let perfLogDir = ''
    let perfLogFile = ''
    let perfLogDay = ''
    let usageLogFile = ''
    let usageLogDay = ''
    let usageLogError = ''
    let perfLogError = ''
    let perfLogPruned = ''
    // 日志文件大小缓存：避免每次点击都 stat 一遍，只在本窗口首次写入时读一次
    const logSizeCache = {}

    function pad2(value) {
        return value < 10 ? '0' + value : String(value)
    }

    function localDayKey(date) {
        return date.getFullYear() + '-' + pad2(date.getMonth() + 1) + '-' + pad2(date.getDate())
    }

    function readLogText(fs, path) {
        try {
            if (typeof fs.readFileString === 'function') return fs.readFileString(path) || ''
        } catch (e) { }
        try {
            if (typeof fs.readAsBinaryString === 'function') return fs.readAsBinaryString(path) || ''
        } catch (e) { }
        try {
            if (typeof fs.ReadFile === 'function') return fs.ReadFile(path) || ''
        } catch (e) { }
        return ''
    }

    function ensureLogDir(fs) {
        if (perfLogDir) return perfLogDir
        const base = fs.tmpdir()
        if (!base) return ''
        const dir = joinPath(base, 'gw-addon-logs')
        perfLogDir = dir
        try {
            if (typeof fs.Exists === 'function' && fs.Exists(dir)) return dir
        } catch (e) { }
        const names = ['Mkdir', 'mkdirSync', 'CreateFolder', 'CreateDirectory']
        for (let i = 0; i < names.length; i++) {
            const fn = fs[names[i]]
            if (typeof fn !== 'function') continue
            try {
                fn.call(fs, dir)
                return dir
            } catch (e) { }
        }
        return dir
    }

    function appendLogText(fs, path, text) {
        const appenders = ['AppendFile', 'appendFile', 'appendFileSync']
        for (let i = 0; i < appenders.length; i++) {
            const fn = fs[appenders[i]]
            if (typeof fn !== 'function') continue
            try {
                if (fn.call(fs, path, text) !== false) return true
            } catch (e) { }
        }
        const old = readLogText(fs, path)
        const content = old + text
        const writers = ['writeFileString', 'WriteFile', 'writeAsBinaryString']
        for (let i = 0; i < writers.length; i++) {
            const fn = fs[writers[i]]
            if (typeof fn !== 'function') continue
            try {
                if (fn.call(fs, path, content) !== false) return true
            } catch (e) { }
        }
        return false
    }

    function logFileSize(fs, path) {
        if (Object.prototype.hasOwnProperty.call(logSizeCache, path)) return logSizeCache[path]
        let size = 0
        try {
            const stat = fs.stat(path)
            size = Number(stat && stat.size) || 0
        } catch (e) {
            size = 0
        }
        logSizeCache[path] = size
        return size
    }

    function bumpLogSize(path, text) {
        if (!Object.prototype.hasOwnProperty.call(logSizeCache, path)) return
        logSizeCache[path] += String(text || '').length
    }

    function chooseLogFile(fs, day, prefix) {
        const base = (prefix || 'perf') + '-' + day
        let index = 1
        let file = joinPath(perfLogDir, base + '.log')
        while (logFileSize(fs, file) >= PERF_LOG_MAX_BYTES && index < 50) {
            index++
            file = joinPath(perfLogDir, base + '-' + index + '.log')
        }
        return file
    }

    function pruneLogs(fs, day) {
        if (perfLogPruned === day) return
        perfLogPruned = day
        let names = []
        try { names = fs.readdirSync(perfLogDir) || [] } catch (e) { return }
        const cutoff = new Date()
        cutoff.setDate(cutoff.getDate() - PERF_LOG_KEEP_DAYS)
        const cutoffKey = localDayKey(cutoff)
        names.forEach(function (name) {
            const match = /^(?:perf|usage)-(\d{4}-\d{2}-\d{2})(?:-\d+)?\.log$/.exec(name)
            if (!match || match[1] >= cutoffKey) return
            try { fs.Remove(joinPath(perfLogDir, name)) } catch (e) { }
        })
    }

    function rememberPerfLine(line) {
        perfBuffer.push(line)
        if (perfBuffer.length > PERF_LOG_BUFFER_LINES) perfBuffer.shift()
        try {
            const storage = global.wps && global.wps.PluginStorage
            if (storage) storage.setItem(PERF_LOG_BUFFER_KEY, perfBuffer.join('\r\n'))
        } catch (e) { }
    }

    function perfLog(name, ms, extra) {
        const line = new Date().toISOString() + ' ' + name + ' ' + ms + 'ms' +
            (extra ? ' ' + extra : '')
        try { console.log('[GW Perf] ' + line) } catch (e) { }
        try {
            if (global.GwPlatform && typeof global.GwPlatform.recordFailure === 'function' &&
                /回退|失败|取消/.test(String(name || ''))) {
                global.GwPlatform.recordFailure('xml', String(name) + (extra ? ' ' + extra : ''))
            }
        } catch (e) { }
        rememberPerfLine(line)
        try {
            const fs = getApp().FileSystem
            const day = localDayKey(new Date())
            const dir = ensureLogDir(fs)
            if (!dir) throw new Error('日志目录不可用')
            if (perfLogDay !== day) {
                perfLogDay = day
                pruneLogs(fs, day)
            }
            const file = chooseLogFile(fs, day)
            perfLogFile = file
            if (!appendLogText(fs, file, line + '\r\n')) throw new Error('写入失败')
            bumpLogSize(file, line + '\r\n')
            perfLogError = ''
        } catch (e) {
            perfLogError = (e && e.message) ? e.message : String(e)
            try { console.warn('[GW Perf] 日志写入失败：' + perfLogError) } catch (err) { }
        }
    }

    // 全量点击埋点：每次功能区命令都记一行 JSON，用于统计真实入口分布（P3 前置）。
    // 与 perfLog 分开存 usage-<日期>.log，便于直接汇总，不混进慢操作日志。
    function usageLog(action, ms, status, extra) {
        const record = {
            t: new Date().toISOString(),
            id: String(action || ''),
            ms: Number(ms) || 0,
            s: String(status || 'ok')
        }
        if (extra) record.x = String(extra)
        const line = JSON.stringify(record)
        try { console.log('[GW Usage] ' + line) } catch (e) { }
        try {
            const fs = getApp().FileSystem
            const day = localDayKey(new Date())
            const dir = ensureLogDir(fs)
            if (!dir) throw new Error('日志目录不可用')
            if (usageLogDay !== day) {
                usageLogDay = day
                pruneLogs(fs, day)
            }
            const file = chooseLogFile(fs, day, 'usage')
            usageLogFile = file
            if (!appendLogText(fs, file, line + '\r\n')) throw new Error('写入失败')
            bumpLogSize(file, line + '\r\n')
            usageLogError = ''
        } catch (e) {
            usageLogError = (e && e.message) ? e.message : String(e)
            try { console.warn('[GW Usage] 日志写入失败：' + usageLogError) } catch (err) { }
        }
    }

    function getUsageLogStatus() {
        return { dir: perfLogDir, file: usageLogFile, error: usageLogError }
    }

    function getPerfLogStatus() {
        return {
            dir: perfLogDir,
            file: perfLogFile,
            error: perfLogError,
            lines: perfBuffer.slice()
        }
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
            if (!isTemp) return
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

    let fontCache = null
    const FONT_CACHE_KEY = 'gwInstalledFonts:v2'
    const FONT_CACHE_TTL = 7 * 24 * 60 * 60 * 1000

    // 字体列表靠 FontNames 逐项枚举，一次要 8～12 秒，不能随设置保存（revision 变化）重来。
    // 文件名指纹只用于提前失效；同名替换、私有字体及无法读取目录时仍受最长有效期约束。
    function fontDirSignature() {
        try {
            const fs = getApp().FileSystem
            if (!fs || typeof fs.readdirSync !== 'function') return ''
            const dirs = []
            const onWindows = !global.GwPlatform || typeof global.GwPlatform.detect !== 'function' ||
                global.GwPlatform.detect().windows !== false
            if (onWindows) {
                dirs.push('C:\\Windows\\Fonts')
                if (typeof fs.tmpdir === 'function') {
                    const tmp = String(fs.tmpdir() || '').replace(/\//g, '\\').replace(/\\+$/, '')
                    if (/\\Temp$/i.test(tmp)) dirs.push(tmp.replace(/\\Temp$/i, '\\Microsoft\\Windows\\Fonts'))
                }
            }
            let text = ''
            for (let d = 0; d < dirs.length; d++) {
                try {
                    const names = fs.readdirSync(dirs[d]) || []
                    if (!names.length) continue
                    text += dirs[d] + '|' + names.length + '|' + Array.prototype.slice.call(names).map(String).sort().join(',')
                } catch (e) { }
            }
            if (!text) return ''
            let hash = 0
            for (let i = 0; i < text.length; i++) hash = (hash * 31 + text.charCodeAt(i)) | 0
            return String(hash)
        } catch (e) {
            return ''
        }
    }

    // 缓存放 localStorage：WPS 的 PluginStorage 不跟会话走（退出即丢），localStorage 才能跨会话留住
    function fontCacheStore() {
        try { return global.localStorage || null } catch (e) { return null }
    }

    function fontCacheSignature() {
        let version = ''
        try { version = String(getApp().Version || '') } catch (e) { }
        return version + ':' + fontDirSignature()
    }

    function validFontCache(data, sig) {
        return data && data.sig === sig && Array.isArray(data.names) && data.names.length &&
            data.names.every(function (name) { return typeof name === 'string' && name.trim() }) &&
            Number.isFinite(data.time) && data.time <= Date.now() && Date.now() - data.time < FONT_CACHE_TTL
    }

    function readFontCache(sig) {
        // 设置窗口手动刷新后，主机页及已打开的侧栏也应使用新列表。
        const store = fontCacheStore()
        if (store) {
            try {
                const data = JSON.parse(store.getItem(FONT_CACHE_KEY))
                if (validFontCache(data, sig) && (!validFontCache(fontCache, sig) || data.time >= fontCache.time)) {
                    fontCache = data
                }
            } catch (e) { }
        }
        return validFontCache(fontCache, sig) ? fontCache.names : null
    }

    function writeFontCache(sig, names) {
        fontCache = { sig: sig, time: Date.now(), names: names }
        const store = fontCacheStore()
        if (!store) return
        try {
            store.setItem(FONT_CACHE_KEY, JSON.stringify(fontCache))
        } catch (e) { }
    }

    function getInstalledFonts(force) {
        const sig = fontCacheSignature()
        if (!force) {
            const cached = readFontCache(sig)
            if (cached) return cached
        }
        const fallback = []
        try {
            const fontNames = getApp().FontNames
            const count = Number(fontNames.Count)
            for (let i = 1; i <= count; i++) {
                const name = String(fontNames.Item(i) || '').trim()
                if (name) fallback.push(name)
            }
        } catch (e) {
            console.warn('读取字体列表失败', e)
            return []
        }
        fallback.sort(function (a, b) { return a.localeCompare(b, 'zh-CN') })
        if (!fallback.length) return []
        writeFontCache(sig, fallback)
        return fallback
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
        withBulkAsync: withBulkAsync,
        setFont: setFont,
        setRangeFont: setRangeFont,
        mmToPoints: mmToPoints,
        cmToPoints: cmToPoints,
        joinPath: joinPath,
        getDocumentBaseName: getDocumentBaseName,
        getUrlPath: getUrlPath,
        getDocKey: getDocKey,
        docKeyOf: docKeyOf,
        showError: showError,
        notify: notify,
        notifyQuick: notifyQuick,
        runTask: runTask,
        flushPendingNotices: flushPendingNotices,
        openUrl: openUrl,
        copyText: copyUrlText,
        hasSelection: hasSelection,
        applyBaseFonts: applyBaseFonts,
        applyEmbedFonts: applyEmbedFonts,
        applyPageSetup: applyPageSetup,
        showDialog: showDialog,
        cleanupTempFiles: cleanupTempFiles,
        perfLog: perfLog,
        getPerfLogStatus: getPerfLogStatus,
        usageLog: usageLog,
        getUsageLogStatus: getUsageLogStatus,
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
