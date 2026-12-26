(function (global) {
    // 平台能力层：集中处理 Windows / Linux(UOS、麒麟) 差异、能力探测与失败记录。
    // 不依赖具体命令，Node 下可直接加载做单测。
    const STATUS = {
        supported: 'supported',
        degraded: 'degraded',
        unavailable: 'unavailable'
    }

    function app() {
        try { return global.Application || null } catch (e) { return null }
    }

    function detect() {
        const source = []
        try { if (global.navigator && global.navigator.platform) source.push(global.navigator.platform) } catch (e) { }
        try { if (global.navigator && global.navigator.userAgent) source.push(global.navigator.userAgent) } catch (e) { }
        try { if (typeof global.process !== 'undefined' && global.process && global.process.platform) source.push(global.process.platform) } catch (e) { }
        try {
            const appObj = app()
            if (appObj && typeof appObj.OperatingSystem === 'number') source.push('os:' + appObj.OperatingSystem)
        } catch (e) { }
        const text = source.join(' ').toLowerCase()
        let os = 'unknown'
        // WPS 的 OperatingSystem 枚举：1=Windows(含 32/64 位), 2=Mac, 3=Linux
        if (/:3\b/.test(text) || /\blinux\b/.test(text) || /\buos\b|\bky?lin\b|\bdeepin\b/.test(text)) os = 'linux'
        else if (/:2\b/.test(text) || /\bmac\b|darwin/.test(text)) os = 'mac'
        else if (/:1\b/.test(text) || /\bwin/.test(text)) os = 'windows'
        return {
            os: os,
            linux: os === 'linux',
            windows: os === 'windows',
            mac: os === 'mac',
            raw: text
        }
    }

    function normalizePath(path) {
        const value = String(path == null ? '' : path)
        if (!value) return ''
        const isWindows = detect().windows
        if (isWindows) return value.replace(/\//g, '\\').toLowerCase()
        // Linux 区分大小写，只统一分隔符并去掉重复斜杠（保留 UNC 风格的双斜杠开头）
        const unc = value.indexOf('//') === 0
        const body = value.replace(/\\/g, '/').replace(/\/+/g, '/')
        return unc ? '/' + body : body
    }

    function openUrl(url) {
        const target = String(url || '')
        if (!/^https?:\/\//i.test(target)) return { ok: false, reason: 'invalid-url' }
        let appObj = null
        try { appObj = app() } catch (e) { appObj = null }
        if (appObj && appObj.OAAssist && typeof appObj.OAAssist.ShellExecute === 'function') {
            try {
                appObj.OAAssist.ShellExecute(target)
                return { ok: true, method: 'oa' }
            } catch (e) {
                recordFailure('link', 'ShellExecute 失败：' + ((e && e.message) || e))
            }
        }
        if (typeof global.open === 'function') {
            try {
                const opened = global.open(target)
                return { ok: true, method: 'window', window: opened || null }
            } catch (e) {
                recordFailure('link', 'window.open 失败：' + ((e && e.message) || e))
            }
        }
        return { ok: false, reason: 'open-unavailable' }
    }

    function copyText(text) {
        const value = String(text || '')
        if (!value) return false
        try {
            if (global.navigator && global.navigator.clipboard &&
                typeof global.navigator.clipboard.writeText === 'function') {
                global.navigator.clipboard.writeText(value)
                return true
            }
        } catch (e) { }
        try {
            if (typeof global.document !== 'undefined' && global.document && global.document.body) {
                const area = global.document.createElement('textarea')
                area.value = value
                area.setAttribute('readonly', 'readonly')
                area.style.position = 'fixed'
                area.style.opacity = '0'
                global.document.body.appendChild(area)
                area.select()
                const ok = typeof global.document.execCommand === 'function'
                    ? global.document.execCommand('copy') : false
                global.document.body.removeChild(area)
                if (ok) return true
            }
        } catch (e) { }
        return false
    }

    function fileSystem() {
        const appObj = app()
        if (!appObj) return null
        try { return appObj.FileSystem || null } catch (e) { return null }
    }

    function documentBackend() {
        let doc = null
        try { doc = app() && app().ActiveDocument } catch (e) { doc = null }
        if (!doc) return { backend: 'none', reason: '未打开文档' }
        let xmlSize = 0
        try {
            const raw = doc.Content && doc.Content.WordOpenXML
            xmlSize = typeof raw === 'string' ? raw.length : 0
        } catch (e) { xmlSize = 0 }
        if (!xmlSize) return { backend: 'com', reason: 'WordOpenXML 不可用' }
        // 阈值针对 document.xml 字符串长度，不是 docx 包大小
        if (xmlSize > 20 * 1024 * 1024) return { backend: 'com', reason: 'WordOpenXML 超过 20MB', xmlSize: xmlSize }
        return { backend: 'xml', xmlSize: xmlSize }
    }

    function listFonts() {
        try {
            const names = app().FontNames
            return names && Number(names.Count) ? Number(names.Count) : 0
        } catch (e) {
            return 0
        }
    }

    function item(key, label, status, detail) {
        return { key: key, label: label, status: status, detail: detail || '' }
    }

    function capabilities() {
        const appObj = app()
        const doc = (function () {
            try { return appObj && appObj.ActiveDocument } catch (e) { return null }
        })()
        const list = []

        list.push(item('platform', '操作系统', detect().os === 'unknown' ? STATUS.degraded : STATUS.supported, detect().os))

        let xmlOk = false
        let xmlDetail = ''
        try {
            const raw = doc && doc.Content && doc.Content.WordOpenXML
            xmlOk = typeof raw === 'string' && raw.length > 0
            xmlDetail = xmlOk ? '文档 XML 读取正常' : '未打开文档或接口不可用'
        } catch (e) {
            xmlDetail = '读取失败：' + ((e && e.message) || e)
        }
        list.push(item('wordOpenXML', 'XML 快路径', xmlOk ? STATUS.supported : STATUS.degraded, xmlDetail))

        let paraCount = 0
        try { paraCount = Number(doc && doc.Paragraphs && doc.Paragraphs.Count) || 0 } catch (e) { paraCount = 0 }
        list.push(item('paragraphs', '段落计数', doc ? (paraCount > 0 ? STATUS.supported : STATUS.degraded) : STATUS.unavailable,
            doc ? ('段落 ' + paraCount + ' 个') : '未打开文档'))

        const fs = fileSystem()
        const fsMethods = ['readFileString', 'writeFileString', 'readAsBinaryString', 'writeAsBinaryString']
            .filter(function (name) { return fs && typeof fs[name] === 'function' })
        list.push(item('fileSystem', '文件读写', fs ? (fsMethods.length ? STATUS.supported : STATUS.degraded) : STATUS.unavailable,
            fs ? (fsMethods.length ? '可用方法：' + fsMethods.join('、') : '仅基础方法') : 'FileSystem 不可用'))

        let undoOk = false
        try { undoOk = !!(appObj && (appObj.UndoRecord || (doc && typeof doc.Undo === 'function'))) } catch (e) { undoOk = false }
        list.push(item('undo', '撤销', undoOk ? STATUS.supported : STATUS.degraded, undoOk ? '' : 'UndoRecord 不可用，批量操作撤销由文档撤销兜底'))

        let taskPaneOk = false
        try { taskPaneOk = !!(global.wps && typeof global.wps.CreateTaskPane === 'function') } catch (e) { taskPaneOk = false }
        list.push(item('taskPane', '任务窗格', taskPaneOk ? STATUS.supported : STATUS.degraded,
            taskPaneOk ? '' : 'CreateTaskPane 不可用，回退非模态对话框'))

        let dialogOk = false
        try { dialogOk = !!(appObj && typeof appObj.ShowDialog === 'function') } catch (e) { dialogOk = false }
        list.push(item('dialog', '对话框', dialogOk ? STATUS.supported : STATUS.unavailable, dialogOk ? '' : 'ShowDialog 不可用'))

        let exportDetail = ''
        let exportOk = false
        try {
            exportOk = !!(doc && typeof doc.ExportAsFixedFormat === 'function')
            exportDetail = exportOk ? '' : '文档导出接口不可用'
        } catch (e) {
            exportDetail = '探测失败：' + ((e && e.message) || e)
        }
        list.push(item('export', '导出', exportOk ? STATUS.supported : STATUS.degraded, exportDetail))

        const fontCount = listFonts()
        list.push(item('fonts', '字体列表', fontCount > 0 ? STATUS.supported : STATUS.degraded,
            fontCount > 0 ? ('已安装 ' + fontCount + ' 个字体') : 'FontNames 不可用'))

        let linkStatus = STATUS.unavailable
        let linkDetail = '无可用打开方式'
        try {
            if (appObj && appObj.OAAssist && typeof appObj.OAAssist.ShellExecute === 'function') {
                linkStatus = STATUS.supported
                linkDetail = 'OAAssist.ShellExecute'
            } else if (typeof global.open === 'function') {
                linkStatus = STATUS.degraded
                linkDetail = 'window.open（可能受宿主限制）'
            } else if (global.navigator && global.navigator.clipboard) {
                linkStatus = STATUS.degraded
                linkDetail = '仅支持复制链接'
            }
        } catch (e) {
            linkDetail = (e && e.message) || String(e)
        }
        list.push(item('links', '外部链接', linkStatus, linkDetail))

        return list
    }

    let wpsVersion = ''
    function version() {
        if (wpsVersion) return wpsVersion
        try {
            const appObj = app()
            if (appObj) {
                if (appObj.Version) wpsVersion = String(appObj.Version)
                else if (appObj.Build) wpsVersion = String(appObj.Build)
            }
        } catch (e) { }
        return wpsVersion
    }

    // 失败记录：XML 回退、COM 异常、汇编与设置写入失败都留一条，供诊断页查看
    const failures = []
    const FAILURE_LIMIT = 40

    function recordFailure(scope, reason) {
        const text = String(reason == null ? '' : reason)
        if (!text) return
        failures.push({
            time: new Date().toISOString(),
            scope: String(scope || 'general'),
            reason: text.length > 400 ? text.slice(0, 399) + '…' : text
        })
        if (failures.length > FAILURE_LIMIT) failures.shift()
    }

    function getFailures() {
        return failures.slice()
    }

    function clearFailures() {
        failures.length = 0
    }

    function diagnostics() {
        const support = detect()
        return {
            os: support.os,
            platform: support,
            wpsVersion: version(),
            backend: documentBackend(),
            capabilities: capabilities(),
            failures: getFailures()
        }
    }

    global.GwPlatform = {
        STATUS: STATUS,
        detect: detect,
        capabilities: capabilities,
        version: version,
        normalizePath: normalizePath,
        openUrl: openUrl,
        copyText: copyText,
        fileSystem: fileSystem,
        documentBackend: documentBackend,
        recordFailure: recordFailure,
        getFailures: getFailures,
        clearFailures: clearFailures,
        diagnostics: diagnostics
    }
})(window)