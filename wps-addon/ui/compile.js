(function (global) {
    const Compile = global.GwCompile
    const Settings = global.GwSettings
    const $ = function (id) { return document.getElementById(id) }

    const state = {
        mode: 'current',
        busy: false,
        cancelRequested: false,
        reading: false,
        readToken: 0,
        scanToken: 0,
        titles: [],
        suspects: [],
        tocRanges: [],
        hasLegacy: false,
        titleRuleDisabled: false,
        templateName: '',
        files: [],
        listeners: [],
        jobTimer: null,
        changeTimer: null,
        dialogTimer: null,
        docKey: '',
        settingsRev: '',
        hidden: false,
        autoScan: true,
        heavyDoc: false,
        lastScanAt: 0
    }

    const SCAN_DEBOUNCE = 1400
    const MIN_SCAN_INTERVAL = 4000
    const HEAVY_SCAN_MS = 500
    const HEAVY_XML_BYTES = 8 * 1024 * 1024

    function formattingBusy() {
        try {
            if (global.GwRules && typeof global.GwRules.isFormatRunning === 'function' &&
                global.GwRules.isFormatRunning()) return true
        } catch (e) { }
        return false
    }

    function setStatus(text, kind) {
        const node = $('status')
        if (!node) return
        node.textContent = text || ''
        node.className = 'cp-status' + (kind ? ' ' + kind : '')
    }

    function resultStatus(base, result) {
        const bits = [base]
        const total = Number(result && result.total) || 0
        const elapsed = Number(result && result.elapsed) || 0
        if (total > 0) bits.push('共 ' + total + ' 段')
        if (elapsed > 0) {
            const second = elapsed / 1000
            bits.push((second < 0.1 ? '<0.1' : second.toFixed(1)) + ' 秒')
        }
        const warning = result && result.warning ? String(result.warning) : ''
        return {
            text: bits.join(' · ') + (warning ? '；' + warning : ''),
            kind: warning ? 'warn' : 'ok'
        }
    }

    function currentSettings() {
        try { return Settings.get() } catch (e) { return {} }
    }

    function compileSettings() {
        const settings = currentSettings()
        return settings.compile || {}
    }

    function patchCompile(fields) {
        try {
            Settings.patch({ compile: fields })
            state.settingsRev = Settings.revision()
            return true
        } catch (e) {
            setStatus((e && e.message) || '保存设置失败', 'error')
            return false
        }
    }

    function resetSessionFiles() {
        state.files = []
        state.readToken++
        state.reading = false
    }

    function switchMode(mode) {
        if (state.busy) return
        state.mode = mode === 'merge' ? 'merge' : 'current'
        if (state.reading) {
            state.readToken++
            state.reading = false
            state.files = state.files.filter(function (item) { return item.status !== 'reading' })
        }
        setStatus('')
        refreshScan({ keepStatus: true, preserveEnabled: true })
    }

    function titleKey(item) {
        return String(item && item.wpsIndex) + '\u0000' + String(item && item.text)
    }

    function refreshScan(options) {
        const opts = options || {}
        if (state.busy) return
        if (state.hidden && !opts.force) return
        if (opts.scan === false) {
            state.settingsRev = Settings.revision()
            return
        }
        const token = ++state.scanToken
        try {
            const previousEnabled = Object.create(null)
            if (opts.preserveEnabled && Array.isArray(state.titles)) {
                state.titles.forEach(function (item) {
                    previousEnabled[titleKey(item)] = item.enabled !== false
                })
            }
            const result = Compile.scanCurrentTitles()
            if (token !== state.scanToken) return
            state.lastScanAt = Date.now()
            state.titles = (result.titles || []).map(function (item) {
                const next = Object.assign({}, item)
                if (opts.preserveEnabled) {
                    const key = titleKey(next)
                    if (key in previousEnabled) next.enabled = previousEnabled[key]
                }
                return next
            })
            state.suspects = result.suspects || []
            state.tocRanges = result.tocRanges || []
            state.hasLegacy = !!result.hasLegacy
            state.titleRuleDisabled = !!result.titleRuleDisabled
            state.templateName = result.templateName || ''
            state.docKey = global.GwApi.getDocKey()
            state.settingsRev = Settings.revision()
            const heavy = Number(result.scanMs) > HEAVY_SCAN_MS ||
                Number(result.xmlBytes) > HEAVY_XML_BYTES ||
                Number(result.paragraphCount) > 2500
            state.heavyDoc = heavy
            state.autoScan = !heavy
            if (!opts.keepStatus) setStatus('')
            render()
            if (heavy && opts.auto) {
                setStatus('文档较大，已暂停自动刷新，可点标题栏“刷新”。')
            }
        } catch (e) {
            setStatus('读取当前文档标题失败：' + ((e && e.message) || String(e)), 'error')
        }
    }

    function sourceBadge(item) {
        const span = document.createElement('span')
        if (item.legacy) {
            span.className = 'cp-badge cp-badge-legacy'
            span.textContent = '疑似旧版'
        } else if (item.source === 'auto') {
            span.className = 'cp-badge cp-badge-auto'
            span.textContent = '自动识别'
        } else {
            return null
        }
        return span
    }

    function renderTitleList(container, items, options) {
        container.innerHTML = ''
        if (!items || !items.length) {
            const empty = document.createElement('div')
            empty.className = 'cp-empty'
            empty.textContent = options && options.emptyText ? options.emptyText : '没有识别到文件大标题'
            container.appendChild(empty)
            return
        }
        const readOnly = !!(options && options.readOnly)
        items.forEach(function (item, index) {
            const row = document.createElement('div')
            row.className = readOnly ? 'cp-row cp-row-readonly' : 'cp-row'
            const text = document.createElement('span')
            text.className = 'cp-row-text'
            text.textContent = (index + 1) + '. ' + item.text
            const badge = sourceBadge(item)
            if (badge) text.appendChild(badge)
            if (readOnly) {
                row.appendChild(text)
                container.appendChild(row)
                return
            }
            const label = document.createElement('label')
            label.className = 'cp-row-check'
            const checkbox = document.createElement('input')
            checkbox.type = 'checkbox'
            checkbox.checked = item.enabled !== false
            checkbox.disabled = state.busy
            checkbox.addEventListener('change', function () {
                item.enabled = checkbox.checked
                render()
            })
            label.appendChild(checkbox)
            label.appendChild(text)
            row.appendChild(label)
            container.appendChild(row)
        })
    }

    function renderFiles() {
        const container = $('pendingFiles')
        container.innerHTML = ''
        if (!state.files.length) {
            const empty = document.createElement('div')
            empty.className = 'cp-empty'
            empty.textContent = '尚未选择文件'
            container.appendChild(empty)
            return
        }
        state.files.forEach(function (file, index) {
            const row = document.createElement('div')
            row.className = 'cp-row'
            const body = document.createElement('div')
            body.className = 'cp-row-text'
            row.title = file.path || file.name || ''
            const main = document.createElement('div')
            if (file.status === 'reading') main.textContent = (index + 1) + '. 读取标题…'
            else if (file.status === 'error') main.textContent = (index + 1) + '. ' + file.name
            else main.textContent = (index + 1) + '. ' + (file.title || file.name)
            body.appendChild(main)
            const sub = document.createElement('div')
            sub.className = 'cp-row-sub'
            if (file.status === 'error') sub.textContent = file.error || '无法读取标题'
            else if (file.status === 'reading') sub.textContent = file.name
            else if (file.title) sub.textContent = file.name
            if (sub.textContent) body.appendChild(sub)
            row.appendChild(body)
            const remove = document.createElement('button')
            remove.type = 'button'
            remove.className = 'cp-text-btn'
            remove.textContent = '移除'
            remove.disabled = state.busy
            remove.addEventListener('click', function () {
                state.files.splice(index, 1)
                if (state.reading && !state.files.some(function (item) { return item.status === 'reading' })) {
                    state.readToken++
                    state.reading = false
                    setStatus('')
                }
                render()
            })
            row.appendChild(remove)
            container.appendChild(row)
        })
    }

    function renderSuspects() {
        const block = $('suspectBlock')
        const container = $('suspects')
        container.innerHTML = ''
        if (state.mode !== 'current' || !state.suspects.length) {
            block.classList.add('hidden')
            return
        }
        block.classList.remove('hidden')
        $('suspectTitle').textContent = '疑似遗漏 ' + state.suspects.length + ' 处'
        state.suspects.forEach(function (item) {
            const row = document.createElement('div')
            row.className = 'cp-row'
            const text = document.createElement('div')
            text.className = 'cp-row-text'
            text.textContent = '“' + item.text + '”'
            row.appendChild(text)
            const btn = document.createElement('button')
            btn.type = 'button'
            btn.className = 'cp-text-btn'
            btn.textContent = '设为标题'
            btn.disabled = state.busy
            btn.addEventListener('click', function () {
                try {
                    const result = Compile.markParagraphAsTitle(item.wpsIndex, item.text)
                    if (result && result.skipped) {
                        render()
                        return
                    }
                    refreshScan({ preserveEnabled: true })
                    setStatus('已设为文件大标题', 'ok')
                } catch (e) {
                    setStatus((e && e.message) || '设置失败', 'error')
                }
            })
            row.appendChild(btn)
            container.appendChild(row)
        })
    }

    function renderTemplateSelect() {
        const select = $('templateSelect')
        if (!select) return
        let templates = []
        let activeId = ''
        try {
            templates = Settings.getTemplates ? (Settings.getTemplates() || []) : []
            activeId = Settings.getActiveTemplateId ? Settings.getActiveTemplateId() : ''
        } catch (e) {
            templates = []
            activeId = ''
        }
        if (!templates.length) {
            select.innerHTML = ''
            const option = document.createElement('option')
            option.value = ''
            option.textContent = state.templateName || '默认模板'
            select.appendChild(option)
            select.disabled = true
            return
        }
        const signature = templates.map(function (item) { return item.id + ':' + item.name }).join('|')
        if (select.dataset.signature !== signature) {
            select.innerHTML = ''
            templates.forEach(function (item) {
                const option = document.createElement('option')
                option.value = item.id
                option.textContent = item.name
                select.appendChild(option)
            })
            select.dataset.signature = signature
        }
        if (activeId && select.value !== activeId) select.value = activeId
        select.disabled = state.busy
        select.title = templates.length > 1 ? '切换排版模板' : '可在「多模板」中新建模板'
    }

    function chooseTemplate() {
        if (state.busy) {
            render()
            return
        }
        const select = $('templateSelect')
        const id = select ? select.value : ''
        if (!id) return
        try {
            if (!Settings.switchTemplate || !Settings.switchTemplate(id)) {
                setStatus('切换模板失败', 'error')
                render()
                return
            }
            const name = Settings.getActiveTemplateName ? Settings.getActiveTemplateName() : ''
            setStatus(name ? '已切换模板：' + name : '已切换模板', 'ok')
            refreshScan({ keepStatus: true, preserveEnabled: true })
        } catch (e) {
            setStatus('切换模板失败：' + ((e && e.message) || String(e)), 'error')
            render()
        }
    }

    function primaryLabel() {
        return state.mode === 'merge' ? '一键合并并排版' : '一键排版'
    }

    function canSubmit() {
        if (state.busy) return false
        if (state.mode === 'merge') {
            if (!state.files.length || state.reading) return false
            return true
        }
        return state.titles.some(function (item) { return item.enabled !== false })
    }

    function enabledTitles() {
        return state.titles.filter(function (item) { return item.enabled !== false })
    }

    function render() {
        const settings = compileSettings()
        renderTemplateSelect()
        $('mergePanel').classList.toggle('hidden', state.mode !== 'merge')
        $('currentPanel').classList.toggle('hidden', state.mode !== 'current')

        const append = settings.appendToCurrent !== false
        const autoToc = settings.autoToc === true
        $('appendToCurrent').checked = append
        $('appendToCurrent').disabled = state.busy
        $('autoToc').checked = autoToc
        $('autoToc').disabled = state.busy

        $('mergeCurrentBlock').classList.toggle('hidden', !append)
        if (state.mode === 'merge') {
            const boundaries = enabledTitles()
            $('currentCount').textContent = boundaries.length ? '（' + boundaries.length + ' 篇）' : '（0 篇）'
            renderTitleList($('currentTitles'), boundaries, {
                emptyText: '当前文档没有已启用的文件大标题',
                readOnly: true
            })
            renderFiles()
            $('fileCount').textContent = state.files.length ? '（' + state.files.length + ' 个）' : ''
            $('btnChooseFiles').disabled = state.busy
            $('btnClearFiles').disabled = state.busy || !state.files.length
        } else {
            $('legacyNotice').classList.toggle('hidden', !state.hasLegacy)
            $('titleRuleNotice').classList.toggle('hidden', !state.titleRuleDisabled)
            const enabledCount = state.titles.filter(function (item) { return item.enabled !== false }).length
            $('titleCount').textContent = state.titles.length ? '（' + enabledCount + ' / ' + state.titles.length + ' 篇）' : ''
            renderTitleList($('titles'), state.titles, { emptyText: '没有识别到文件大标题，可在正文选中段落后手动设为标题' })
            $('btnMarkSelection').disabled = state.busy
            renderSuspects()
        }

        const refreshBtn = $('btnRefreshTitles')
        if (refreshBtn) {
            refreshBtn.classList.toggle('hidden', !state.heavyDoc)
            refreshBtn.disabled = state.busy
        }

        const primary = $('btnPrimary')
        primary.textContent = state.busy ? (state.mode === 'merge' ? '正在合并排版…' : '正在排版…') : primaryLabel()
        primary.disabled = !canSubmit()
        $('btnCancel').classList.toggle('hidden', !state.busy)
        $('btnCancel').disabled = !state.busy || state.cancelRequested
        if (state.busy && state.cancelRequested) $('btnCancel').textContent = '正在取消…'
        else $('btnCancel').textContent = '取消'
    }

    function cleanPathKey(path) {
        if (Compile.normalizePath) return Compile.normalizePath(path)
        if (window.GwPlatform && typeof window.GwPlatform.normalizePath === 'function') return window.GwPlatform.normalizePath(path)
        return String(path || '').replace(/\\/g, '/').replace(/\/+$/g, '')
    }

    function addFiles(paths) {
        const input = Array.isArray(paths) ? paths : []
        if (!input.length) return
        let duplicates = 0
        input.forEach(function (path) {
            const key = cleanPathKey(path)
            if (state.files.some(function (item) { return cleanPathKey(item.path) === key })) {
                duplicates++
                return
            }
            const parts = String(path).split(/[\\/]/)
            state.files.push({
                path: path,
                name: parts[parts.length - 1] || path,
                title: '',
                error: '',
                status: 'reading'
            })
        })
        if (duplicates) setStatus('已忽略 ' + duplicates + ' 个重复文件')
        else setStatus('')
        render()
        startReading()
    }

    function startReading() {
        const pending = state.files.filter(function (item) { return item.status === 'reading' })
        if (!pending.length) {
            state.reading = false
            render()
            return
        }
        const token = ++state.readToken
        state.reading = true
        render()
        Compile.readFileTitles(pending.map(function (item) { return item.path }), {
            onProgress: function (index, total) {
                if (token !== state.readToken) return
                setStatus('正在读取标题 ' + index + '/' + total + '…')
            },
            shouldCancel: function () { return token !== state.readToken }
        }).then(function (results) {
            if (token !== state.readToken) return
            const map = Object.create(null)
            ;(results || []).forEach(function (item) { map[cleanPathKey(item.path)] = item })
            state.files.forEach(function (file) {
                const result = map[cleanPathKey(file.path)]
                if (!result) return
                if (result.error) {
                    file.status = 'error'
                    file.error = result.error
                } else {
                    file.status = 'ok'
                    file.title = result.text || ''
                }
            })
            state.reading = state.files.some(function (item) { return item.status === 'reading' })
            setStatus('')
            render()
        }).catch(function (e) {
            if (token !== state.readToken) return
            const message = '读取文件标题失败：' + ((e && e.message) || String(e))
            state.files.forEach(function (file) {
                if (file.status !== 'reading') return
                file.status = 'error'
                file.error = message
            })
            state.reading = false
            setStatus(message, 'error')
            render()
        })
    }

    function chooseFiles() {
        if (state.busy) return
        let files = []
        try { files = Compile.pickFiles() || [] } catch (e) {
            setStatus('打开文件选择框失败', 'error')
            return
        }
        addFiles(files)
    }

    function mergeExecute() {
        if (!canSubmit()) return
        const paths = state.files.map(function (item) { return item.path })
        state.busy = true
        state.cancelRequested = false
        setStatus('正在合并文件…')
        render()
        Compile.mergeAndFormat(paths, {
            currentTitles: state.titles.map(function (item) {
                return { wpsIndex: item.wpsIndex, text: item.text, enabled: item.enabled !== false }
            }),
            shouldCancel: function () { return state.cancelRequested },
            onProgress: function (index, total, text) {
                setStatus(text || ('正在处理第 ' + index + ' / ' + total + ' 个文件…'))
            }
        }).then(function (result) {
            state.busy = false
            state.cancelRequested = false
            if (result && (result.cancelled || result.aborted)) {
                const aborted = !!result.aborted
                setStatus(aborted ? '排版已中止：文档内容发生变化' : '已取消，文档已恢复', aborted ? 'error' : '')
                render()
                if (aborted) refreshScan({ keepStatus: true, preserveEnabled: true })
                return
            }
            if (result && result.skipped) {
                setStatus('')
                render()
                return
            }
            const merged = result && result.merged !== undefined ? result.merged : paths.length
            state.files = []
            const done = resultStatus('已合并 ' + merged + ' 个文件', result)
            setStatus(done.text, done.kind)
            render()
            refreshScan({ keepStatus: true })
        }).catch(function (e) {
            state.busy = false
            state.cancelRequested = false
            setStatus('')
            render()
            if (global.GwApi && global.GwApi.showError) global.GwApi.showError(e, '汇编排版')
            else setStatus((e && e.message) || '汇编排版失败', 'error')
        })
    }

    function formatExecute() {
        if (!canSubmit()) return
        const payload = {
            titles: state.titles.map(function (item) {
                return { wpsIndex: item.wpsIndex, text: item.text, enabled: item.enabled !== false }
            }),
            shouldCancel: function () { return state.cancelRequested }
        }
        state.busy = true
        state.cancelRequested = false
        setStatus('正在排版…')
        render()
        Compile.formatCurrent(payload).then(function (result) {
            state.busy = false
            state.cancelRequested = false
            if (result && (result.cancelled || result.aborted)) {
                const aborted = !!result.aborted
                setStatus(aborted ? '排版已中止：文档内容发生变化' : '已取消，文档已恢复', aborted ? 'error' : '')
                render()
                if (aborted) refreshScan({ keepStatus: true, preserveEnabled: true })
                return
            }
            if (result && result.skipped) {
                setStatus('')
                render()
                return
            }
            const done = resultStatus('排版完成', result)
            setStatus(done.text, done.kind)
            render()
            if (!state.hidden) refreshScan({ keepStatus: true })
        }).catch(function (e) {
            state.busy = false
            state.cancelRequested = false
            setStatus('')
            render()
            if (global.GwApi && global.GwApi.showError) global.GwApi.showError(e, '汇编排版')
            else setStatus((e && e.message) || '汇编排版失败', 'error')
        })
    }

    function cancelCurrent() {
        if (!state.busy) return
        state.cancelRequested = true
        setStatus('正在取消…')
        render()
    }

    function markSelection() {
        if (state.busy) return
        let result = null
        try { result = Compile.markSelectionAsTitle() } catch (e) {
            setStatus((e && e.message) || '设置失败', 'error')
            return
        }
        if (result && result.ok) {
            refreshScan({ preserveEnabled: true })
            setStatus('已设为文件大标题', 'ok')
        } else if (result && result.skipped) {
            render()
        } else if (result && result.message) {
            setStatus(result.message, 'error')
        } else {
            refreshScan({ preserveEnabled: true })
        }
    }

    function onContentChange() {
        if (state.busy || state.hidden || !state.autoScan) return
        if (formattingBusy()) return
        if (state.changeTimer) clearTimeout(state.changeTimer)
        const now = Date.now()
        let due = now + SCAN_DEBOUNCE
        if (state.lastScanAt && due < state.lastScanAt + MIN_SCAN_INTERVAL) {
            due = state.lastScanAt + MIN_SCAN_INTERVAL
        }
        state.changeTimer = setTimeout(function () {
            state.changeTimer = null
            if (!state.busy && !state.hidden && state.autoScan && !formattingBusy()) {
                refreshScan({ keepStatus: true, preserveEnabled: true, auto: true })
            }
        }, Math.max(0, due - now))
    }

    function pollJob() {
        if (state.busy) return
        let rev = ''
        try { rev = Settings.revision() } catch (e) { rev = '' }
        if (state.settingsRev && rev && rev !== state.settingsRev) {
            if (!state.hidden) {
                refreshScan({ keepStatus: true, preserveEnabled: true })
                return
            }
            state.settingsRev = rev
        }
        let job = null
        try { job = Compile.readJob() } catch (e) { job = null }
        if (!job) return
        Compile.clearJob(job.id)
        if (job.action === 'setFiles' && Array.isArray(job.files)) {
            if (job.reset !== false) resetSessionFiles()
            state.mode = 'merge'
            addFiles(job.files)
            refreshScan({ keepStatus: true, preserveEnabled: true })
        } else if (job.action === 'mode') {
            if (job.reset !== false) resetSessionFiles()
            switchMode(job.mode)
        } else if (job.view) {
            if (job.reset) resetSessionFiles()
            switchMode(job.view === 'merge' ? 'merge' : 'current')
        }
    }

    function bindEvents() {
        $('templateSelect').addEventListener('change', chooseTemplate)
        $('appendToCurrent').addEventListener('change', function () {
            patchCompile({ appendToCurrent: $('appendToCurrent').checked })
            render()
        })
        $('autoToc').addEventListener('change', function () {
            if (!patchCompile({ autoToc: $('autoToc').checked })) render()
        })
        $('btnChooseFiles').addEventListener('click', chooseFiles)
        $('btnClearFiles').addEventListener('click', function () {
            if (state.busy) return
            resetSessionFiles()
            setStatus('已清空待合并列表')
            render()
        })
        $('btnPrimary').addEventListener('click', function () {
            if (state.mode === 'merge') mergeExecute()
            else formatExecute()
        })
        $('btnCancel').addEventListener('click', cancelCurrent)
        $('btnMarkSelection').addEventListener('click', markSelection)
        const refreshBtn = $('btnRefreshTitles')
        if (refreshBtn) {
            refreshBtn.addEventListener('click', function () {
                if (state.busy || state.hidden) return
                refreshScan({ preserveEnabled: true, force: true })
                setStatus('已刷新标题列表')
            })
        }
        global.addEventListener('beforeunload', cleanup)
    }

    function cleanup() {
        const wps = global.wps
        const ev = wps && wps.ApiEvent
        if (ev && typeof ev.RemoveApiEventListener === 'function') {
            for (let i = 0; i < state.listeners.length; i++) {
                try { ev.RemoveApiEventListener(state.listeners[i][0], state.listeners[i][1]) } catch (e) { }
            }
        }
        state.listeners = []
        if (state.jobTimer) {
            clearInterval(state.jobTimer)
            state.jobTimer = null
        }
        if (state.changeTimer) {
            clearTimeout(state.changeTimer)
            state.changeTimer = null
        }
        if (state.dialogTimer) {
            clearInterval(state.dialogTimer)
            state.dialogTimer = null
        }
        try { Compile.closeDialogMark() } catch (e) { }
    }

    function onWindowActivate() {
        if (state.hidden) return
        let key = ''
        try { key = global.GwApi.getDocKey() } catch (e) { key = '' }
        let rev = ''
        try { rev = Settings.revision() } catch (e) { rev = '' }
        if ((key && key !== state.docKey) || (rev && rev !== state.settingsRev)) {
            refreshScan({ keepStatus: true, preserveEnabled: true })
        } else {
            render()
        }
    }

    function onPaneShow() {
        const wasHidden = state.hidden
        state.hidden = false
        if (!wasHidden || state.busy) return
        refreshScan({ keepStatus: true, preserveEnabled: true, force: true })
    }

    function onPaneHide() {
        state.hidden = true
        if (state.changeTimer) {
            try { clearTimeout(state.changeTimer) } catch (e) { }
            state.changeTimer = null
        }
    }

    function bindPageVisibility() {
        try {
            if (typeof document === 'undefined' || typeof document.addEventListener !== 'function') return
            document.addEventListener('visibilitychange', function () {
                if (document.hidden) onPaneHide()
                else onPaneShow()
            })
        } catch (e) { }
    }

    function bindWpsEvents() {
        const wps = global.wps
        const ev = wps && wps.ApiEvent
        if (!ev || typeof ev.AddApiEventListener !== 'function') return
        const bindings = [
            ['ContentChange', onContentChange],
            ['WindowActivate', onWindowActivate],
            ['AfterTaskPaneShow', onPaneShow],
            ['AfterTaskPaneHidden', onPaneHide]
        ]
        bindings.forEach(function (item) {
            try {
                ev.AddApiEventListener(item[0], item[1])
                state.listeners.push(item)
            } catch (e) { }
        })
    }

    function init() {
        bindEvents()
        bindWpsEvents()
        bindPageVisibility()
        let view = ''
        try {
            const params = new URLSearchParams(global.location.search || '')
            view = params.get('view') || ''
            if (params.get('fallback') === '1') {
                Compile.touchDialog()
                state.dialogTimer = setInterval(function () {
                    try { Compile.touchDialog() } catch (e) { }
                }, 3000)
            }
        } catch (e) { }
        let job = null
        try { job = Compile.readJob() } catch (e) { job = null }
        if (job) {
            Compile.clearJob(job.id)
            if (job.action === 'setFiles' && Array.isArray(job.files)) {
                if (job.reset !== false) resetSessionFiles()
                state.mode = 'merge'
                addFiles(job.files)
            } else if (job.action === 'mode') {
                if (job.reset !== false) resetSessionFiles()
                switchMode(job.mode)
            } else if (job.view) {
                if (job.reset) resetSessionFiles()
                switchMode(job.view === 'merge' ? 'merge' : 'current')
            }
        } else if (view) {
            state.mode = view === 'merge' ? 'merge' : 'current'
        }
        refreshScan({ keepStatus: true, force: true })
        state.jobTimer = setInterval(pollJob, 400)
    }

    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init)
    else init()
})(window)