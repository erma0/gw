(function (global) {
    const PR = global.GwProofread
    const Proof = global.GwProof
    const Ai = global.GwAi
    const $ = function (id) { return document.getElementById(id) }

    const CHANGE_DEBOUNCE = 1200
    const MIN_EXTRACT_INTERVAL = 4000
    const HEAVY_READ_MS = 800
    const HEAVY_XML_BYTES = 8 * 1024 * 1024
    const SELF_WRITE_GUARD = 1200
    const JOB_POLL_INTERVAL = 400
    const SETTINGS_DEBOUNCE = 400
    const MODE_LABEL = {
        direct: '直接修改',
        revision: '修订留痕',
        comment: '替换并加批注'
    }
    const STATUS_LABEL = {
        open: '待处理',
        applied: '已应用',
        ignored: '已忽略',
        stale: '已失效'
    }
    const TYPE_ORDER = ['typo', 'punct', 'format', 'spacing', 'ai']
    const CHAT_REASONING_OPTIONS = [
        { value: 'off', label: '关闭' },
        { value: 'low', label: '轻' },
        { value: 'medium', label: '高' },
        { value: 'high', label: '极高' },
        { value: 'max', label: '最大' }
    ]
    const CHAT_REASONING_LABELS = {
        off: '关闭',
        low: '轻',
        medium: '高',
        high: '极高',
        max: '最大'
    }

    let floatingMenu = null
    let floatingCleanup = null
    let floatingAnchor = null

    const state = {
        docKey: '',
        meta: null,
        paragraphs: [],
        issues: [],
        fingerprint: '',
        view: 'result',
        statusTab: 'open',
        typeFilter: 'all',
        settings: null,
        loading: false,
        applying: false,
        autoUpdate: true,
        hidden: false,
        lastExtractAt: 0,
        lastApplyAt: 0,
        changeTimer: null,
        rescanTimer: null,
        reloadTimer: null,
        cacheTimer: null,
        jobTimer: null,
        selectionTimer: null,
        dialogTimer: null,
        fallback: false,
        listeners: [],
        banner: { text: '', kind: '', actionLabel: '', action: null, closed: false },
        ai: {
            enabled: false,
            running: false,
            abort: null,
            runId: 0,
            done: 0,
            total: 0,
            signature: ''
        },
        chat: {
            messages: [],
            sending: false,
            abort: null,
            runId: 0,
            selectionText: '',
            selectionCount: 0,
            selectionSig: ''
        },
        promptOverlay: null,
        settingsOpen: { base: true, apply: false, ai: false, prompts: false, advanced: false },
        settingsFocusAi: false,
        settingsTimers: [],
        modelPicker: null,
        aiMsg: { text: '', error: false },
        advancedMsg: { text: '', error: false }
    }

    function el(tag, className, text) {
        const node = document.createElement(tag)
        if (className) node.className = className
        if (text !== undefined && text !== null) node.textContent = String(text)
        return node
    }

    function button(text, className, action, issueId) {
        const node = el('button', className || 'pr-text-btn', text)
        node.type = 'button'
        if (action) node.setAttribute('data-action', action)
        if (issueId != null) node.setAttribute('data-id', issueId)
        return node
    }

    function eyeIcon(visible) {
        const ns = 'http://www.w3.org/2000/svg'
        const svg = document.createElementNS(ns, 'svg')
        svg.setAttribute('viewBox', '0 0 24 24')
        svg.setAttribute('fill', 'none')
        svg.setAttribute('stroke', 'currentColor')
        svg.setAttribute('stroke-width', '2')
        svg.setAttribute('stroke-linecap', 'round')
        svg.setAttribute('stroke-linejoin', 'round')
        svg.setAttribute('aria-hidden', 'true')
        const addPath = function (d) {
            const path = document.createElementNS(ns, 'path')
            path.setAttribute('d', d)
            svg.appendChild(path)
        }
        if (visible) {
            addPath('M10.733 5.076a10.744 10.744 0 0 1 11.205 6.575 1 1 0 0 1 0 .696 10.747 10.747 0 0 1-1.444 2.49')
            addPath('M14.084 14.158a3 3 0 0 1-4.242-4.242')
            addPath('M17.479 17.499a10.75 10.75 0 0 1-15.417-5.151 1 1 0 0 1 0-.696 10.75 10.75 0 0 1 4.446-5.143')
            addPath('m2 2 20 20')
        } else {
            addPath('M2.062 12.348a1 1 0 0 1 0-.696 10.75 10.75 0 0 1 19.876 0 1 1 0 0 1 0 .696 10.75 10.75 0 0 1-19.876 0')
            const circle = document.createElementNS(ns, 'circle')
            circle.setAttribute('cx', '12')
            circle.setAttribute('cy', '12')
            circle.setAttribute('r', '3')
            svg.appendChild(circle)
        }
        return svg
    }

    function truncate(text, max) {
        const value = String(text == null ? '' : text)
        return value.length > max ? value.slice(0, max) + '…' : value
    }

    function readSettings() {
        state.settings = PR.getSettings()
        return state.settings
    }

    function saveProofSettings(mutator) {
        state.settings = PR.saveSettings(mutator)
        return state.settings
    }

    function configOf(settings) {
        const data = settings || readSettings()
        return {
            base: data.base,
            whitelist: data.whitelist,
            disabledRules: data.disabledRules
        }
    }

    function aiSettings() {
        return readSettings().ai || {}
    }

    function pickedProvider() {
        return PR.getAiProvider(aiSettings())
    }

    function aiConfigured() {
        return PR.isAiConfigured(aiSettings())
    }

    function aiSignature() {
        const ai = aiSettings()
        const picked = PR.getAiProvider(ai)
        const provider = picked.provider
        if (!provider) return ''
        const prompts = ai.prompts || {}
        return [
            ai.providerId || '',
            provider.protocol,
            provider.baseUrl,
            provider.model,
            Proof.hashText(provider.apiKey || ''),
            Number(ai.batchChars) || 0,
            Proof.hashText(prompts.proofread || ''),
            Proof.hashText(prompts.rewrite || ''),
            Proof.hashText(prompts.chat || '')
        ].join('|')
    }

    function baseSignature() {
        const settings = readSettings()
        let rulesVersion = 0
        let templateId = ''
        try {
            const all = GwSettings.get()
            rulesVersion = Number(all.rulesVersion) || 0
            templateId = all.activeTemplateId || ''
        } catch (e) { }
        return Proof.hashText(JSON.stringify({
            base: settings.base,
            includeTables: settings.includeTables,
            disabledRules: settings.disabledRules,
            whitelist: settings.whitelist,
            rulesVersion: rulesVersion,
            templateId: templateId
        }))
    }

    function countStatus(status) {
        let count = 0
        for (let i = 0; i < state.issues.length; i++) {
            const issue = state.issues[i]
            if (issue.status === status && !issue.foldedBy) count++
        }
        return count
    }

    function staleCount() {
        let count = 0
        for (let i = 0; i < state.issues.length; i++) {
            if (state.issues[i].status === 'stale') count++
        }
        return count
    }

    function hasOpenAi() {
        for (let i = 0; i < state.issues.length; i++) {
            const issue = state.issues[i]
            if (issue.status === 'open' && issue.source === 'ai' && !issue.foldedBy) return true
        }
        return false
    }

    function fixableIssues() {
        const settings = readSettings()
        const list = []
        for (let i = 0; i < state.issues.length; i++) {
            const issue = state.issues[i]
            if (issue.status !== 'open' || issue.foldedBy || issue.manualOnly) continue
            if (settings.batchHighConfidenceOnly && issue.confidence === 'low') continue
            list.push(issue)
        }
        return list
    }

    function findIssue(id) {
        if (!id) return null
        for (let i = 0; i < state.issues.length; i++) {
            if (state.issues[i].id === id) return state.issues[i]
        }
        return null
    }

    function setBanner(text, kind, actionLabel, action) {
        state.banner = {
            text: text || '',
            kind: kind || '',
            actionLabel: actionLabel || '',
            action: typeof action === 'function' ? action : null,
            closed: false
        }
        renderBanner()
    }

    function hideBanner() {
        state.banner.text = ''
        state.banner.actionLabel = ''
        state.banner.action = null
        renderBanner()
    }

    function setAiMsg(text, error) {
        state.aiMsg = { text: text || '', error: error === true }
        const node = $('aiMsg')
        if (!node) return
        node.textContent = state.aiMsg.text
        node.className = 'pr-settings-msg' + (state.aiMsg.error ? ' error' : '')
    }

    function setAdvancedMsg(text, error) {
        state.advancedMsg = { text: text || '', error: error === true }
        const node = $('advancedMsg')
        if (!node) return
        node.textContent = state.advancedMsg.text
        node.className = 'pr-settings-msg' + (state.advancedMsg.error ? ' error' : '')
    }

    function makeAbortController() {
        if (typeof global.AbortController === 'function') return new global.AbortController()
        return {
            signal: null,
            abort: function () { }
        }
    }

    function copyText(text) {
        const value = String(text == null ? '' : text)
        if (!value) return
        const done = function () { GwApi.notify('已复制') }
        const fail = function () { GwApi.notify('复制失败，请手动选择复制') }
        const fallback = function () {
            try {
                const area = document.createElement('textarea')
                area.value = value
                area.style.position = 'fixed'
                area.style.opacity = '0'
                document.body.appendChild(area)
                area.select()
                const ok = document.execCommand('copy')
                document.body.removeChild(area)
                if (ok) done()
                else fail()
            } catch (e) {
                fail()
            }
        }
        if (global.navigator && navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
            navigator.clipboard.writeText(value).then(done, fallback)
            return
        }
        fallback()
    }

    function chatContextOptions() {
        return ['64k', '128k', '256k', '1m'].map(function (value) {
            const preset = PR.getChatContextLimits(value)
            return {
                value: preset.value,
                label: preset.label
            }
        })
    }

    function normalizedChatOptions() {
        const chat = readSettings().chat || {}
        const limits = PR.getChatContextLimits(chat.context)
        const reasoning = Object.prototype.hasOwnProperty.call(CHAT_REASONING_LABELS, chat.reasoning) ? chat.reasoning : 'off'
        return {
            context: limits.value,
            contextLabel: limits.label,
            contextTokens: limits.tokens,
            reasoning: reasoning,
            reasoningLabel: CHAT_REASONING_LABELS[reasoning]
        }
    }

    function renderChatOptionLabels() {
        const opt = normalizedChatOptions()
        const contextValue = $('chatContextValue')
        const reasoningValue = $('chatReasoningValue')
        if (contextValue) contextValue.textContent = opt.contextLabel
        if (reasoningValue) reasoningValue.textContent = opt.reasoningLabel
    }

    function closeChatFloating() {
        if (floatingCleanup) {
            try { floatingCleanup() } catch (e) { }
            floatingCleanup = null
        }
        if (floatingMenu && floatingMenu.parentNode) floatingMenu.parentNode.removeChild(floatingMenu)
        floatingMenu = null
        if (floatingAnchor) {
            floatingAnchor.setAttribute('aria-expanded', 'false')
            floatingAnchor = null
        }
    }

    function mountChatFloating(menu, position) {
        closeChatFloating()
        document.body.appendChild(menu)
        floatingMenu = menu
        const rect = menu.getBoundingClientRect()
        const viewportW = global.innerWidth || document.documentElement.clientWidth || 400
        const viewportH = global.innerHeight || document.documentElement.clientHeight || 600
        const pos = position(rect, viewportW, viewportH) || { left: 8, top: 8 }
        menu.style.left = Math.max(8, Math.min(pos.left, viewportW - rect.width - 8)) + 'px'
        menu.style.top = Math.max(8, Math.min(pos.top, viewportH - rect.height - 8)) + 'px'
        const onOutside = function (event) {
            if (menu.contains(event.target)) return
            if (floatingAnchor && floatingAnchor.contains(event.target)) return
            closeChatFloating()
        }
        const onKey = function (event) {
            if (event.key !== 'Escape' && event.keyCode !== 27) return
            closeChatFloating()
            event.preventDefault()
            event.stopPropagation()
        }
        const onViewportChange = function () { closeChatFloating() }
        document.addEventListener('mousedown', onOutside, true)
        document.addEventListener('keydown', onKey, true)
        global.addEventListener('resize', onViewportChange)
        global.addEventListener('scroll', onViewportChange, true)
        floatingCleanup = function () {
            document.removeEventListener('mousedown', onOutside, true)
            document.removeEventListener('keydown', onKey, true)
            global.removeEventListener('resize', onViewportChange)
            global.removeEventListener('scroll', onViewportChange, true)
        }
    }

    function openChatOptionMenu(anchor, options, current, onPick) {
        const menu = el('div', 'pr-chat-menu')
        menu.setAttribute('role', 'menu')
        options.forEach(function (option) {
            const item = el('button', 'pr-chat-menu-item' + (option.value === current ? ' selected' : ''))
            item.type = 'button'
            item.setAttribute('role', 'menuitemradio')
            item.setAttribute('aria-checked', option.value === current ? 'true' : 'false')
            const main = el('span', 'pr-chat-menu-main')
            main.appendChild(el('span', 'pr-chat-menu-label', option.label))
            if (option.value === current) main.appendChild(el('span', 'pr-chat-menu-check'))
            item.appendChild(main)
            item.addEventListener('click', function (event) {
                event.preventDefault()
                event.stopPropagation()
                closeChatFloating()
                onPick(option.value)
            })
            menu.appendChild(item)
        })
        mountChatFloating(menu, function (rect, viewportW) {
            const box = anchor.getBoundingClientRect()
            const left = Math.min(Math.max(8, box.left), Math.max(8, viewportW - rect.width - 8))
            let top = box.top - rect.height - 6
            if (top < 8) top = box.bottom + 6
            return { left: left, top: top }
        })
        floatingAnchor = anchor
        anchor.setAttribute('aria-expanded', 'true')
    }

    function openChatCopyMenu(event, bubble) {
        let selected = ''
        try {
            const selection = global.getSelection ? global.getSelection() : null
            if (selection && String(selection).trim()) {
                const anchorNode = selection.anchorNode
                const focusNode = selection.focusNode
                if (anchorNode && focusNode && bubble.contains(anchorNode) && bubble.contains(focusNode)) {
                    selected = String(selection).trim()
                }
            }
        } catch (e) { selected = '' }
        const index = Number(bubble.getAttribute('data-msg-index'))
        const message = state.chat.messages[index]
        const whole = message ? String(message.content || '') : ''
        const items = []
        if (selected) items.push({ label: '复制选中文字', text: selected })
        if (whole) items.push({ label: selected ? '复制整条消息' : '复制这条消息', text: whole })
        if (!items.length) return
        event.preventDefault()
        const menu = el('div', 'pr-context-menu')
        menu.setAttribute('role', 'menu')
        items.forEach(function (item) {
            const buttonNode = el('button', 'pr-context-item', item.label)
            buttonNode.type = 'button'
            buttonNode.setAttribute('role', 'menuitem')
            buttonNode.addEventListener('click', function (clickEvent) {
                clickEvent.preventDefault()
                clickEvent.stopPropagation()
                closeChatFloating()
                copyText(item.text)
            })
            menu.appendChild(buttonNode)
        })
        mountChatFloating(menu, function (rect, viewportW, viewportH) {
            let left = event.clientX
            let top = event.clientY
            if (left + rect.width > viewportW - 8) left = viewportW - rect.width - 8
            if (top + rect.height > viewportH - 8) top = viewportH - rect.height - 8
            return { left: left, top: top }
        })
    }

    function parseQuery() {
        const result = {}
        const search = String(global.location && global.location.search || '').replace(/^\?/, '')
        if (!search) return result
        const parts = search.split('&')
        for (let i = 0; i < parts.length; i++) {
            if (!parts[i]) continue
            const eq = parts[i].indexOf('=')
            const key = decodeURIComponent(eq >= 0 ? parts[i].slice(0, eq) : parts[i])
            const value = eq >= 0 ? decodeURIComponent(parts[i].slice(eq + 1).replace(/\+/g, ' ')) : ''
            result[key] = value
        }
        return result
    }

    function scopeSelectionSet() {
        try { return PR.getSelectionParaSet() } catch (e) { return null }
    }

    function validCachedIssues(list) {
        if (!Array.isArray(list)) return false
        for (let i = 0; i < list.length; i++) {
            const issue = list[i]
            if (!issue || typeof issue !== 'object') return false
            if (typeof issue.para !== 'number' || typeof issue.status !== 'string') return false
            if (typeof issue.type !== 'string' || typeof issue.id !== 'string') return false
            if (['open', 'applied', 'ignored', 'stale'].indexOf(issue.status) < 0) return false
        }
        return true
    }

    function docMetaText() {
        const meta = state.meta || {}
        let name = ''
        try { name = GwApi.getDocumentBaseName() || '' } catch (e) { name = '' }
        const count = state.paragraphs.length
        return (name ? name + ' · ' : '') + count + ' 段' +
            (meta.protected ? ' · 受保护' : '')
    }

    function renderHeader() {
        const node = $('docMeta')
        if (!node) return
        node.textContent = state.docKey ? docMetaText() : '未打开文档'
        node.title = node.textContent
    }

    function renderAiRow() {
        const row = $('aiRow')
        if (!row) return
        const configured = aiConfigured()
        if (!configured) state.ai.enabled = false
        row.classList.toggle('hidden', state.view !== 'result' || !configured)
        const toggle = $('aiToggle')
        if (toggle) toggle.checked = state.ai.enabled
        const picked = pickedProvider()
        const provider = picked.provider
        const label = $('aiProviderLabel')
        if (label) {
            label.textContent = provider
                ? provider.name + ' · ' + (provider.model || '未设置模型')
                : ''
        }
        const info = $('aiState')
        if (info) {
            if (state.ai.running) {
                info.textContent = state.ai.total
                    ? '校对中 ' + state.ai.done + '/' + state.ai.total
                    : '校对中…'
            } else if (staleCount()) {
                info.textContent = staleCount() + ' 条 AI 建议已失效'
            } else {
                info.textContent = ''
            }
        }
        const cancel = $('btnCancelAi')
        if (cancel) cancel.classList.toggle('hidden', !state.ai.running)
    }

    function renderBanner() {
        const banner = $('banner')
        if (!banner) return
        const data = state.banner
        if (!data.text || data.closed) {
            banner.classList.add('hidden')
            return
        }
        banner.classList.remove('hidden')
        banner.className = 'pr-banner' + (data.kind ? ' ' + data.kind : '')
        const text = $('bannerText')
        if (text) text.textContent = data.text
        const action = $('bannerAction')
        if (action) {
            if (data.actionLabel && data.action) {
                action.classList.remove('hidden')
                action.textContent = data.actionLabel
                action.onclick = function () { data.action() }
            } else {
                action.classList.add('hidden')
                action.onclick = null
            }
        }
        const close = $('bannerClose')
        if (close) {
            close.onclick = function () {
                state.banner.closed = true
                renderBanner()
            }
        }
    }

    function renderFooter() {
        const footer = $('footer')
        if (footer) footer.classList.toggle('hidden', state.view !== 'result')
        const stat = $('statText')
        if (stat) {
            if (state.loading) stat.textContent = '正在读取…'
            else if (!state.docKey) stat.textContent = ''
            else stat.textContent = '共 ' + state.paragraphs.length + ' 段'
        }
        const recheck = $('btnRecheck')
        if (recheck) recheck.disabled = state.loading || state.applying
        const fixAll = $('btnFixAll')
        if (fixAll) {
            const count = fixableIssues().length
            fixAll.disabled = state.loading || state.applying || !count
            fixAll.textContent = count ? '一键修正 ' + count + ' 条' : '一键修正'
        }
    }

    function renderChips() {
        const chips = $('typeChips')
        if (!chips) return
        chips.textContent = ''
        if (state.statusTab !== 'open') {
            chips.classList.add('hidden')
            return
        }
        chips.classList.remove('hidden')
        const counts = Proof.countByType(state.issues, 'open')
        if (state.typeFilter !== 'all' && !(counts[state.typeFilter] > 0)) state.typeFilter = 'all'
        const list = [['all', '全部']].concat(TYPE_ORDER.filter(function (type) {
            return counts[type] > 0
        }).map(function (type) {
            return [type, Proof.CATEGORY_LABEL[type] || type]
        }))
        for (let i = 0; i < list.length; i++) {
            const type = list[i][0]
            const label = list[i][1]
            const count = type === 'all' ? counts.total : (counts[type] || 0)
            const chip = button('', 'pr-chip' + (state.typeFilter === type ? ' active' : ''), 'filter-type')
            chip.setAttribute('data-type', type)
            chip.appendChild(el('span', 'pr-chip-dot' + (type === 'all' ? '' : ' ' + type)))
            chip.appendChild(el('span', 'pr-chip-label', label))
            chip.appendChild(el('span', 'pr-chip-count', count))
            chips.appendChild(chip)
        }
    }

    function badge(text, tone) {
        return el('span', 'pr-badge' + (tone ? ' ' + tone : ''), text)
    }

    function buildCard(issue) {
        const card = el('div', 'pr-card')
        card.setAttribute('data-card-id', issue.id)
        const head = el('div', 'pr-card-head')
        head.setAttribute('data-action', 'locate')
        head.setAttribute('data-id', issue.id)
        head.appendChild(badge(Proof.CATEGORY_LABEL[issue.type] || issue.type || '提示', issue.type))
        if (issue.folded) head.appendChild(badge('折叠 ' + issue.folded + ' 条', 'manual'))
        if (issue.confidence === 'low') head.appendChild(badge('低置信', 'low'))
        if (issue.manualOnly) head.appendChild(badge('需手动', 'manual'))
        if (issue.status !== 'open') head.appendChild(badge(STATUS_LABEL[issue.status] || issue.status, 'manual'))
        head.appendChild(el('span', 'pr-para', '第 ' + issue.para + ' 段'))
        card.appendChild(head)

        const diff = el('div', 'pr-diff')
        diff.setAttribute('data-action', 'locate')
        diff.setAttribute('data-id', issue.id)
        const delRow = el('div', 'pr-diff-row del')
        delRow.appendChild(el('span', 'pr-diff-tag', '原'))
        delRow.appendChild(el('span', 'pr-del', issue.original ? truncate(issue.original, 160) : '（此处插入）'))
        diff.appendChild(delRow)
        const addRow = el('div', 'pr-diff-row add')
        addRow.appendChild(el('span', 'pr-diff-tag', '改'))
        addRow.appendChild(el('span', 'pr-add', issue.suggestion ? truncate(issue.suggestion, 160) : '（删除）'))
        diff.appendChild(addRow)
        card.appendChild(diff)

        const reasonText = issue.reason || ''
        const reason = el('div', 'pr-reason', reasonText + (issue.folded ? ' 同段另有 ' + issue.folded + ' 条基础建议已折叠。' : ''))
        card.appendChild(reason)

        const actions = el('div', 'pr-card-actions')
        actions.appendChild(button('定位', 'pr-text-btn', 'locate', issue.id))
        if (issue.status === 'open') {
            actions.appendChild(button('忽略', 'pr-text-btn', 'ignore', issue.id))
            const fix = button('修正', 'pr-text-btn pr-action-primary', 'fix', issue.id)
            if (state.meta && state.meta.protected) {
                fix.disabled = true
                fix.title = '文档受保护，无法修改'
            }
            actions.appendChild(fix)
            if (issue.source === 'base') {
                actions.appendChild(button('更多', 'pr-text-btn', 'more', issue.id))
            }
        } else if (issue.status === 'applied') {
            const undo = button('撤回', 'pr-text-btn pr-action-primary', 'undo', issue.id)
            if (state.meta && state.meta.protected) {
                undo.disabled = true
                undo.title = '文档受保护，无法修改'
            }
            actions.appendChild(undo)
        } else if (issue.status === 'ignored') {
            actions.appendChild(button('恢复为待处理', 'pr-text-btn', 'restore', issue.id))
        }
        card.appendChild(actions)

        if (issue.status === 'open' && issue.source === 'base') {
            const more = el('div', 'pr-card-actions pr-more hidden')
            more.appendChild(button('添加为正词', 'pr-text-btn', 'whitelist', issue.id))
            more.appendChild(button('停用该规则', 'pr-text-btn', 'disable-rule', issue.id))
            more.appendChild(button('复制依据', 'pr-text-btn', 'copy-reason', issue.id))
            card.appendChild(more)
        }
        return card
    }

    function renderResult() {
        const tabs = $('statusTabs')
        if (tabs) {
            const buttons = tabs.querySelectorAll('button[data-status]')
            for (let i = 0; i < buttons.length; i++) {
                const status = buttons[i].getAttribute('data-status')
                const count = countStatus(status)
                buttons[i].classList.toggle('active', status === state.statusTab)
                const label = buttons[i].querySelector('.pr-tab-label')
                if (label) label.textContent = STATUS_LABEL[status] || status
                const countNode = buttons[i].querySelector('.pr-tab-count')
                if (countNode) {
                    countNode.textContent = count ? String(count) : ''
                    countNode.classList.toggle('hidden', !count)
                }
            }
        }
        renderChips()

        const listNode = $('issueList')
        const empty = $('emptyTip')
        if (!listNode) return
        listNode.textContent = ''
        const list = state.issues.filter(function (issue) {
            if (issue.status !== state.statusTab || issue.foldedBy) return false
            if (state.statusTab === 'open' && state.typeFilter !== 'all' && issue.type !== state.typeFilter) return false
            return true
        })
        if (empty) {
            empty.classList.toggle('hidden', list.length > 0)
            if (!list.length) {
                if (!state.docKey) empty.textContent = '未打开文档。'
                else if (state.statusTab === 'open') empty.textContent = state.typeFilter === 'all' ? '没有发现问题。' : '该类型暂无待处理项。'
                else if (state.statusTab === 'applied') empty.textContent = '还没有应用修正。'
                else empty.textContent = '没有忽略的条目。'
            }
        }
        for (let i = 0; i < list.length; i++) listNode.appendChild(buildCard(list[i]))
    }

    function renderAll() {
        renderHeader()
        renderAiRow()
        renderBanner()
        renderFooter()
        if (state.view === 'result') renderResult()
    }

    function clearSettingsTimers() {
        for (let i = 0; i < state.settingsTimers.length; i++) {
            try { clearTimeout(state.settingsTimers[i]) } catch (e) { }
        }
        state.settingsTimers = []
    }

    function field(labelText, control) {
        const wrap = el('div', 'pr-field')
        wrap.appendChild(el('label', '', labelText))
        wrap.appendChild(control)
        return wrap
    }

    function makeSwitch(labelText, checked, onChange) {
        const row = el('label', 'pr-toggle')
        row.appendChild(el('span', 'pr-toggle-text', labelText))
        const sw = el('span', 'pr-switch')
        const input = el('input')
        input.type = 'checkbox'
        input.checked = checked === true
        input.addEventListener('change', function () { onChange(input.checked) })
        sw.appendChild(input)
        sw.appendChild(el('span', 'pr-switch-track'))
        row.appendChild(sw)
        return row
    }

    function makeOption(labelText, checked, onChange) {
        const label = el('label', 'pr-option' + (checked === true ? ' selected' : ''))
        const input = el('input')
        input.type = 'checkbox'
        input.checked = checked === true
        input.addEventListener('change', function () {
            label.classList.toggle('selected', input.checked)
            onChange(input.checked)
        })
        label.appendChild(input)
        label.appendChild(el('span', 'pr-option-ind'))
        label.appendChild(el('span', '', labelText))
        return label
    }

    function makeSelect(options, value, onChange, className) {
        const select = el('select', className || 'pr-select')
        for (let i = 0; i < options.length; i++) {
            const option = el('option', '', options[i][1])
            option.value = options[i][0]
            select.appendChild(option)
        }
        select.value = value
        select.addEventListener('change', function () { onChange(select.value) })
        return select
    }

    function numberField(labelText, value, min, max, step, onChange) {
        const input = el('input', 'pr-input')
        input.type = 'number'
        input.min = String(min)
        input.max = String(max)
        input.step = String(step)
        input.value = String(value == null ? '' : value)
        const commit = function () {
            let next = Number(input.value)
            if (isNaN(next)) next = value
            next = Math.max(min, Math.min(max, next))
            input.value = String(next)
            onChange(next)
        }
        input.addEventListener('change', commit)
        input.addEventListener('blur', commit)
        return field(labelText, input)
    }

    function bindText(input, apply) {
        let timer = null
        const clear = function () {
            if (!timer) return
            try { clearTimeout(timer) } catch (e) { }
            state.settingsTimers = state.settingsTimers.filter(function (item) { return item !== timer })
            timer = null
        }
        const commit = function () {
            clear()
            apply(input.value)
        }
        input.addEventListener('input', function () {
            clear()
            timer = setTimeout(function () {
                state.settingsTimers = state.settingsTimers.filter(function (item) { return item !== timer })
                timer = null
                apply(input.value)
            }, SETTINGS_DEBOUNCE)
            state.settingsTimers.push(timer)
        })
        input.addEventListener('change', commit)
        input.addEventListener('blur', commit)
    }

    function allRules() {
        const words = global.GwProofWords || {}
        return [].concat(words.WORD_RULES || [], words.CONTEXT_RULES || [], words.PUNCT_RULES || [], words.FORMAT_RULES || [])
    }

    function ruleText(rule) {
        if (rule.from && rule.to && rule.from !== rule.to) return rule.from + ' → ' + rule.to + '：' + rule.reason
        return rule.reason || rule.id
    }

    function makeSection(key, title, open, builder) {
        const details = el('details', 'pr-section')
        details.setAttribute('data-section', key)
        details.open = state.settingsOpen[key] === true || (state.settingsOpen[key] == null && open)
        details.appendChild(el('summary', '', title))
        const body = el('div', 'pr-section-body')
        details.appendChild(body)
        details.addEventListener('toggle', function () { state.settingsOpen[key] = details.open })
        builder(body)
        return details
    }

    function renderSettings() {
        const root = $('settingsRoot')
        if (!root) return
        clearSettingsTimers()
        if (state.modelPicker) state.modelPicker.close()
        state.modelPicker = null
        const settings = readSettings()
        const scrollNode = $('viewSettings')
        const scrollTop = scrollNode ? scrollNode.scrollTop : 0
        root.textContent = ''

        root.appendChild(makeSection('base', '基础规则', true, function (body) {
            const options = el('div', 'pr-option-grid')
            const flags = [['typo', '错别字'], ['punct', '标点'], ['format', '格式'], ['spacing', '中英文空格']]
            for (let i = 0; i < flags.length; i++) {
                const key = flags[i][0]
                options.appendChild(makeOption(flags[i][1], settings.base[key], function (checked) {
                    saveProofSettings(function (pr) { pr.base[key] = checked })
                    scheduleBaseRecompute()
                }))
            }
            body.appendChild(options)
            body.appendChild(makeSwitch('包含表格内段落', settings.includeTables, function (checked) {
                saveProofSettings(function (pr) { pr.includeTables = checked })
                scheduleReload()
            }))

            const wordData = global.GwProofWords || {}
            const wordRules = wordData.WORD_RULES || []
            const otherRules = [].concat(wordData.CONTEXT_RULES || [], wordData.PUNCT_RULES || [], wordData.FORMAT_RULES || [])
            const rules = allRules()
            const enabledCountOf = function (list, disabledList) {
                let on = 0
                for (let i = 0; i < list.length; i++) {
                    if (disabledList.indexOf(list[i].id) < 0) on++
                }
                return on
            }
            const rulesHead = el('div', 'pr-subhead')
            rulesHead.appendChild(el('span', 'pr-subhead-title', '规则启停'))
            const rulesExtra = el('span', 'pr-subhead-extra', '')
            rulesHead.appendChild(rulesExtra)
            body.appendChild(rulesHead)
            const refreshRuleCount = function () {
                const current = readSettings().disabledRules || []
                rulesExtra.textContent = '已启用 ' + enabledCountOf(rules, current) + ' / ' + rules.length
            }
            refreshRuleCount()
            const ruleList = el('div', 'pr-rule-list')
            if (wordRules.length) {
                const label = el('label')
                label.title = '常见错别字、异形词与成语误写'
                const input = el('input')
                input.type = 'checkbox'
                const textNode = el('span', '', '')
                const syncDict = function () {
                    const current = readSettings().disabledRules || []
                    const on = enabledCountOf(wordRules, current)
                    input.checked = on === wordRules.length
                    input.indeterminate = on > 0 && on < wordRules.length
                    textNode.textContent = '常见错别字词库（' + on + ' / ' + wordRules.length + ' 条）'
                }
                input.addEventListener('change', function () {
                    const enable = input.checked
                    saveProofSettings(function (pr) {
                        if (!Array.isArray(pr.disabledRules)) pr.disabledRules = []
                        const wordIds = {}
                        for (let i = 0; i < wordRules.length; i++) wordIds[wordRules[i].id] = true
                        if (enable) {
                            pr.disabledRules = pr.disabledRules.filter(function (id) { return !wordIds[id] })
                            return
                        }
                        for (let i = 0; i < wordRules.length; i++) {
                            if (pr.disabledRules.indexOf(wordRules[i].id) < 0) pr.disabledRules.push(wordRules[i].id)
                        }
                    })
                    syncDict()
                    refreshRuleCount()
                    scheduleBaseRecompute()
                })
                label.appendChild(input)
                label.appendChild(textNode)
                ruleList.appendChild(label)
                syncDict()
            }
            for (let i = 0; i < otherRules.length; i++) {
                const rule = otherRules[i]
                const label = el('label')
                label.title = rule.id
                const input = el('input')
                input.type = 'checkbox'
                const disabled = readSettings().disabledRules || []
                input.checked = disabled.indexOf(rule.id) < 0
                input.addEventListener('change', function () {
                    const enabled = input.checked
                    saveProofSettings(function (pr) {
                        if (!Array.isArray(pr.disabledRules)) pr.disabledRules = []
                        const index = pr.disabledRules.indexOf(rule.id)
                        if (enabled && index >= 0) pr.disabledRules.splice(index, 1)
                        if (!enabled && index < 0) pr.disabledRules.push(rule.id)
                    })
                    refreshRuleCount()
                    scheduleBaseRecompute()
                })
                label.appendChild(input)
                label.appendChild(el('span', '', ruleText(rule)))
                ruleList.appendChild(label)
            }
            body.appendChild(ruleList)

            const whitelistField = el('div', 'pr-field')
            whitelistField.appendChild(el('label', '', '白名单'))
            const whitelist = el('textarea', 'pr-textarea')
            whitelist.rows = 3
            whitelist.value = (settings.whitelist || []).join('\n')
            bindText(whitelist, function (value) {
                const words = []
                const seen = {}
                const list = String(value || '').split(/\r?\n/)
                for (let i = 0; i < list.length; i++) {
                    const word = list[i].trim()
                    if (!word || seen[word]) continue
                    seen[word] = true
                    words.push(word)
                }
                saveProofSettings(function (pr) { pr.whitelist = words })
                scheduleBaseRecompute()
            })
            whitelistField.appendChild(whitelist)
            body.appendChild(whitelistField)
        }))

        root.appendChild(makeSection('apply', '应用方式', false, function (body) {
            body.appendChild(field('校对修正方式', makeSelect([
                ['direct', MODE_LABEL.direct],
                ['revision', MODE_LABEL.revision],
                ['comment', MODE_LABEL.comment]
            ], settings.applyMode, function (value) {
                saveProofSettings(function (pr) { pr.applyMode = value })
            })))
            body.appendChild(makeSwitch('一键修正仅处理高置信项', settings.batchHighConfidenceOnly, function (checked) {
                saveProofSettings(function (pr) { pr.batchHighConfidenceOnly = checked })
                renderFooter()
            }))
            body.appendChild(el('div', 'pr-group-title', '对话与改写'))
            body.appendChild(field('写入方式', makeSelect([
                ['direct', MODE_LABEL.direct],
                ['revision', MODE_LABEL.revision],
                ['comment', MODE_LABEL.comment]
            ], settings.chat.applyMode, function (value) {
                saveProofSettings(function (pr) { pr.chat.applyMode = value })
            })))
            body.appendChild(makeSwitch('改写前显示逐段预览', settings.chat.preview, function (checked) {
                saveProofSettings(function (pr) { pr.chat.preview = checked })
            }))
            const chatNums = el('div', 'pr-grid-2')
            chatNums.appendChild(numberField('一次最多段落', settings.chat.maxParagraphs, 1, 30, 1, function (value) {
                saveProofSettings(function (pr) { pr.chat.maxParagraphs = value })
            }))
            chatNums.appendChild(numberField('一次最多字数', settings.chat.maxChars, 100, 3000, 100, function (value) {
                saveProofSettings(function (pr) { pr.chat.maxChars = value })
            }))
            body.appendChild(chatNums)
        }))

        const picked = pickedProvider()
        const provider = picked.provider || {}
        const providers = picked.providers || []
        root.appendChild(makeSection('ai', 'AI 渠道', false, function (body) {
            const providerOptions = providers.map(function (item) {
                return [item.id, item.name]
            })
            const providerSelect = makeSelect(providerOptions, provider.id, function (id) {
                saveProviderFromForm(provider.id)
                saveProofSettings(function (pr) { pr.ai.providerId = id })
                state.aiMsg = { text: '', error: false }
                noteAiSettingsChanged()
                renderSettings()
            })
            providerSelect.id = 'aiProvider'
            body.appendChild(field('渠道', providerSelect))
            const protocolSelect = makeSelect((Ai.PROTOCOLS || []).map(function (item) {
                return [item.id, item.label]
            }), provider.protocol, function (value) {
                const node = $('aiProtocol')
                if (node) node.value = value
                saveProviderFromForm()
                noteAiSettingsChanged()
            }, 'pr-select')
            protocolSelect.id = 'aiProtocol'
            body.appendChild(field('协议', protocolSelect))
            body.appendChild(field('Base URL', (function () {
                const input = el('input', 'pr-input')
                input.id = 'aiBaseUrl'
                input.value = provider.baseUrl || ''
                input.placeholder = 'https://api.example.com/v1'
                bindText(input, function () { saveProviderFromForm(); noteAiSettingsChanged() })
                return input
            })()))
            body.appendChild(buildModelPicker(provider))
            const keyField = el('div', 'pr-field')
            keyField.appendChild(el('label', '', 'API Key'))
            const keyInline = el('div', 'pr-input-group')
            const key = el('input', 'pr-input')
            key.id = 'aiKey'
            key.type = 'password'
            key.value = provider.apiKey || ''
            key.placeholder = provider.requiresKey === false ? '可留空' : '请输入 API Key'
            bindText(key, function () { saveProviderFromForm(); noteAiSettingsChanged() })
            const showKey = button('', 'pr-key-toggle')
            let keyVisible = false
            const syncKeyToggle = function () {
                showKey.textContent = ''
                showKey.appendChild(eyeIcon(keyVisible))
                showKey.classList.toggle('is-on', keyVisible)
                const label = keyVisible ? '隐藏 API Key' : '显示 API Key'
                showKey.title = label
                showKey.setAttribute('aria-label', label)
            }
            showKey.addEventListener('click', function () {
                keyVisible = !keyVisible
                key.type = keyVisible ? 'text' : 'password'
                syncKeyToggle()
            })
            syncKeyToggle()
            keyInline.appendChild(key)
            keyInline.appendChild(showKey)
            keyField.appendChild(keyInline)
            body.appendChild(keyField)
            const testRow = el('div', 'pr-ai-actions')
            const testBtn = button('测试连接', 'pr-btn')
            testBtn.addEventListener('click', testConnection)
            testRow.appendChild(testBtn)
            const aiMsg = el('div', 'pr-settings-msg' + (state.aiMsg.error ? ' error' : ''), state.aiMsg.text)
            aiMsg.id = 'aiMsg'
            testRow.appendChild(aiMsg)
            body.appendChild(testRow)
            body.appendChild(makeSwitch('默认启用 AI 增强', settings.ai.enabledByDefault, function (checked) {
                saveProofSettings(function (pr) { pr.ai.enabledByDefault = checked })
            }))
            body.appendChild(numberField('批次大小（字符）', settings.ai.batchChars, 300, 8000, 100, function (value) {
                saveProofSettings(function (pr) { pr.ai.batchChars = value })
                noteAiSettingsChanged()
            }))
        }))

        root.appendChild(makeSection('prompts', '提示词', false, function (body) {
            const prompts = settings.ai.prompts || {}
            const rows = [['proofread', '校对提示词'], ['rewrite', '改写提示词'], ['chat', '对话提示词']]
            for (let i = 0; i < rows.length; i++) {
                const key = rows[i][0]
                const row = el('div', 'pr-link-row')
                row.appendChild(el('label', '', rows[i][1]))
                const right = el('span', 'pr-inline')
                right.appendChild(el('span', 'pr-muted', prompts[key] ? '已自定义' : '默认'))
                const edit = button('编辑', 'pr-text-btn')
                edit.addEventListener('click', function () { openPromptEditor(key, rows[i][1]) })
                right.appendChild(edit)
                row.appendChild(right)
                body.appendChild(row)
            }
        }))

        root.appendChild(makeSection('advanced', '高级', false, function (body) {
            const headers = el('textarea', 'pr-textarea')
            headers.rows = 3
            headers.value = JSON.stringify(settings.ai.headers || {}, null, 2)
            bindJsonField(headers, 'headers')
            body.appendChild(field('额外请求头（JSON 对象）', headers))
            const extra = el('textarea', 'pr-textarea')
            extra.rows = 3
            extra.value = JSON.stringify(settings.ai.extraBody || {}, null, 2)
            bindJsonField(extra, 'extraBody')
            body.appendChild(field('附加请求体（JSON 对象）', extra))
            const msg = el('div', 'pr-settings-msg' + (state.advancedMsg.error ? ' error' : ''), state.advancedMsg.text)
            msg.id = 'advancedMsg'
            body.appendChild(msg)
        }))

        if (scrollNode) scrollNode.scrollTop = scrollTop
        if (state.settingsFocusAi) {
            state.settingsFocusAi = false
            const target = root.querySelector('[data-section="ai"]')
            if (target) {
                state.settingsOpen.ai = true
                target.open = true
                if (typeof target.scrollIntoView === 'function') target.scrollIntoView()
            }
        }
    }

    // WPS 侧栏不显示原生 datalist 建议层，模型列表改为自绘下拉
    function buildModelPicker(provider) {
        const row = el('div', 'pr-field')
        row.appendChild(el('label', '', '模型'))
        const box = el('div', 'pr-model-box')
        const fieldWrap = el('div', 'pr-model-field')
        const input = el('input', 'pr-input')
        input.id = 'aiModel'
        input.value = provider.model || ''
        input.setAttribute('autocomplete', 'off')
        const toggle = button('▾', 'pr-model-toggle')
        toggle.title = '选择模型'
        const fetchBtn = button('获取模型', 'pr-btn')
        fetchBtn.addEventListener('click', fetchModels)
        const panel = el('div', 'pr-model-list')
        panel.hidden = true
        let models = (provider.models || []).slice()
        let keyword = ''

        const renderOptions = function () {
            panel.textContent = ''
            let count = 0
            for (let i = 0; i < models.length; i++) {
                const id = models[i]
                if (keyword && id.toLowerCase().indexOf(keyword) < 0) continue
                const option = button(id, 'pr-model-option')
                option.addEventListener('click', function () { pick(id) })
                panel.appendChild(option)
                count++
            }
            if (!count) panel.appendChild(el('div', 'pr-model-empty', '没有匹配的模型'))
        }
        const onOutside = function (event) {
            if (!row.contains(event.target)) close()
        }
        function close() {
            panel.hidden = true
            toggle.textContent = '▾'
            document.removeEventListener('mousedown', onOutside)
        }
        function open() {
            if (!models.length) return
            keyword = ''
            renderOptions()
            panel.hidden = false
            toggle.textContent = '▴'
            document.addEventListener('mousedown', onOutside)
        }
        function pick(id) {
            input.value = id
            close()
            input.dispatchEvent(new Event('change'))
        }
        const setModels = function (list) {
            models = (list || []).slice()
            toggle.hidden = !models.length
            if (!models.length) close()
        }

        toggle.hidden = !models.length
        toggle.addEventListener('click', function () {
            if (panel.hidden) open()
            else close()
        })
        input.addEventListener('focus', open)
        input.addEventListener('input', function () {
            if (panel.hidden) return
            keyword = String(input.value || '').trim().toLowerCase()
            renderOptions()
        })
        bindText(input, function () { saveProviderFromForm(); noteAiSettingsChanged() })

        fieldWrap.appendChild(input)
        fieldWrap.appendChild(toggle)
        box.appendChild(fieldWrap)
        box.appendChild(fetchBtn)
        box.appendChild(panel)
        row.appendChild(box)
        state.modelPicker = { providerId: provider.id, setModels: setModels, open: open, close: close }
        return row
    }

    function bindJsonField(textarea, key) {
        const commit = function () {
            try {
                const text = String(textarea.value || '').trim()
                let value = {}
                if (text) value = JSON.parse(text)
                if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('需要 JSON 对象')
                saveProofSettings(function (pr) {
                    if (key === 'headers') pr.ai.headers = value
                    else pr.ai.extraBody = value
                })
                setAdvancedMsg('已保存', false)
            } catch (e) {
                setAdvancedMsg((e && e.message) || 'JSON 格式不正确', true)
            }
        }
        textarea.addEventListener('change', commit)
        textarea.addEventListener('blur', commit)
    }

    function promptOverlayClose() {
        if (!state.promptOverlay) return
        const node = state.promptOverlay.node
        if (node && node.parentNode) node.parentNode.removeChild(node)
        state.promptOverlay = null
    }

    function openPromptEditor(key, title) {
        promptOverlayClose()
        const settings = readSettings()
        const prompts = settings.ai.prompts || {}
        const overlay = el('div', 'pr-overlay')
        const card = el('div', 'pr-overlay-card')
        const head = el('div', 'pr-overlay-head')
        head.appendChild(el('strong', '', title))
        const close = button('×', 'pr-text-btn')
        close.addEventListener('click', promptOverlayClose)
        head.appendChild(close)
        card.appendChild(head)
        const body = el('div', 'pr-overlay-body')
        const area = el('textarea', 'pr-textarea')
        area.value = prompts[key] || ''
        area.placeholder = (PR.DEFAULT_PROMPTS && PR.DEFAULT_PROMPTS[key]) || ''
        body.appendChild(area)
        const msg = el('div', 'pr-settings-msg', '')
        body.appendChild(msg)
        card.appendChild(body)
        const foot = el('div', 'pr-overlay-foot')
        const actions = el('span')
        const reset = button('恢复默认', 'pr-btn')
        reset.addEventListener('click', function () {
            saveProofSettings(function (pr) { pr.ai.prompts[key] = '' })
            noteAiSettingsChanged()
            area.value = ''
            msg.textContent = '已恢复默认'
            msg.className = 'pr-settings-msg'
        })
        const save = button('保存', 'pr-btn pr-btn-primary')
        save.addEventListener('click', function () {
            const value = String(area.value || '').trim()
            saveProofSettings(function (pr) { pr.ai.prompts[key] = value })
            noteAiSettingsChanged()
            promptOverlayClose()
            renderSettings()
        })
        actions.appendChild(reset)
        actions.appendChild(save)
        foot.appendChild(actions)
        card.appendChild(foot)
        overlay.appendChild(card)
        $('app').appendChild(overlay)
        state.promptOverlay = { node: overlay, key: key }
        if (typeof area.focus === 'function') area.focus()
    }

    function currentProviderForm(forceId) {
        const picked = pickedProvider()
        const base = picked.provider || {}
        const idNode = $('aiProvider')
        const id = forceId || (idNode ? idNode.value : base.id)
        if (!id) return null
        let name = base.name
        let protocol = $('aiProtocol') ? $('aiProtocol').value : base.protocol
        let baseUrl = $('aiBaseUrl') ? $('aiBaseUrl').value.trim() : base.baseUrl
        let model = $('aiModel') ? $('aiModel').value.trim() : base.model
        let apiKey = $('aiKey') ? $('aiKey').value : base.apiKey
        return Ai.normalizeProvider({
            id: id,
            name: name,
            protocol: protocol,
            baseUrl: baseUrl,
            model: model,
            apiKey: apiKey,
            models: base.models || [],
            lastModel: base.lastModel || '',
            requiresKey: base.requiresKey,
            headers: base.headers || {},
            temperature: base.temperature,
            maxTokens: base.maxTokens,
            extraBody: base.extraBody || {}
        })
    }

    function saveProviderFromForm(forceId) {
        const draft = currentProviderForm(forceId)
        if (!draft) return null
        saveProofSettings(function (pr) {
            pr.ai.providerId = draft.id
            const list = pr.ai.providers || (pr.ai.providers = [])
            let index = -1
            for (let i = 0; i < list.length; i++) {
                if (list[i] && list[i].id === draft.id) { index = i; break }
            }
            if (index >= 0) list[index] = draft
            else list.push(draft)
        })
        return draft
    }

    function noteAiSettingsChanged() {
        const next = aiSignature()
        const changed = !!state.ai.signature && next !== state.ai.signature
        let stale = 0
        if (changed) {
            if (state.ai.running) {
                abortAi(false)
                setBanner('AI 设置已变更，已停止当前 AI 校对。', 'info')
            }
            stale = staleOpenAi('AI 设置已变更')
            if (stale) {
                setBanner(stale + ' 条 AI 建议已失效，重新校对可恢复。', 'info', '重新校对', function () { recheck() })
                saveCacheSoon()
                renderAiRow()
            }
        }
        state.ai.signature = next
        refreshAiConfiguration()
    }

    function staleOpenAi(reason) {
        let count = 0
        for (let i = 0; i < state.issues.length; i++) {
            const issue = state.issues[i]
            if (issue.status === 'open' && issue.source === 'ai') {
                issue.status = 'stale'
                issue.staleReason = reason || '已失效'
                count++
            }
        }
        return count
    }

    function refreshAiConfiguration() {
        if (!aiConfigured()) {
            state.ai.enabled = false
            if (state.ai.running) abortAi(false)
        }
        renderAiRow()
    }

    async function fetchModels() {
        saveProviderFromForm()
        noteAiSettingsChanged()
        const provider = currentProviderForm()
        if (!provider || !provider.baseUrl) {
            setAiMsg('请先填写 Base URL。', true)
            return
        }
        setAiMsg('正在获取模型…', false)
        try {
            const models = await Ai.listModels(provider, aiSettings())
            saveProofSettings(function (pr) {
                const list = pr.ai.providers || (pr.ai.providers = [])
                let index = -1
                for (let i = 0; i < list.length; i++) {
                    if (list[i] && list[i].id === provider.id) { index = i; break }
                }
                const saved = Ai.normalizeProvider(Object.assign({}, provider, { models: models }))
                if (index >= 0) list[index] = saved
                else list.push(saved)
            })
            state.settings = PR.getSettings()
            const picker = state.modelPicker
            if (picker && picker.providerId === provider.id) {
                picker.setModels(models)
                picker.open()
            }
            setAiMsg(models.length ? '已获取 ' + models.length + ' 个模型，可从下拉选择。' : '服务商没有返回模型列表。', false)
        } catch (err) {
            setAiMsg((err && err.message) || '获取模型失败', true)
        }
    }

    async function testConnection() {
        saveProviderFromForm()
        noteAiSettingsChanged()
        const provider = currentProviderForm()
        if (!provider) return
        if (!Ai.isConfigured(provider)) {
            setAiMsg('请先补全 Base URL、模型和 API Key。', true)
            return
        }
        setAiMsg('正在测试连接…', false)
        try {
            const result = await Ai.testConnection(provider, aiSettings())
            setAiMsg('连接成功' + (result.text ? '：' + result.text : ''), false)
        } catch (err) {
            setAiMsg((err && err.message) || '连接失败', true)
        }
    }

    function scheduleBaseRecompute() {
        if (state.rescanTimer) {
            try { clearTimeout(state.rescanTimer) } catch (e) { }
        }
        state.rescanTimer = setTimeout(function () {
            state.rescanTimer = null
            baseRecompute()
        }, 500)
    }

    function scheduleReload() {
        if (state.reloadTimer) {
            try { clearTimeout(state.reloadTimer) } catch (e) { }
        }
        state.reloadTimer = setTimeout(function () {
            state.reloadTimer = null
            reloadDocument(false)
        }, 300)
    }

    function baseRecompute() {
        if (state.loading || state.applying || !state.docKey) return
        try {
            const settings = readSettings()
            const read = PR.readParagraphs({ includeTables: settings.includeTables })
            const next = read.paragraphs
            const result = Proof.reconcile({ paragraphs: state.paragraphs, issues: state.issues }, next, configOf(settings), { full: true })
            state.paragraphs = next
            state.issues = result.issues
            state.meta = read.meta
            state.fingerprint = PR.fingerprintOf(next, 'all')
            state.lastExtractAt = Date.now()
            refreshAutoUpdate(read.meta)
            saveCacheSoon()
            renderAll()
            if (read.meta.source === 'com' || Number(read.meta.totalParagraphs) > 1500) {
                autoUpdateBanner()
            } else if (result.stats && result.stats.stale) {
                setBanner(result.stats.stale + ' 条 AI 建议已失效，重新校对可恢复。', 'info', '重新校对', function () { recheck() })
            }
        } catch (err) {
            GwApi.showError(err, '校对设置')
        }
    }

    function heavyReadReason(meta) {
        const data = meta || state.meta || {}
        if (data.source === 'com') return 'com'
        if (Number(data.totalParagraphs) > 1500) return 'paragraphs'
        if (Number(data.readMs) > HEAVY_READ_MS || Number(data.xmlBytes) > HEAVY_XML_BYTES) return 'large'
        return ''
    }

    function refreshAutoUpdate(meta) {
        state.autoUpdate = !heavyReadReason(meta)
    }

    function autoUpdateBanner() {
        const reason = heavyReadReason(state.meta)
        if (reason === 'com') {
            setBanner('已降级为兼容模式，已关闭自动更新，请手动重新校对。', 'info', '重新校对', function () { recheck() })
        } else if (reason === 'paragraphs') {
            setBanner('文档段落较多，已关闭自动更新，请手动重新校对。', 'info', '重新校对', function () { recheck() })
        } else if (reason === 'large') {
            setBanner('文档较大，已关闭自动更新，请手动重新校对。', 'info', '重新校对', function () { recheck() })
        }
    }

    function loadDocument(options) {
        const opts = options || {}
        if (state.loading) return
        state.loading = true
        try {
            const key = opts.docKey || GwApi.getDocKey()
            if (!key) {
                state.docKey = ''
                state.meta = null
                state.paragraphs = []
                state.issues = []
                state.fingerprint = ''
                state.loading = false
                setBanner('未找到打开的文档。', 'warn')
                renderAll()
                return
            }
            state.docKey = key
            const settings = readSettings()
            const read = PR.readParagraphs({ includeTables: settings.includeTables })
            state.meta = read.meta
            const scoped = read.paragraphs
            const fingerprint = PR.fingerprintOf(scoped, 'all')
            const baseSig = baseSignature()
            state.paragraphs = scoped
            state.issues = []
            state.fingerprint = fingerprint
            state.autoUpdate = true
            state.ai.signature = aiSignature()

            let restored = false
            let stale = 0
            if (opts.clearResults !== true) {
                const cache = PR.loadCache(key)
                if (cache && cache.scope === 'all' && cache.includeTables === settings.includeTables &&
                    cache.fingerprint === fingerprint && cache.baseSig === baseSig &&
                    validCachedIssues(cache.issues)) {
                    state.issues = cache.issues
                    restored = true
                    if (cache.aiSig && cache.aiSig !== state.ai.signature) {
                        stale = staleOpenAi('AI 设置已变更')
                    }
                }
            }
            if (!restored) {
                const result = Proof.reconcile([], scoped, configOf(settings), { full: true })
                state.issues = result.issues
            }

            state.lastExtractAt = Date.now()
            refreshAutoUpdate(read.meta)
            state.loading = false
            if (read.meta.protected) {
                setBanner('文档受保护，只能查看校对结果，无法直接修正。', 'warn')
            } else if (!state.autoUpdate) {
                autoUpdateBanner()
            } else if (stale) {
                setBanner(stale + ' 条 AI 建议已失效，重新校对可恢复。', 'info', '重新校对', function () { recheck() })
            } else {
                hideBanner()
            }
            renderAll()
            saveCacheSoon()
            if (state.ai.enabled && aiConfigured() && !stale && (!restored || !hasOpenAi())) {
                if (opts.autoAi !== false) startAi()
            }
        } catch (err) {
            state.loading = false
            GwApi.showError(err, '校对')
        }
    }

    function reloadDocument(autoAi) {
        if (state.loading) return
        abortAi(false)
        loadDocument({
            clearResults: true,
            autoAi: autoAi
        })
        if (autoAi === false && state.ai.enabled) {
            setBanner('校对设置已更新，AI 建议请重新校对。', 'info', '重新校对', function () { recheck() })
        }
    }

    function saveCacheNow() {
        if (!state.docKey) return
        try {
            const settings = readSettings()
            PR.saveCache(state.docKey, {
                at: Date.now(),
                scope: 'all',
                includeTables: settings.includeTables,
                fingerprint: PR.fingerprintOf(state.paragraphs, 'all'),
                baseSig: baseSignature(),
                aiSig: state.ai.signature,
                paragraphs: state.paragraphs,
                meta: state.meta,
                issues: state.issues
            })
        } catch (e) { }
    }

    function saveCacheSoon() {
        if (state.cacheTimer) {
            try { clearTimeout(state.cacheTimer) } catch (e) { }
        }
        state.cacheTimer = setTimeout(function () {
            state.cacheTimer = null
            saveCacheNow()
        }, 300)
    }

    function syncAfterWrite() {
        state.lastApplyAt = Date.now()
        state.chat.selectionSig = ''
        try {
            const settings = readSettings()
            const read = PR.readParagraphs({ includeTables: settings.includeTables })
            const next = read.paragraphs
            const result = Proof.reconcile({ paragraphs: state.paragraphs, issues: state.issues }, next, configOf(settings), {})
            state.paragraphs = next
            state.issues = result.issues
            state.meta = read.meta
            state.fingerprint = PR.fingerprintOf(next, 'all')
            state.lastExtractAt = Date.now()
            refreshAutoUpdate(read.meta)
            saveCacheSoon()
            renderAll()
            if (!state.autoUpdate) autoUpdateBanner()
            else if (result.stats && result.stats.stale) {
                setBanner(result.stats.stale + ' 条 AI 建议已失效，重新校对可恢复。', 'info', '重新校对', function () { recheck() })
            }
        } catch (err) {
            GwApi.showError(err, '校对')
        }
    }

    function scheduleExtract() {
        if (state.changeTimer) {
            try { clearTimeout(state.changeTimer) } catch (e) { }
        }
        const now = Date.now()
        let due = now + CHANGE_DEBOUNCE
        if (state.lastExtractAt && due < state.lastExtractAt + MIN_EXTRACT_INTERVAL) {
            due = state.lastExtractAt + MIN_EXTRACT_INTERVAL
        }
        state.changeTimer = setTimeout(function () {
            state.changeTimer = null
            runExtract()
        }, Math.max(0, due - now))
    }

    function formattingBusy() {
        try {
            if (global.GwRules && typeof global.GwRules.isFormatRunning === 'function' &&
                global.GwRules.isFormatRunning()) return true
            if (global.GwCompile && typeof global.GwCompile.isRunning === 'function' &&
                global.GwCompile.isRunning()) return true
        } catch (e) { }
        return false
    }

    function runExtract() {
        if (state.applying || state.hidden || state.loading) return
        if (state.view !== 'result') return
        if (!state.autoUpdate || !state.docKey) return
        if (formattingBusy()) {
            scheduleExtract()
            return
        }
        if (Date.now() - state.lastApplyAt < SELF_WRITE_GUARD) {
            scheduleExtract()
            return
        }
        try {
            const settings = readSettings()
            const read = PR.readParagraphs({ includeTables: settings.includeTables })
            state.lastExtractAt = Date.now()
            const next = read.paragraphs
            const previous = state.paragraphs
            const previousMap = {}
            for (let i = 0; i < previous.length; i++) previousMap[previous[i].para] = previous[i]
            let dirty = 0
            for (let i = 0; i < next.length; i++) {
                const item = next[i]
                const old = previousMap[item.para]
                if (!old || old.hash !== item.hash) dirty++
            }
            const structural = next.length !== previous.length
            state.meta = read.meta
            refreshAutoUpdate(read.meta)
            if (!state.autoUpdate) {
                autoUpdateBanner()
                return
            }
            if (!dirty && !structural) return
            const full = structural || dirty > next.length * 0.3
            const result = Proof.reconcile({ paragraphs: previous, issues: state.issues }, next, configOf(settings), full ? { full: true } : {})
            state.paragraphs = next
            state.issues = result.issues
            state.fingerprint = PR.fingerprintOf(next, 'all')
            saveCacheSoon()
            renderAll()
            if (result.stats && result.stats.stale) {
                setBanner(result.stats.stale + ' 条 AI 建议已失效，重新校对可恢复。', 'info', '重新校对', function () { recheck() })
            }
        } catch (err) {
            setBanner('读取文档变化失败：' + ((err && err.message) || err), 'warn')
        }
    }

    function recheck() {
        if (state.loading || state.applying || !state.docKey) return
        abortAi(false)
        try {
            const settings = readSettings()
            const read = PR.readParagraphs({ includeTables: settings.includeTables })
            const next = read.paragraphs
            const result = Proof.reconcile({ paragraphs: state.paragraphs, issues: state.issues }, next, configOf(settings), { full: true })
            state.paragraphs = next
            state.issues = result.issues
            state.meta = read.meta
            state.fingerprint = PR.fingerprintOf(next, 'all')
            state.lastExtractAt = Date.now()
            state.autoUpdate = true
            refreshAutoUpdate(read.meta)
            PR.clearCache(state.docKey)
            saveCacheSoon()
            renderAll()
            if (read.meta.protected) {
                setBanner('文档受保护，只能查看校对结果，无法直接修正。', 'warn')
            } else if (!state.autoUpdate) {
                autoUpdateBanner()
            } else if (result.stats && result.stats.stale) {
                setBanner(result.stats.stale + ' 条 AI 建议已失效，重新校对可恢复。', 'info', '重新校对', function () { recheck() })
            } else {
                hideBanner()
            }
            if (state.ai.enabled && aiConfigured()) startAi()
        } catch (err) {
            GwApi.showError(err, '校对')
        }
    }

    function applyIssue(issue) {
        if (!issue || state.applying) return
        if (state.meta && state.meta.protected) {
            GwApi.notify('文档受保护，无法修改')
            return
        }
        state.applying = true
        try {
            PR.applySingle(issue, {
                mode: readSettings().applyMode,
                name: '校对修正',
                issues: state.issues
            })
            state.lastApplyAt = Date.now()
            syncAfterWrite()
        } catch (err) {
            GwApi.showError(err, '校对')
        } finally {
            state.applying = false
        }
    }

    function undoIssue(issue) {
        if (!issue || state.applying) return
        if (state.meta && state.meta.protected) {
            GwApi.notify('文档受保护，无法修改')
            return
        }
        state.applying = true
        try {
            PR.undoIssue(issue, state.issues)
            state.lastApplyAt = Date.now()
            syncAfterWrite()
        } catch (err) {
            GwApi.showError(err, '撤回校对修正')
        } finally {
            state.applying = false
        }
    }

    function ignoreIssue(issue) {
        if (!issue) return
        issue.status = 'ignored'
        issue.ignoredAt = Date.now()
        if (issue.folded) {
            for (let i = 0; i < state.issues.length; i++) {
                const other = state.issues[i]
                if (other.foldedBy === issue.id && other.status === 'open') other.foldedBy = ''
            }
            issue.folded = 0
        }
        saveCacheSoon()
        renderAll()
    }

    function restoreIssue(issue) {
        if (!issue) return
        let matched = null
        for (let i = 0; i < state.paragraphs.length; i++) {
            if (state.paragraphs[i].para === issue.para) {
                matched = state.paragraphs[i]
                break
            }
        }
        if (!matched || (issue.paraHash && matched.hash !== issue.paraHash)) {
            GwApi.notify('原文已变化，无法恢复该条')
            return
        }
        issue.status = 'open'
        issue.ignoredAt = 0
        saveCacheSoon()
        renderAll()
    }

    function fixAll() {
        if (state.applying) return
        if (state.meta && state.meta.protected) {
            GwApi.notify('文档受保护，无法修改')
            return
        }
        const settings = readSettings()
        const list = fixableIssues()
        if (!list.length) {
            GwApi.notify('没有可一键修正的条目')
            return
        }
        const counts = Proof.countByType(list)
        let detail = '错别字 ' + counts.typo + ' · 标点 ' + counts.punct + ' · 格式 ' + counts.format
        if (counts.spacing) detail += ' · 中英文空格 ' + counts.spacing
        if (counts.ai) detail += ' · AI ' + counts.ai
        const message = '将修正 ' + list.length + ' 条（' + detail + '）。\n校对修正方式：' +
            (MODE_LABEL[settings.applyMode] || MODE_LABEL.direct) + '。\n是否继续？'
        if (!global.confirm(message)) return
        state.applying = true
        try {
            const summary = PR.applyIssues(state.issues, {
                mode: settings.applyMode,
                name: '校对修正',
                highConfidenceOnly: settings.batchHighConfidenceOnly === true
            })
            state.lastApplyAt = Date.now()
            if (summary.applied.length) syncAfterWrite()
            else renderAll()
            if (summary.failed.length) {
                GwApi.showError(new Error('有 ' + summary.failed.length + ' 条未能修正：' + summary.failed[0].error), '校对')
            } else if (!summary.applied.length && summary.skipped) {
                GwApi.notify('没有可一键修正的条目')
            }
        } catch (err) {
            GwApi.showError(err, '校对')
        } finally {
            state.applying = false
        }
    }

    function whitelistIssue(issue) {
        const word = String(issue && issue.original || '').trim()
        if (!word) {
            GwApi.notify('该条没有可加入白名单的原文')
            return
        }
        saveProofSettings(function (pr) {
            if (!Array.isArray(pr.whitelist)) pr.whitelist = []
            if (pr.whitelist.indexOf(word) < 0) pr.whitelist.push(word)
        })
        scheduleBaseRecompute()
        GwApi.notify('已加入白名单：' + word)
    }

    function disableRule(issue) {
        if (!issue || !issue.ruleId || issue.ruleId === 'ai') return
        saveProofSettings(function (pr) {
            if (!Array.isArray(pr.disabledRules)) pr.disabledRules = []
            if (pr.disabledRules.indexOf(issue.ruleId) < 0) pr.disabledRules.push(issue.ruleId)
        })
        scheduleBaseRecompute()
        GwApi.notify('已停用规则：' + issue.ruleId)
    }

    function attachIssueActions() {
        const list = $('issueList')
        if (!list) return
        list.addEventListener('click', function (event) {
            const target = event.target.closest('[data-action]')
            if (!target || !list.contains(target)) return
            const action = target.getAttribute('data-action')
            if (action === 'filter-type') return
            if (action === 'more') {
                const card = target.closest('.pr-card')
                if (card) {
                    const more = card.querySelector('.pr-more')
                    if (more) more.classList.toggle('hidden')
                }
                return
            }
            const issue = findIssue(target.getAttribute('data-id'))
            if (!issue) return
            if (action === 'locate') {
                if (!PR.locateInDocument(issue)) GwApi.notify('无法定位，原文可能已变化')
            } else if (action === 'fix') {
                applyIssue(issue)
            } else if (action === 'undo') {
                undoIssue(issue)
            } else if (action === 'ignore') {
                ignoreIssue(issue)
            } else if (action === 'restore') {
                restoreIssue(issue)
            } else if (action === 'whitelist') {
                whitelistIssue(issue)
            } else if (action === 'disable-rule') {
                disableRule(issue)
            } else if (action === 'copy-reason') {
                copyText(issue.reason || '')
            }
        })
    }

    function attachTypeChips() {
        const chips = $('typeChips')
        if (!chips) return
        chips.addEventListener('click', function (event) {
            const target = event.target.closest('[data-type]')
            if (!target) return
            state.typeFilter = target.getAttribute('data-type') || 'all'
            renderResult()
        })
    }

    function attachStatusTabs() {
        const tabs = $('statusTabs')
        if (!tabs) return
        tabs.addEventListener('click', function (event) {
            const target = event.target.closest('button[data-status]')
            if (!target) return
            state.statusTab = target.getAttribute('data-status')
            if (state.statusTab !== 'open') state.typeFilter = 'all'
            renderResult()
        })
    }

    function abortAi(showMessage) {
        state.ai.runId++
        if (state.ai.abort) {
            try { state.ai.abort.abort() } catch (e) { }
        }
        state.ai.abort = null
        state.ai.running = false
        state.ai.done = 0
        state.ai.total = 0
        renderAiRow()
        if (showMessage) setBanner('已取消 AI 校对。', 'info')
    }

    function mergeAiBatch(batch, issues) {
        if (!batch || !batch.length) return
        const current = {}
        for (let i = 0; i < state.paragraphs.length; i++) current[state.paragraphs[i].para] = state.paragraphs[i]
        const valid = []
        const allowed = {}
        for (let i = 0; i < batch.length; i++) {
            const item = batch[i]
            const now = current[item.para]
            if (now && now.hash === item.hash && now.text === item.text) {
                valid.push(now)
                allowed[now.para] = true
            }
        }
        if (!valid.length) return
        const filtered = (issues || []).filter(function (issue) { return allowed[issue.para] })
        state.issues = state.issues.filter(function (issue) {
            return !(issue.status === 'stale' && allowed[issue.para])
        })
        state.issues = Proof.withAiIssues(state.issues, filtered, valid)
        saveCacheSoon()
        renderResult()
        renderAiRow()
        renderFooter()
    }

    async function startAi() {
        if (state.ai.running) return
        const ai = aiSettings()
        if (!PR.isAiConfigured(ai)) {
            state.ai.enabled = false
            renderAiRow()
            return
        }
        if (!state.paragraphs.length) {
            setBanner('没有可发送给 AI 的段落。', 'info')
            return
        }
        const picked = PR.getAiProvider(ai)
        const provider = picked.provider
        let sendChars = 0
        for (let i = 0; i < state.paragraphs.length; i++) {
            sendChars += String(state.paragraphs[i].text || '').length
        }
        if (!PR.confirmAiSend({
            provider: provider,
            scope: '当前校对范围',
            paragraphs: state.paragraphs.length,
            chars: sendChars,
            mode: 'proofread'
        })) {
            state.ai.enabled = false
            renderAiRow()
            return
        }
        if (!ai.noticeAccepted) saveProofSettings(function (pr) { pr.ai.noticeAccepted = true })
        const runId = ++state.ai.runId
        const controller = makeAbortController()
        state.ai.abort = controller
        state.ai.running = true
        state.ai.done = 0
        state.ai.total = 0
        state.ai.signature = aiSignature()
        renderAiRow()
        setBanner('AI 校对中…', 'info')
        let result = null
        try {
            result = await PR.runAi(state.paragraphs, {
                mode: 'proofread',
                aiSettings: ai,
                provider: provider,
                signal: controller.signal,
                onProgress: function (progress) {
                    if (runId !== state.ai.runId) return
                    state.ai.done = progress.done
                    state.ai.total = progress.total
                    if (!progress.error) mergeAiBatch(progress.batch, progress.issues)
                    setBanner('AI 校对中 ' + progress.done + '/' + progress.total, 'info')
                    renderAiRow()
                }
            })
        } catch (err) {
            if (runId === state.ai.runId) {
                setBanner('AI 校对失败：' + ((err && err.message) || err), 'warn', '打开设置', function () { setView('settings') })
            }
        } finally {
            if (runId === state.ai.runId) {
                state.ai.running = false
                state.ai.abort = null
                renderAiRow()
                renderAll()
                saveCacheSoon()
                if (result) {
                    if (result.canceled) {
                        setBanner('已取消 AI 校对。', 'info')
                    } else if (result.errors && result.errors.length) {
                        const first = result.errors[0]
                        const needSettings = first.kind === 'auth' || first.kind === 'notfound' ||
                            first.kind === 'badrequest' || first.kind === 'config'
                        setBanner(first.message || 'AI 校对失败', needSettings ? 'warn' : 'info',
                            needSettings ? '打开设置' : null,
                            needSettings ? function () { setView('settings') } : null)
                    } else if (!result.requestCount) {
                        setBanner('没有可发送给 AI 的段落（含图片、换行或过长）。', 'info')
                    } else if (result.skipped && result.skipped.length) {
                        setBanner('已跳过 ' + result.skipped.length + ' 个无法发送的段落。', 'info')
                    } else {
                        hideBanner()
                    }
                }
            }
        }
    }

    function abortChat() {
        state.chat.runId++
        if (state.chat.abort) {
            try { state.chat.abort.abort() } catch (e) { }
        }
        state.chat.abort = null
        state.chat.sending = false
        for (let i = 0; i < state.chat.messages.length; i++) {
            const message = state.chat.messages[i]
            if (message.pending) {
                message.pending = false
                message.canceled = true
                message.content = '（已取消）'
            }
        }
    }

    function renderChat() {
        const messages = $('chatMessages')
        const empty = $('chatEmpty')
        const composer = document.querySelector('.pr-chat-composer')
        const toolbar = $('chatToolbar')
        const clear = $('btnClearChat')
        if (!messages) return
        closeChatFloating()
        renderChatOptionLabels()
        const configured = aiConfigured()
        messages.textContent = ''
        if (composer) composer.classList.toggle('hidden', !configured)
        if (!configured) {
            if (toolbar) toolbar.classList.add('hidden')
            messages.classList.add('hidden')
            if (clear) clear.disabled = false
            if (empty) {
                empty.textContent = ''
                empty.classList.remove('hidden')
                empty.appendChild(el('div', 'pr-empty-title', '尚未配置 AI 渠道'))
                const go = button('去配置', 'pr-btn pr-btn-primary')
                go.addEventListener('click', function () {
                    state.settingsOpen.ai = true
                    state.settingsFocusAi = true
                    setView('settings')
                })
                empty.appendChild(go)
            }
            const bar = $('chatSelectionBar')
            if (bar) bar.classList.add('hidden')
            return
        }
        const hasMessages = state.chat.messages.length > 0
        messages.classList.toggle('hidden', !hasMessages)
        if (toolbar) toolbar.classList.toggle('hidden', !hasMessages)
        if (empty) {
            empty.classList.toggle('hidden', hasMessages)
            if (!hasMessages) {
                empty.textContent = ''
                empty.appendChild(el('div', 'pr-empty-title', 'AI 对话'))
                empty.appendChild(el('div', '', '输入问题，或先在文档中选中文字。'))
            }
        }
        for (let i = 0; i < state.chat.messages.length; i++) {
            messages.appendChild(buildChatMessage(state.chat.messages[i], i))
        }
        const send = $('btnChatSend')
        if (send) {
            send.disabled = state.chat.sending
            send.textContent = state.chat.sending ? '处理中…' : '发送'
            send.title = state.chat.sending ? '正在请求，可点停止取消' : 'Ctrl+Enter 发送'
        }
        const stop = $('btnChatStop')
        if (stop) stop.classList.toggle('hidden', !state.chat.sending)
        const contextButton = $('btnChatContext')
        if (contextButton) contextButton.disabled = state.chat.sending
        const reasoningButton = $('btnChatReasoning')
        if (reasoningButton) reasoningButton.disabled = state.chat.sending
        const rewrite = $('btnRewriteSelection')
        if (rewrite) rewrite.disabled = state.chat.sending
        if (clear) clear.disabled = state.chat.sending
        if (hasMessages) messages.scrollTop = messages.scrollHeight
    }

    function buildChatMessage(message, index) {
        const bubble = el('div', 'pr-msg ' + (message.role === 'user' ? 'user' : 'assistant'))
        bubble.setAttribute('data-msg-index', String(index))
        bubble.textContent = message.content || (message.pending ? '正在生成…' : '')
        if (message.rewriteEdits && message.rewriteEdits.length) {
            const list = el('div', 'pr-preview-list')
            for (let i = 0; i < message.rewriteEdits.length; i++) {
                const edit = message.rewriteEdits[i]
                const item = el('div', 'pr-preview-item', '第 ' + edit.para + ' 段\n原：' +
                    truncate(edit.beforeText, 120) + '\n改：' + truncate(edit.afterText, 120))
                list.appendChild(item)
            }
            bubble.appendChild(list)
        }
        if (message.role === 'assistant' && !message.pending) {
            const actions = el('div', 'pr-msg-actions')
            const copy = button('复制', 'pr-text-btn', null)
            copy.setAttribute('data-chat-action', 'copy')
            copy.setAttribute('data-index', String(index))
            actions.appendChild(copy)
            if (!message.error && !message.canceled) {
                if (message.rewriteEdits && message.rewriteEdits.length) {
                    const apply = button('应用改写', 'pr-text-btn', null)
                    apply.setAttribute('data-chat-action', 'apply-rewrite')
                    apply.setAttribute('data-index', String(index))
                    const cancel = button('取消', 'pr-text-btn', null)
                    cancel.setAttribute('data-chat-action', 'cancel-rewrite')
                    cancel.setAttribute('data-index', String(index))
                    actions.appendChild(apply)
                    actions.appendChild(cancel)
                } else {
                    if (message.anchor && !message.anchor.multi && message.anchor.original) {
                        if (message.replaced) {
                            const undo = button('撤回替换', 'pr-text-btn', null)
                            undo.setAttribute('data-chat-action', 'undo-replace')
                            undo.setAttribute('data-index', String(index))
                            actions.appendChild(undo)
                        } else {
                            const replace = button('替换选区', 'pr-text-btn', null)
                            replace.setAttribute('data-chat-action', 'replace-selection')
                            replace.setAttribute('data-index', String(index))
                            actions.appendChild(replace)
                        }
                    }
                    const insert = button('插入光标', 'pr-text-btn', null)
                    insert.setAttribute('data-chat-action', 'insert')
                    insert.setAttribute('data-index', String(index))
                    actions.appendChild(insert)
                }
            }
            bubble.appendChild(actions)
        }
        let status = message.status || ''
        if (message.selectionText) status = (status ? status + ' · ' : '') + '已附带选中内容 ' + message.selectionText.length + ' 字'
        if (status) bubble.appendChild(el('div', 'pr-msg-status', status))
        return bubble
    }

    function refreshChatSelection() {
        const bar = $('chatSelectionBar')
        const info = $('chatSelectionInfo')
        const rewrite = $('btnRewriteSelection')
        if (!bar) return
        const active = aiConfigured() && state.view === 'chat' && !state.hidden
        if (!active) {
            state.chat.selectionText = ''
            state.chat.selectionCount = 0
            state.chat.selectionSig = ''
            bar.classList.add('hidden')
            if (info) info.textContent = ''
            if (rewrite) rewrite.classList.add('hidden')
            return
        }
        let sig = null
        if (typeof GwApi.getSelection === 'function') {
            try {
                const sel = GwApi.getSelection()
                if (!sel || Number(sel.End) <= Number(sel.Start)) sig = ''
                else sig = String(sel.Start) + ':' + String(sel.End)
            } catch (e) { sig = null }
        }
        if (sig === '') {
            state.chat.selectionText = ''
            state.chat.selectionCount = 0
            state.chat.selectionSig = ''
            bar.classList.add('hidden')
            if (info) info.textContent = ''
            if (rewrite) rewrite.classList.add('hidden')
            return
        }
        if (sig !== null && sig === state.chat.selectionSig && state.chat.selectionText) {
            const cachedCount = state.chat.selectionCount
            bar.classList.remove('hidden')
            if (info) {
                info.textContent = '已选中 ' + (cachedCount ? cachedCount + ' 段 · ' : '') +
                    state.chat.selectionText.length + ' 字'
            }
            if (rewrite) {
                rewrite.classList.remove('hidden')
                rewrite.disabled = state.chat.sending
            }
            return
        }
        let text = ''
        try { text = PR.getSelectionText() } catch (e) { text = '' }
        const changed = text !== state.chat.selectionText
        state.chat.selectionSig = sig !== null ? sig : ''
        state.chat.selectionText = text
        if (!text) {
            state.chat.selectionCount = 0
            bar.classList.add('hidden')
            if (info) info.textContent = ''
            if (rewrite) rewrite.classList.add('hidden')
            return
        }
        let count = state.chat.selectionCount
        if (changed || !count) {
            count = 0
            const set = scopeSelectionSet()
            if (set) count = Object.keys(set).length
        }
        state.chat.selectionCount = count
        bar.classList.remove('hidden')
        if (info) info.textContent = '已选中 ' + (count ? count + ' 段 · ' : '') + text.length + ' 字'
        if (rewrite) {
            rewrite.classList.remove('hidden')
            rewrite.disabled = state.chat.sending
        }
    }

    function startSelectionTimer() {
        stopSelectionTimer()
        state.selectionTimer = setInterval(refreshChatSelection, 1500)
    }

    function stopSelectionTimer() {
        if (state.selectionTimer) {
            try { clearInterval(state.selectionTimer) } catch (e) { }
            state.selectionTimer = null
        }
    }

    async function sendChat() {
        if (state.chat.sending) return
        const input = $('chatInput')
        const text = input ? input.value.trim() : ''
        if (!text) return
        const ai = aiSettings()
        if (!PR.isAiConfigured(ai)) {
            state.settingsOpen.ai = true
            state.settingsFocusAi = true
            setView('settings')
            return
        }
        const picked = PR.getAiProvider(ai)
        const provider = picked.provider
        let anchor = null
        let selectionText = ''
        try {
            anchor = PR.captureSelectionAnchor()
            selectionText = PR.getSelectionText()
        } catch (e) {
            anchor = null
            selectionText = ''
        }
        let apiContent = text
        if (selectionText) apiContent += '\n\n【选中内容】\n' + selectionText
        if (!PR.confirmAiSend({
            provider: provider,
            scope: selectionText ? '对话 + 选中内容' : '对话',
            paragraphs: selectionText ? 2 : 1,
            chars: apiContent.length,
            mode: 'chat'
        })) return
        const userMessage = {
            role: 'user',
            content: text,
            apiContent: apiContent,
            selectionText: selectionText
        }
        const pending = {
            role: 'assistant',
            content: '',
            pending: true,
            anchor: anchor
        }
        state.chat.messages.push(userMessage)
        state.chat.messages.push(pending)
        if (input) input.value = ''
        const history = []
        for (let i = 0; i < state.chat.messages.length; i++) {
            const message = state.chat.messages[i]
            if (message.role !== 'user' && message.role !== 'assistant') continue
            if (message.pending || message.error || message.canceled) continue
            const content = message.apiContent || message.content
            if (!content) continue
            history.push({ role: message.role, content: content })
        }
        const chatOptions = normalizedChatOptions()
        const contextLimits = PR.getChatContextLimits(chatOptions.context)
        const system = PR.renderPrompt(ai.prompts && ai.prompts.chat, PR.DEFAULT_PROMPTS.chat, {})
        const outputBudget = Number(ai.maxTokens) > 0 ? Number(ai.maxTokens)
            : Math.min(8192, Math.max(2048, (Number(ai.batchChars) || 1500) * 4))
        const historyBudget = Math.max(1024, contextLimits.tokens - outputBudget - PR.estimateTokens(system) - 512)
        const trimmed = PR.trimChatHistory(history, { maxTokens: historyBudget })
        const controller = makeAbortController()
        state.chat.abort = controller
        state.chat.sending = true
        const runId = ++state.chat.runId
        renderChat()
        try {
            const result = await Ai.chat(provider, ai, {
                messages: trimmed,
                system: system,
                reasoningEffort: chatOptions.reasoning,
                signal: controller.signal,
                expectText: true
            })
            if (runId !== state.chat.runId) return
            pending.pending = false
            pending.content = String(result.text || '').trim() || '（模型没有返回内容）'
            pending.apiContent = pending.content
            pending.usage = result.usage
            pending.status = result.finish === 'length' ? '输出可能被截断' : ''
        } catch (err) {
            if (runId !== state.chat.runId) return
            pending.pending = false
            if (controller.signal && controller.signal.aborted) {
                pending.canceled = true
                pending.content = '（已取消）'
            } else {
                pending.error = true
                pending.content = '请求失败：' + ((err && err.message) || err)
            }
        } finally {
            if (runId === state.chat.runId) {
                state.chat.sending = false
                state.chat.abort = null
                renderChat()
                refreshChatSelection()
            }
        }
    }

    function replaceChatSelection(message) {
        if (!message || !message.anchor || message.anchor.multi || !message.anchor.original) return
        if (state.chat.sending) return
        const settings = readSettings()
        state.applying = true
        try {
            const result = PR.replaceAnchored(message.anchor, message.content, { mode: settings.chat.applyMode })
            if (!result.ok) {
                GwApi.notify(result.reason || '无法替换选区')
            } else {
                message.replaced = true
                message.reverse = result.reverse
                message.commentText = result.commentText || ''
                message.commentPara = result.commentPara
                message.replaceMode = result.mode
                message.status = '已替换选区' + (result.commentAdded ? '，并添加批注' : '')
                state.lastApplyAt = Date.now()
                syncAfterWrite()
            }
        } catch (err) {
            GwApi.showError(err, '替换选区')
        } finally {
            state.applying = false
            renderChat()
        }
    }

    function undoChatReplace(message) {
        if (!message || !message.replaced || !message.reverse) return
        if (state.chat.sending) return
        state.applying = true
        try {
            if (message.replaceMode === 'comment' && message.commentText) {
                PR.deleteCommentByText(message.commentPara, message.commentText)
            }
            const result = PR.replaceAnchored(message.reverse, message.anchor.original, { mode: 'direct' })
            if (!result.ok) {
                GwApi.showError(new Error(result.reason || '无法撤回替换'), '撤回替换')
            } else {
                message.replaced = false
                message.status = '已撤回替换'
                state.lastApplyAt = Date.now()
                syncAfterWrite()
            }
        } catch (err) {
            GwApi.showError(err, '撤回替换')
        } finally {
            state.applying = false
            renderChat()
        }
    }

    function insertChatMessage(message) {
        if (!message || state.chat.sending) return
        try {
            const result = PR.insertAtCursor(message.content)
            if (!result.ok) {
                GwApi.notify(result.reason || '无法插入文本')
                return
            }
            message.status = '已插入到光标处'
            state.lastApplyAt = Date.now()
            syncAfterWrite()
        } catch (err) {
            GwApi.showError(err, '插入文本')
        } finally {
            renderChat()
        }
    }

    function applyRewriteMessage(message) {
        if (!message || !message.rewriteEdits || !message.rewriteEdits.length) return
        const settings = readSettings()
        const edits = message.rewriteEdits
        state.applying = true
        try {
            const summary = PR.applyParagraphEdits(edits, {
                mode: settings.chat.applyMode,
                name: '改写选中内容'
            })
            state.lastApplyAt = Date.now()
            message.rewriteEdits = null
            message.status = '已应用 ' + summary.applied + ' 段' +
                (summary.skipped ? '，跳过 ' + summary.skipped + ' 段' : '') +
                (summary.failed.length ? '，失败 ' + summary.failed.length + ' 段' : '')
            if (summary.applied) syncAfterWrite()
            if (summary.failed.length) {
                GwApi.showError(new Error('部分段落未能写入：' + summary.failed[0].reason), '改写')
            }
        } catch (err) {
            GwApi.showError(err, '改写')
        } finally {
            state.applying = false
            renderChat()
        }
    }

    async function rewriteSelection() {
        if (state.chat.sending) return
        const ai = aiSettings()
        if (!PR.isAiConfigured(ai)) {
            state.settingsOpen.ai = true
            state.settingsFocusAi = true
            setView('settings')
            return
        }
        const input = $('chatInput')
        const instruction = input ? input.value.trim() : ''
        if (!instruction) {
            GwApi.notify('请先在输入框填写改写要求')
            if (input) input.focus()
            return
        }
        const selectionSet = scopeSelectionSet()
        if (!selectionSet) {
            GwApi.notify('请先在文档中选中要改写的内容')
            return
        }
        const settings = readSettings()
        const read = PR.readParagraphs({ includeTables: settings.includeTables })
        const selected = read.paragraphs.filter(function (item) {
            return selectionSet[item.para] && item.text && item.text.trim()
        })
        if (!selected.length) {
            GwApi.notify('选区内没有可改写的文字')
            return
        }
        if (selected.length > settings.chat.maxParagraphs) {
            GwApi.notify('一次最多改写 ' + settings.chat.maxParagraphs + ' 段')
            return
        }
        let chars = 0
        for (let i = 0; i < selected.length; i++) chars += selected[i].text.length
        if (chars > settings.chat.maxChars) {
            GwApi.notify('选中内容超过 ' + settings.chat.maxChars + ' 字')
            return
        }
        const provider = PR.getAiProvider(ai).provider
        if (!PR.confirmAiSend({
            provider: provider,
            scope: '选中段落',
            paragraphs: selected.length,
            chars: chars,
            mode: 'rewrite',
            instruction: instruction
        })) return
        const controller = makeAbortController()
        state.chat.abort = controller
        state.chat.sending = true
        const runId = ++state.chat.runId
        state.chat.messages.push({
            role: 'user',
            content: '改写选中内容：' + instruction,
            apiContent: '改写选中内容：' + instruction
        })
        renderChat()
        setBanner('正在改写选中内容…', 'info')
        try {
            const result = await PR.runAi(selected, {
                mode: 'rewrite',
                instruction: instruction,
                aiSettings: ai,
                provider: provider,
                reasoningEffort: normalizedChatOptions().reasoning,
                signal: controller.signal,
                onProgress: function (progress) {
                    if (runId !== state.chat.runId) return
                    setBanner('正在改写 ' + progress.done + '/' + progress.total, 'info')
                }
            })
            if (runId !== state.chat.runId) return
            if (result.canceled) {
                state.chat.messages.push({ role: 'assistant', content: '（已取消）', canceled: true })
            } else if (result.errors && result.errors.length && !result.batches.length) {
                state.chat.messages.push({
                    role: 'assistant',
                    content: '改写失败：' + (result.errors[0].message || '未知错误'),
                    error: true
                })
            } else {
                const edits = []
                for (let i = 0; i < result.batches.length; i++) {
                    const batch = result.batches[i]
                    for (let j = 0; j < batch.paragraphs.length; j++) {
                        const paragraph = batch.paragraphs[j]
                        const fixed = batch.fixed['p' + paragraph.para] != null
                            ? batch.fixed['p' + paragraph.para]
                            : batch.fixed[String(paragraph.para)]
                        if (typeof fixed === 'string' && fixed !== paragraph.text) {
                            edits.push({
                                para: paragraph.para,
                                beforeText: paragraph.text,
                                afterText: fixed
                            })
                        }
                    }
                }
                if (!edits.length) {
                    state.chat.messages.push({ role: 'assistant', content: '未生成改写内容。' })
                } else {
                    const message = {
                        role: 'assistant',
                        content: '改写建议（共 ' + edits.length + ' 段）',
                        rewriteEdits: edits,
                        status: settings.chat.preview ? '请确认后应用。' : '等待确认。'
                    }
                    state.chat.messages.push(message)
                    if (!settings.chat.preview) {
                        const ok = global.confirm('将把 ' + edits.length + ' 段改写结果写入文档，是否继续？')
                        if (ok) applyRewriteMessage(message)
                        else {
                            message.rewriteEdits = null
                            message.status = '已取消改写'
                        }
                    }
                }
            }
        } catch (err) {
            if (runId === state.chat.runId) {
                state.chat.messages.push({
                    role: 'assistant',
                    content: '改写失败：' + ((err && err.message) || err),
                    error: true
                })
            }
        } finally {
            if (runId === state.chat.runId) {
                state.chat.sending = false
                state.chat.abort = null
                hideBanner()
                renderChat()
                refreshChatSelection()
            }
        }
    }

    function attachChat() {
        const messages = $('chatMessages')
        if (messages) {
            messages.addEventListener('click', function (event) {
                const target = event.target.closest('[data-chat-action]')
                if (!target) return
                const action = target.getAttribute('data-chat-action')
                const index = Number(target.getAttribute('data-index'))
                const message = state.chat.messages[index]
                if (!message) return
                if (action === 'copy') copyText(message.content)
                else if (action === 'replace-selection') replaceChatSelection(message)
                else if (action === 'undo-replace') undoChatReplace(message)
                else if (action === 'insert') insertChatMessage(message)
                else if (action === 'apply-rewrite') applyRewriteMessage(message)
                else if (action === 'cancel-rewrite') {
                    message.rewriteEdits = null
                    message.status = '已取消改写'
                    renderChat()
                }
            })
            messages.addEventListener('contextmenu', function (event) {
                const bubble = event.target.closest('.pr-msg')
                if (!bubble || event.target.closest('button, a, input, textarea, select')) return
                openChatCopyMenu(event, bubble)
            })
        }
        const contextButton = $('btnChatContext')
        if (contextButton) {
            contextButton.addEventListener('click', function (event) {
                event.preventDefault()
                event.stopPropagation()
                if (floatingAnchor === contextButton) {
                    closeChatFloating()
                    return
                }
                const opt = normalizedChatOptions()
                openChatOptionMenu(contextButton, chatContextOptions(), opt.context, function (value) {
                    saveProofSettings(function (pr) {
                        if (!pr.chat) pr.chat = {}
                        pr.chat.context = value
                    })
                    renderChatOptionLabels()
                })
            })
        }
        const reasoningButton = $('btnChatReasoning')
        if (reasoningButton) {
            reasoningButton.addEventListener('click', function (event) {
                event.preventDefault()
                event.stopPropagation()
                if (floatingAnchor === reasoningButton) {
                    closeChatFloating()
                    return
                }
                const opt = normalizedChatOptions()
                openChatOptionMenu(reasoningButton, CHAT_REASONING_OPTIONS, opt.reasoning, function (value) {
                    saveProofSettings(function (pr) {
                        if (!pr.chat) pr.chat = {}
                        pr.chat.reasoning = value
                    })
                    renderChatOptionLabels()
                })
            })
        }
        const send = $('btnChatSend')
        if (send) send.addEventListener('click', sendChat)
        const stop = $('btnChatStop')
        if (stop) stop.addEventListener('click', function () {
            abortChat()
            hideBanner()
            renderChat()
        })
        const rewrite = $('btnRewriteSelection')
        if (rewrite) rewrite.addEventListener('click', rewriteSelection)
        const clear = $('btnClearChat')
        if (clear) clear.addEventListener('click', function () {
            if (state.chat.sending) return
            if (!global.confirm('清空当前对话？')) return
            state.chat.messages = []
            renderChat()
        })
        const input = $('chatInput')
        if (input) {
            input.addEventListener('keydown', function (event) {
                if ((event.ctrlKey || event.metaKey) && (event.key === 'Enter' || event.keyCode === 13)) {
                    event.preventDefault()
                    sendChat()
                }
            })
            input.addEventListener('focus', refreshChatSelection)
        }
    }

    function setView(view) {
        const name = view === 'settings' || view === 'chat' ? view : 'result'
        state.view = name
        const result = $('viewResult')
        const settings = $('viewSettings')
        const chat = $('viewChat')
        if (result) result.classList.toggle('hidden', name !== 'result')
        if (settings) settings.classList.toggle('hidden', name !== 'settings')
        if (chat) chat.classList.toggle('hidden', name !== 'chat')
        const navResult = $('btnNavResult')
        if (navResult) navResult.classList.toggle('active', name === 'result')
        const navChat = $('btnChat')
        if (navChat) navChat.classList.toggle('active', name === 'chat')
        const navSettings = $('btnSettings')
        if (navSettings) navSettings.classList.toggle('active', name === 'settings')
        renderHeader()
        renderAiRow()
        renderBanner()
        renderFooter()
        if (name === 'result') {
            renderResult()
            if (state.autoUpdate && state.docKey && !state.loading && !state.hidden) scheduleExtract()
        }
        if (name === 'settings') renderSettings()
        if (name === 'chat') {
            renderChat()
            refreshChatSelection()
            startSelectionTimer()
        } else {
            stopSelectionTimer()
        }
    }

    function onAiToggle() {
        const toggle = $('aiToggle')
        if (!toggle) return
        if (!toggle.checked) {
            state.ai.enabled = false
            abortAi(false)
            hideBanner()
            renderAiRow()
            return
        }
        const ai = aiSettings()
        if (!PR.isAiConfigured(ai)) {
            toggle.checked = false
            state.ai.enabled = false
            renderAiRow()
            return
        }
        if (!ai.noticeAccepted) saveProofSettings(function (pr) { pr.ai.noticeAccepted = true })
        state.ai.enabled = true
        startAi()
    }

    function onContentChange(doc) {
        state.chat.selectionSig = ''
        if (state.applying) return
        if (doc) {
            const key = GwApi.docKeyOf(doc)
            if (key && state.docKey && key !== state.docKey) return
        }
        if (Date.now() - state.lastApplyAt < SELF_WRITE_GUARD) return
        if (!state.autoUpdate || state.hidden || state.loading || state.view !== 'result') return
        scheduleExtract()
    }

    function switchDocument(key, attempt) {
        const tries = attempt || 0
        if (state.docKey) saveCacheNow()
        abortAi(false)
        abortChat()
        state.docKey = ''
        state.meta = null
        state.paragraphs = []
        state.issues = []
        state.fingerprint = ''
        state.chat.messages = []
        setView('result')
        if (GwApi.getDocKey() !== key && tries < 5) {
            setTimeout(function () { switchDocument(key, tries + 1) }, 120)
            return
        }
        loadDocument({ docKey: key, clearResults: true })
    }

    function onWindowActivate(doc) {
        let key = ''
        try { key = doc ? GwApi.docKeyOf(doc) : GwApi.getDocKey() } catch (e) { key = '' }
        if (!key) return
        if (key === state.docKey) return
        switchDocument(key, 0)
    }

    function onBeforeClose(doc) {
        try {
            if (doc && state.docKey && GwApi.docKeyOf(doc) === state.docKey) saveCacheNow()
        } catch (e) { }
    }

    function onPaneShow() {
        const wasHidden = state.hidden
        state.hidden = false
        if (!wasHidden) return
        if (!state.docKey) {
            loadDocument({ autoAi: true })
            return
        }
        let key = ''
        try { key = GwApi.getDocKey() } catch (e) { key = '' }
        if (key && key !== state.docKey) {
            switchDocument(key, 0)
            return
        }
        if (state.autoUpdate && state.view === 'result' && !state.loading) scheduleExtract()
        if (state.view === 'chat') {
            refreshChatSelection()
            startSelectionTimer()
        }
    }

    function onPaneHide() {
        state.hidden = true
        stopSelectionTimer()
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
            ['DocumentBeforeClose', onBeforeClose],
            ['AfterTaskPaneShow', onPaneShow],
            ['AfterTaskPaneHidden', onPaneHide]
        ]
        for (let i = 0; i < bindings.length; i++) {
            try {
                ev.AddApiEventListener(bindings[i][0], bindings[i][1])
                state.listeners.push(bindings[i])
            } catch (e) { }
        }
    }

    function unbindWpsEvents() {
        const wps = global.wps
        const ev = wps && wps.ApiEvent
        if (!ev || typeof ev.RemoveApiEventListener !== 'function') return
        for (let i = 0; i < state.listeners.length; i++) {
            try { ev.RemoveApiEventListener(state.listeners[i][0], state.listeners[i][1]) } catch (e) { }
        }
        state.listeners = []
    }

    function pollJob() {
        if (state.loading) return
        const job = PR.readJob()
        if (!job) return
        PR.clearJob(job.id)
        if (job.view && job.view !== state.view) setView(job.view)
    }

    function cleanup() {
        closeChatFloating()
        unbindWpsEvents()
        stopSelectionTimer()
        if (state.dialogTimer) {
            try { clearInterval(state.dialogTimer) } catch (e) { }
            state.dialogTimer = null
        }
        if (state.jobTimer) {
            try { clearInterval(state.jobTimer) } catch (e) { }
            state.jobTimer = null
        }
        if (state.changeTimer) {
            try { clearTimeout(state.changeTimer) } catch (e) { }
            state.changeTimer = null
        }
        if (state.rescanTimer) {
            try { clearTimeout(state.rescanTimer) } catch (e) { }
            state.rescanTimer = null
        }
        if (state.reloadTimer) {
            try { clearTimeout(state.reloadTimer) } catch (e) { }
            state.reloadTimer = null
        }
        clearSettingsTimers()
        saveCacheNow()
        abortAi(false)
        abortChat()
        if (state.fallback) {
            try { PR.closeDialogMark() } catch (e) { }
        }
    }

    function onGlobalKeydown(event) {
        if (event.key !== 'Escape' && event.keyCode !== 27) return
        if (state.promptOverlay) {
            promptOverlayClose()
            event.preventDefault()
            return
        }
        if (state.view === 'settings') {
            setView('result')
            event.preventDefault()
        }
    }

    function bindUi() {
        const navResult = $('btnNavResult')
        if (navResult) navResult.addEventListener('click', function () { setView('result') })
        const chat = $('btnChat')
        if (chat) chat.addEventListener('click', function () { setView('chat') })
        const settings = $('btnSettings')
        if (settings) settings.addEventListener('click', function () { setView('settings') })
        const toggle = $('aiToggle')
        if (toggle) toggle.addEventListener('change', onAiToggle)
        const cancel = $('btnCancelAi')
        if (cancel) cancel.addEventListener('click', function () {
            abortAi(true)
            renderFooter()
        })
        const recheckBtn = $('btnRecheck')
        if (recheckBtn) recheckBtn.addEventListener('click', function () { recheck() })
        const fixAllBtn = $('btnFixAll')
        if (fixAllBtn) fixAllBtn.addEventListener('click', fixAll)
        attachStatusTabs()
        attachTypeChips()
        attachIssueActions()
        attachChat()
        document.addEventListener('keydown', onGlobalKeydown)
        global.addEventListener('beforeunload', cleanup)
    }

    function init() {
        if (!PR || !Proof || !Ai || !global.GwSettings || !global.GwApi) {
            const banner = $('banner')
            if (banner) {
                banner.classList.remove('hidden')
                banner.className = 'pr-banner warn'
                const text = $('bannerText')
                if (text) text.textContent = '校对模块加载失败，请重新打开 WPS。'
            }
            return
        }
        const params = parseQuery()
        state.fallback = params.fallback === '1'
        bindUi()
        bindWpsEvents()
        bindPageVisibility()
        readSettings()
        state.ai.signature = aiSignature()
        state.ai.enabled = !!(state.settings.ai && state.settings.ai.enabledByDefault) && aiConfigured()

        let view = params.view === 'chat' || params.view === 'settings' ? params.view : 'result'
        let job = null
        try { job = PR.readJob() } catch (e) { job = null }
        if (job) {
            PR.clearJob(job.id)
            if (job.view === 'chat' || job.view === 'settings') view = job.view
        }
        setView(view)
        loadDocument({ autoAi: true })
        state.jobTimer = setInterval(pollJob, JOB_POLL_INTERVAL)
        if (state.fallback) {
            try { PR.touchDialog() } catch (e) { }
            state.dialogTimer = setInterval(function () {
                try { PR.touchDialog() } catch (e) { }
            }, 1500)
        }
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init)
    } else {
        init()
    }
})(window)
