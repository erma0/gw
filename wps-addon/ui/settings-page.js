(function () {
    const FONT_ROLES = [
        { key: 'title', label: '公文标题' },
        { key: 'subTitle', label: '副标题' },
        { key: 'title1', label: '一级标题' },
        { key: 'title2', label: '二级标题' },
        { key: 'title3', label: '三级标题' },
        { key: 'title4', label: '四级标题' },
        { key: 'body', label: '正文' },
        { key: 'caption', label: '图注' },
        { key: 'attachmentLabel', label: '附件标识' },
        { key: 'attachmentTitle', label: '附件标题' },
        { key: 'head', label: '三号黑体' },
        { key: 'name', label: '签发人' },
        { key: 'foot', label: '版记' },
        { key: 'pageNumber', label: '页码' }
    ]

    const PAGE_FIELDS = ['top', 'bottom', 'left', 'right', 'footer', 'lineSpacing']

    const revision = GwSettings.revision ? GwSettings.revision() : ''
    let settings = clone(GwSettings.get())
    const original = clone(settings)
    let dirty = false

    function clone(value) {
        return JSON.parse(JSON.stringify(value))
    }

    function $(id) {
        return document.getElementById(id)
    }

    function showError(message) {
        $('error').textContent = message || ''
    }

    function escapeHtml(value) {
        return String(value == null ? '' : value)
            .replace(/&/g, '&amp;')
            .replace(/"/g, '&quot;')
            .replace(/</g, '&lt;')
    }

    function readNumber(id, fallback) {
        const raw = $(id).value.trim()
        if (!raw) return fallback
        const value = Number(raw)
        return Number.isFinite(value) ? value : NaN
    }

    function fillPage() {
        const page = settings.page
        PAGE_FIELDS.forEach(function (key) {
            $(key).value = page[key]
        })
        $('gongwenLayout').checked = !!page.gongwenLayout
        $('embedFonts').checked = !!page.embedFonts
        $('pageNumberMode').value = page.pageNumberMode || 'outside'
    }

    function fillFontsExtra() {
        const general = settings.general
        $('latinFont').value = general.latinFont
        $('numberFont').value = general.numberFont || general.latinFont
    }

    function renderFonts() {
        const fonts = settings.fonts
        $('fontTable').innerHTML = FONT_ROLES.map(function (role) {
            const font = fonts[role.key]
            return '<div class="font-row" data-key="' + role.key + '">' +
                '<span class="font-label">' + role.label + '</span>' +
                '<input class="font-name" value="' + escapeHtml(font.name) + '">' +
                '<select class="font-size">' + GwFontSize.options(font.size) + '</select>' +
                '<label class="check"><input type="checkbox" class="font-bold"' + (font.bold ? ' checked' : '') + '>粗</label>' +
                '<label class="check"><input type="checkbox" class="font-italic"' + (font.italic ? ' checked' : '') + '>斜</label>' +
                '</div>'
        }).join('')
        bindFontCombos()
    }

    function bindFontCombos() {
        if (!window.GwFontCombo) return
        const inputs = document.querySelectorAll('.font-row .font-name')
        for (let i = 0; i < inputs.length; i++) window.GwFontCombo.attach(inputs[i])
    }

    function bindStaticCombos() {
        if (!window.GwFontCombo) return
        window.GwFontCombo.attach($('latinFont'))
        window.GwFontCombo.attach($('numberFont'))
    }

    function invalidNumber(value, min, max, integer) {
        return !Number.isFinite(value) || value < min || value > max || (integer && Math.floor(value) !== value)
    }

    function collect() {
        const page = settings.page
        page.top = readNumber('top', page.top)
        page.bottom = readNumber('bottom', page.bottom)
        page.left = readNumber('left', page.left)
        page.right = readNumber('right', page.right)
        page.footer = readNumber('footer', page.footer)
        page.lineSpacing = readNumber('lineSpacing', page.lineSpacing)
        page.pageNumberMode = $('pageNumberMode').value
        page.gongwenLayout = $('gongwenLayout').checked
        page.embedFonts = $('embedFonts').checked

        const checks = [
            { id: 'top', value: page.top, min: 1, max: 100, label: '上边距' },
            { id: 'bottom', value: page.bottom, min: 1, max: 100, label: '下边距' },
            { id: 'left', value: page.left, min: 1, max: 100, label: '左边距' },
            { id: 'right', value: page.right, min: 1, max: 100, label: '右边距' },
            { id: 'footer', value: page.footer, min: 1, max: 100, label: '页脚边距' },
            { id: 'lineSpacing', value: page.lineSpacing, min: 1, max: 200, label: '固定行距' }
        ]

        for (let i = 0; i < checks.length; i++) {
            const item = checks[i]
            if (invalidNumber(item.value, item.min, item.max, item.integer)) {
                showError(item.label + '请输入 ' + item.min + '-' + item.max + (item.integer ? ' 的整数' : ''))
                $(item.id).focus()
                return null
            }
        }

        const general = settings.general
        general.latinFont = $('latinFont').value.trim()
        general.numberFont = $('numberFont').value.trim() || general.latinFont

        if (!general.latinFont) {
            showError('西文字体不能为空')
            $('latinFont').focus()
            return null
        }
        if (!general.numberFont) {
            showError('数字字体不能为空')
            $('numberFont').focus()
            return null
        }

        const rows = document.querySelectorAll('.font-row')
        for (let i = 0; i < rows.length; i++) {
            const row = rows[i]
            const key = row.getAttribute('data-key')
            const name = row.querySelector('.font-name').value.trim()
            const size = GwFontSize.ptOf(row.querySelector('.font-size').value)
            if (!name) {
                showError(FONT_ROLES.find(function (role) { return role.key === key }).label + '的字体不能为空')
                row.querySelector('.font-name').focus()
                return null
            }
            if (invalidNumber(size, 1, 200, false)) {
                showError(FONT_ROLES.find(function (role) { return role.key === key }).label + '的字号必须是 1-200')
                row.querySelector('.font-size').focus()
                return null
            }
            settings.fonts[key] = {
                name: name,
                size: size,
                bold: row.querySelector('.font-bold').checked,
                italic: row.querySelector('.font-italic').checked
            }
        }

        showError('')
        return settings
    }

    function pageLayoutChanged(next, previous) {
        return ['top', 'bottom', 'left', 'right', 'footer', 'lineSpacing', 'gongwenLayout']
            .some(function (key) { return next[key] !== previous[key] })
    }

    function fontsChanged(next, previous) {
        return FONT_ROLES.some(function (role) {
            const a = next[role.key] || {}
            const b = previous[role.key] || {}
            return a.name !== b.name || a.size !== b.size ||
                a.bold !== b.bold || a.italic !== b.italic
        })
    }

    function closeDialog() {
        if (dirty && !confirm('有未保存的修改，确定关闭？')) return
        window.close()
    }

    function invalidateRibbon() {
        const hosts = [window, window.parent, window.opener]
        for (let i = 0; i < hosts.length; i++) {
            try {
                const host = hosts[i]
                if (host && host.GwApi && typeof host.GwApi.invalidateRibbon === 'function' &&
                    host.GwApi.invalidateRibbon()) return
            } catch (e) { }
        }
        try {
            if (window.Application && window.Application.ribbonUI) {
                window.Application.ribbonUI.Invalidate()
            }
        } catch (e) {
            console.warn('刷新功能区失败', e)
        }
    }

    function save() {
        const result = collect()
        if (!result) return

        const layoutChanged = pageLayoutChanged(result.page, original.page)
        const embedChanged = result.page.embedFonts !== original.page.embedFonts
        const fontChanged = fontsChanged(result.fonts, original.fonts)
        const latinChanged = result.general.latinFont !== original.general.latinFont
        const numberChanged = result.general.numberFont !== original.general.numberFont
        const pageNumberChanged = result.page.pageNumberMode !== original.page.pageNumberMode

        // 只写页面、字体和西文字体，避免旧快照覆盖其他窗口的修改；
        // 同时确认页面仍属于打开时的活动模板，防止写到期间切换后的模板
        try {
            GwSettings.patch({
                page: result.page,
                fonts: result.fonts,
                general: {
                    latinFont: result.general.latinFont,
                    numberFont: result.general.numberFont
                }
            }, { activeTemplateId: original.activeTemplateId, revision: revision })
        } catch (e) {
            if (e && (e.code === 'template-changed' || e.code === 'revision-changed')) {
                showError(e.message)
                return
            }
            throw e
        }
        try {
            if (layoutChanged) GwLayout.applyPageSetup()
            else {
                if (fontChanged || latinChanged || numberChanged) GwApi.applyBaseFonts()
                if (embedChanged) GwApi.applyEmbedFonts(result.page.embedFonts)
            }
        } catch (e) {
            GwApi.showError(e, '设置已保存，但应用到当前文档失败')
            return
        }
        if (pageNumberChanged) {
            try {
                if (GwPageNumber && GwPageNumber.applyFromSettings) GwPageNumber.applyFromSettings()
            } catch (e) {
                console.warn('应用页码设置失败', e)
            }
        }
        invalidateRibbon()
        dirty = false
        window.close()
    }

    function showTab(name) {
        showError('')
        $('refreshFonts').hidden = name !== 'fonts'
        document.querySelectorAll('.tab').forEach(function (tab) {
            const active = tab.getAttribute('data-tab') === name
            tab.classList.toggle('active', active)
            tab.setAttribute('aria-selected', active ? 'true' : 'false')
        })
        document.querySelectorAll('.panel').forEach(function (panel) {
            panel.classList.toggle('active', panel.id === name)
        })
    }

    function refreshFonts() {
        const button = $('refreshFonts')
        button.disabled = true
        button.textContent = '正在读取字体…'
        showError('')
        // 先让按钮绘制忙碌状态，再同步枚举 WPS 字体，不重绘表单或覆盖未保存的输入。
        setTimeout(function () {
            try {
                const count = GwFontCombo.refresh()
                if (!count) throw new Error('未能从 WPS 读取字体列表，请稍后重试。')
                GwApi.notify('已刷新 ' + count + ' 种字体')
            } catch (error) {
                GwApi.showError(error, '刷新字体列表失败')
            } finally {
                button.disabled = false
                button.textContent = '刷新字体列表'
            }
        }, 30)
    }

    function reset() {
        if (!confirm('恢复默认设置？\n仅重置页面、字体和常规选项，排版规则、公章和自动编号设置会保留。')) return
        const preserved = {
            rules: clone(settings.rules),
            rulesVersion: settings.rulesVersion,
            seal: clone(settings.seal),
            rulesAutoNumber: settings.rulesAutoNumber,
            replaceRules: clone(settings.replaceRules)
        }
        const preservedGeneral = clone(settings.general)
        const preservedTables = settings.rulesIncludeTables
        const preservedTemplates = clone(settings.templates)
        const preservedActiveTemplateId = settings.activeTemplateId
        settings = clone(GwSettings.DEFAULTS)
        settings.templates = preservedTemplates
        settings.activeTemplateId = preservedActiveTemplateId
        settings.general.speakRate = preservedGeneral.speakRate
        settings.general.imageScale = preservedGeneral.imageScale
        settings.general.imageFormat = preservedGeneral.imageFormat
        settings.general.redHeaderNumber = preservedGeneral.redHeaderNumber
        settings.rulesIncludeTables = preservedTables
        ;['rules', 'rulesVersion', 'seal', 'rulesAutoNumber', 'replaceRules'].forEach(function (key) {
            if (preserved[key] !== undefined) settings[key] = preserved[key]
        })
        fillPage()
        fillFontsExtra()
        renderFonts()
        showError('')
        dirty = true
    }

    function bind() {
        document.querySelectorAll('.tab').forEach(function (tab) {
            tab.addEventListener('click', function () { showTab(tab.getAttribute('data-tab')) })
        })
        $('save').addEventListener('click', save)
        $('cancel').addEventListener('click', closeDialog)
        $('reset').addEventListener('click', reset)
        $('refreshFonts').addEventListener('click', refreshFonts)
        document.addEventListener('input', function () { dirty = true; showError('') })
        document.addEventListener('change', function () { dirty = true; showError('') })
        if (window.GwDialog) window.GwDialog.bind({ save: save, cancel: closeDialog })
    }

    fillPage()
    fillFontsExtra()
    renderFonts()
    bindStaticCombos()
    bind()

    const initialTab = new URLSearchParams(location.search).get('tab')
    if (initialTab && document.getElementById(initialTab)) {
        showTab(initialTab)
        const tabs = document.querySelector('.tabs')
        if (tabs) {
            tabs.hidden = true
            tabs.style.display = 'none'
        }
        document.body.classList.add('single-panel')
    }
})(window)
