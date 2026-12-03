(function () {
    const FONT_ROLES = [
        { key: 'title', label: '公文标题' },
        { key: 'title1', label: '一级标题' },
        { key: 'title2', label: '二级标题' },
        { key: 'title3', label: '三级标题' },
        { key: 'title4', label: '四级标题' },
        { key: 'body', label: '正文' },
        { key: 'head', label: '版头/三号黑体' },
        { key: 'name', label: '签发人姓名' },
        { key: 'foot', label: '版记' },
        { key: 'pageNumber', label: '页码' }
    ]

    const PAGE_FIELDS = ['top', 'bottom', 'left', 'right', 'footer', 'lines', 'chars', 'lineSpacing', 'pageNumberStart']

    function $(id) {
        return document.getElementById(id)
    }

    function escapeHtml(value) {
        return String(value == null ? '' : value)
            .replace(/&/g, '&amp;')
            .replace(/"/g, '&quot;')
            .replace(/</g, '&lt;')
    }

    function readNumber(id, fallback) {
        const value = Number($(id).value)
        return Number.isFinite(value) ? value : fallback
    }

    function fillPage() {
        const page = GwSettings.get().page
        PAGE_FIELDS.forEach(function (key) {
            $(key).value = page[key]
        })
        $('gongwenLayout').checked = !!page.gongwenLayout
        $('embedFonts').checked = !!page.embedFonts
        $('allowLineSpacing').checked = !!page.allowLineSpacing
        $('lineSpacing').disabled = !page.allowLineSpacing
        $('pageNumberMode').value = page.pageNumberMode || 'outside'
    }

    function fillGeneral() {
        const general = GwSettings.get().general
        $('latinFont').value = general.latinFont
        $('numberFont').value = general.numberFont
        $('dpi').value = general.dpi
        $('speakRate').value = general.speakRate || 1
    }

    function renderFonts() {
        const fonts = GwSettings.get().fonts
        $('fontTable').innerHTML = FONT_ROLES.map(function (role) {
            const font = fonts[role.key]
            return '<div class="font-row" data-key="' + role.key + '">' +
                '<span class="font-label">' + role.label + '</span>' +
                '<input class="font-name" list="fontList" value="' + escapeHtml(font.name) + '">' +
                '<input class="font-size" type="number" step="0.5" value="' + font.size + '">' +
                '<label class="check"><input type="checkbox" class="font-bold"' + (font.bold ? ' checked' : '') + '>粗</label>' +
                '<label class="check"><input type="checkbox" class="font-italic"' + (font.italic ? ' checked' : '') + '>斜</label>' +
                '</div>'
        }).join('')
    }

    function loadFontList() {
        try {
            const fontNames = window.Application.FontNames
            const names = []
            for (let i = 1; i <= fontNames.Count; i++) names.push(fontNames.Item(i))
            names.sort(function (a, b) { return a.localeCompare(b, 'zh-CN') })
            $('fontList').innerHTML = names.map(function (name) {
                return '<option value="' + escapeHtml(name) + '"></option>'
            }).join('')
        } catch (e) {
            console.warn('读取字体列表失败', e)
        }
    }

    function collect() {
        const settings = GwSettings.get()

        settings.page.top = readNumber('top', settings.page.top)
        settings.page.bottom = readNumber('bottom', settings.page.bottom)
        settings.page.left = readNumber('left', settings.page.left)
        settings.page.right = readNumber('right', settings.page.right)
        settings.page.footer = readNumber('footer', settings.page.footer)
        settings.page.lines = readNumber('lines', settings.page.lines)
        settings.page.chars = readNumber('chars', settings.page.chars)
        settings.page.lineSpacing = readNumber('lineSpacing', settings.page.lineSpacing)
        settings.page.pageNumberStart = readNumber('pageNumberStart', settings.page.pageNumberStart)
        settings.page.pageNumberMode = $('pageNumberMode').value
        settings.page.gongwenLayout = $('gongwenLayout').checked
        settings.page.embedFonts = $('embedFonts').checked
        settings.page.allowLineSpacing = $('allowLineSpacing').checked

        settings.general.latinFont = $('latinFont').value.trim() || settings.general.latinFont
        settings.general.numberFont = $('numberFont').value.trim() || settings.general.numberFont
        settings.general.dpi = readNumber('dpi', settings.general.dpi)
        settings.general.speakRate = readNumber('speakRate', 1)

        const invalid = ['top', 'bottom', 'left', 'right', 'footer', 'lines', 'chars', 'pageNumberStart'].filter(function (key) {
            return !(settings.page[key] > 0)
        })
        if (invalid.length) {
            alert('页边距、行数、字数和起始页码必须大于 0')
            return null
        }

        document.querySelectorAll('.font-row').forEach(function (row) {
            const key = row.getAttribute('data-key')
            const current = settings.fonts[key]
            const name = row.querySelector('.font-name').value.trim()
            const size = Number(row.querySelector('.font-size').value)
            settings.fonts[key] = {
                name: name || current.name,
                size: Number.isFinite(size) && size > 0 ? size : current.size,
                bold: row.querySelector('.font-bold').checked,
                italic: row.querySelector('.font-italic').checked
            }
        })

        return settings
    }

    function save() {
        const settings = collect()
        if (!settings) return

        GwSettings.save(settings)
        try {
            GwLayout.applyPageSetup()
        } catch (e) {
            console.warn('应用页面设置失败', e)
        }
        try {
            if (window.Application.ribbonUI) window.Application.ribbonUI.Invalidate()
        } catch (e) {
            console.warn('刷新功能区失败', e)
        }
        window.close()
    }

    function showTab(name) {
        document.querySelectorAll('.tab').forEach(function (tab) {
            tab.classList.toggle('active', tab.getAttribute('data-tab') === name)
        })
        document.querySelectorAll('.panel').forEach(function (panel) {
            panel.classList.toggle('active', panel.id === name)
        })
    }

    function bind() {
        document.querySelectorAll('.tab').forEach(function (tab) {
            tab.addEventListener('click', function () { showTab(tab.getAttribute('data-tab')) })
        })
        $('allowLineSpacing').addEventListener('change', function () {
            $('lineSpacing').disabled = !this.checked
        })
        $('save').addEventListener('click', save)
        $('cancel').addEventListener('click', function () { window.close() })
        $('reset').addEventListener('click', function () {
            if (!confirm('恢复默认设置？')) return
            GwSettings.reset()
            fillPage()
            fillGeneral()
            renderFonts()
        })
    }

    fillPage()
    fillGeneral()
    renderFonts()
    loadFontList()
    bind()

    const initialTab = new URLSearchParams(location.search).get('tab')
    if (initialTab) showTab(initialTab)
})(window)
