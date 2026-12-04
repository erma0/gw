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

    let settings = clone(GwSettings.get())

    function clone(value) {
        return JSON.parse(JSON.stringify(value))
    }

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
        $('allowLineSpacing').checked = !!page.allowLineSpacing
        $('lineSpacing').disabled = !page.allowLineSpacing
        $('pageNumberMode').value = page.pageNumberMode || 'outside'
    }

    function fillGeneral() {
        const general = settings.general
        $('latinFont').value = general.latinFont
        $('numberFont').value = general.numberFont
        $('dpi').value = general.dpi
        $('speakRate').value = general.speakRate || 1
        $('replaceRules').value = (settings.replaceRules || []).join('\n')
    }

    function renderFonts() {
        const fonts = settings.fonts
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
        page.lines = readNumber('lines', page.lines)
        page.chars = readNumber('chars', page.chars)
        page.lineSpacing = readNumber('lineSpacing', page.lineSpacing)
        page.pageNumberStart = readNumber('pageNumberStart', page.pageNumberStart)
        page.pageNumberMode = $('pageNumberMode').value
        page.gongwenLayout = $('gongwenLayout').checked
        page.embedFonts = $('embedFonts').checked
        page.allowLineSpacing = $('allowLineSpacing').checked

        const checks = [
            { value: page.top, min: 1, max: 100, label: '上边距' },
            { value: page.bottom, min: 1, max: 100, label: '下边距' },
            { value: page.left, min: 1, max: 100, label: '左边距' },
            { value: page.right, min: 1, max: 100, label: '右边距' },
            { value: page.footer, min: 1, max: 100, label: '页脚边距' },
            { value: page.lines, min: 1, max: 100, integer: true, label: '每页行数' },
            { value: page.chars, min: 1, max: 100, integer: true, label: '每行字数' },
            { value: page.pageNumberStart, min: 1, max: 9999, integer: true, label: '起始页码' }
        ]
        if (page.allowLineSpacing) {
            checks.push({ value: page.lineSpacing, min: 1, max: 200, label: '固定行距' })
        }

        for (let i = 0; i < checks.length; i++) {
            const item = checks[i]
            if (invalidNumber(item.value, item.min, item.max, item.integer)) {
                alert(item.label + '必须是 ' + item.min + '-' + item.max + (item.integer ? ' 的整数' : ' 之间的数字'))
                return null
            }
        }

        const general = settings.general
        general.latinFont = $('latinFont').value.trim()
        general.numberFont = $('numberFont').value.trim()
        general.dpi = readNumber('dpi', general.dpi)
        general.speakRate = readNumber('speakRate', 1)

        const replaceRules = $('replaceRules').value
            .split(/\r?\n/)
            .map(function (line) { return line.trim() })
            .filter(function (line) { return line.length > 0 })

        const invalidRule = replaceRules.find(function (line) {
            return line.indexOf('=>') <= 0 || !line.substring(0, line.indexOf('=>')).trim()
        })
        if (invalidRule) {
            alert('替换规则格式有误：' + invalidRule + '\n请使用“查找 => 替换”的格式')
            return null
        }
        settings.replaceRules = replaceRules

        if (!general.latinFont || !general.numberFont) {
            alert('西文字体和数字字体不能为空')
            return null
        }
        if (invalidNumber(general.dpi, 50, 1200, true)) {
            alert('图片 DPI 必须是 50-1200 的整数')
            return null
        }
        if (invalidNumber(general.speakRate, 0.5, 2, false)) {
            alert('朗读语速必须是 0.5-2 之间的数字')
            return null
        }

        const rows = document.querySelectorAll('.font-row')
        for (let i = 0; i < rows.length; i++) {
            const row = rows[i]
            const key = row.getAttribute('data-key')
            const name = row.querySelector('.font-name').value.trim()
            const size = Number(row.querySelector('.font-size').value)
            if (!name) {
                alert(FONT_ROLES.find(function (role) { return role.key === key }).label + '的字体不能为空')
                return null
            }
            if (invalidNumber(size, 1, 200, false)) {
                alert(FONT_ROLES.find(function (role) { return role.key === key }).label + '的字号必须是 1-200')
                return null
            }
            settings.fonts[key] = {
                name: name,
                size: size,
                bold: row.querySelector('.font-bold').checked,
                italic: row.querySelector('.font-italic').checked
            }
        }

        return settings
    }

    function save() {
        const result = collect()
        if (!result) return

        GwSettings.save(result)
        try {
            GwLayout.applyPageSetup()
        } catch (e) {
            GwApi.showError(e, '页面设置已保存，但应用到当前文档失败')
            return
        }
        try {
            if (GwPageNumber && GwPageNumber.applyFromSettings) GwPageNumber.applyFromSettings()
        } catch (e) {
            console.warn('应用页码设置失败', e)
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

    function reset() {
        if (!confirm('恢复默认设置？\n点击“保存”后才会真正生效。')) return
        settings = clone(GwSettings.DEFAULTS)
        fillPage()
        fillGeneral()
        renderFonts()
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
        $('reset').addEventListener('click', reset)
    }

    fillPage()
    fillGeneral()
    renderFonts()
    loadFontList()
    bind()

    const initialTab = new URLSearchParams(location.search).get('tab')
    if (initialTab) showTab(initialTab)
})(window)
