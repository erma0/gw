(function () {
    function $(id) {
        return document.getElementById(id)
    }

    function escapeHtml(value) {
        return String(value == null ? '' : value)
            .replace(/&/g, '&amp;')
            .replace(/"/g, '&quot;')
            .replace(/</g, '&lt;')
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

    function apply() {
        const oldFont = $('oldFont').value.trim()
        const newFont = $('newFont').value.trim()
        if (!oldFont || !newFont) {
            alert('请填写原字体和新字体')
            return
        }
        try {
            GwFormat.fontSwitch(oldFont, newFont)
            window.close()
        } catch (e) {
            GwApi.showError(e, '替换字体失败')
        }
    }

    $('apply').addEventListener('click', apply)
    $('cancel').addEventListener('click', function () { window.close() })
    loadFontList()
})(window)
