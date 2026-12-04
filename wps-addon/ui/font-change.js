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

    function fill() {
        const general = GwSettings.get().general
        $('numberFont').value = general.numberFont
        $('letterFont').value = general.latinFont
        syncDisabled()
    }

    function syncDisabled() {
        $('oldFont').disabled = !$('doChinese').checked
        $('newFont').disabled = !$('doChinese').checked
        $('numberFont').disabled = !$('doNumber').checked
        $('letterFont').disabled = !$('doLetter').checked
    }

    function apply() {
        const doChinese = $('doChinese').checked
        const doNumber = $('doNumber').checked
        const doLetter = $('doLetter').checked
        if (!doChinese && !doNumber && !doLetter) {
            alert('请至少勾选一项替换内容')
            return
        }

        const oldFont = $('oldFont').value.trim()
        const newFont = $('newFont').value.trim()
        const numberFont = $('numberFont').value.trim()
        const letterFont = $('letterFont').value.trim()

        if (doChinese && (!oldFont || !newFont)) {
            alert('请填写原字体和新字体')
            return
        }
        if (doNumber && !numberFont) {
            alert('请填写数字字体')
            return
        }
        if (doLetter && !letterFont) {
            alert('请填写英文字母字体')
            return
        }

        try {
            if (doChinese) GwFormat.fontSwitch(oldFont, newFont)
            if (doNumber) GwFormat.replaceNumberFont(numberFont)
            if (doLetter) GwFormat.replaceLetterFont(letterFont)

            const settings = GwSettings.get()
            if (doNumber) settings.general.numberFont = numberFont
            if (doLetter) settings.general.latinFont = letterFont
            GwSettings.save(settings)

            window.close()
        } catch (e) {
            GwApi.showError(e, '替换字体失败')
        }
    }

    $('apply').addEventListener('click', apply)
    $('cancel').addEventListener('click', function () { window.close() })
    ;['doChinese', 'doNumber', 'doLetter'].forEach(function (id) {
        $(id).addEventListener('change', syncDisabled)
    })
    loadFontList()
    fill()
})(window)
