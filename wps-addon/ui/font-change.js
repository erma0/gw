(function () {
    const FONT_INPUTS = ['oldFont', 'newFont', 'numberFont', 'letterFont']

    function $(id) {
        return document.getElementById(id)
    }

    function showError(message) {
        $('error').textContent = message || ''
    }

    const revision = GwSettings.revision ? GwSettings.revision() : ''

    function fill() {
        const general = GwSettings.get().general
        $('numberFont').value = general.numberFont
        $('letterFont').value = general.latinFont
        syncDisabled()
    }

    function syncDisabled() {
        ;[
            ['oldFont', 'doChinese'],
            ['newFont', 'doChinese'],
            ['numberFont', 'doNumber'],
            ['letterFont', 'doLetter']
        ].forEach(function (item) {
            const input = $(item[0])
            const disabled = !$(item[1]).checked
            if (window.GwFontCombo) window.GwFontCombo.setDisabled(input, disabled)
            else input.disabled = disabled
        })
    }

    function apply() {
        const doChinese = $('doChinese').checked
        const doNumber = $('doNumber').checked
        const doLetter = $('doLetter').checked
        if (!doChinese && !doNumber && !doLetter) {
            showError('请至少勾选一项替换内容')
            return
        }

        const oldFont = $('oldFont').value.trim()
        const newFont = $('newFont').value.trim()
        const numberFont = $('numberFont').value.trim()
        const letterFont = $('letterFont').value.trim()

        if (doChinese && (!oldFont || !newFont)) {
            showError('请填写原字体和新字体')
            $(oldFont ? 'newFont' : 'oldFont').focus()
            return
        }
        if (doNumber && !numberFont) {
            showError('请填写数字字体')
            $('numberFont').focus()
            return
        }
        if (doLetter && !letterFont) {
            showError('请填写英文字母字体')
            $('letterFont').focus()
            return
        }

        showError('')
        try {
            const selectionOnly = GwApi.hasSelection(GwApi.getSelection())
            if (!selectionOnly &&
                !confirm('未选定范围，将对全文执行字体替换。\n继续执行？')) return

            GwApi.withBulk('字体替换', function () {
                if (doChinese) GwFormat.fontSwitch(oldFont, newFont, true)
                if (doNumber) GwFormat.replaceNumberFont(numberFont, true)
                if (doLetter) GwFormat.replaceLetterFont(letterFont, true)
            })

            const settings = GwSettings.get()
            const patch = {}
            if (doNumber) patch.numberFont = numberFont
            if (doLetter) patch.latinFont = letterFont
            if (Object.keys(patch).length) {
                try {
                    GwSettings.patch({ general: patch }, { activeTemplateId: settings.activeTemplateId, revision: revision })
                } catch (e) {
                    if (e && (e.code === 'template-changed' || e.code === 'revision-changed')) showError(e.message)
                    else throw e
                }
            }

            GwApi.notify('字体替换完成')
            window.close()
        } catch (e) {
            GwApi.showError(e, '替换字体失败')
        }
    }

    $('apply').addEventListener('click', apply)
    $('cancel').addEventListener('click', function () { window.close() })
    if (window.GwDialog) window.GwDialog.bind({ save: apply, cancel: function () { window.close() } })
    ;['doChinese', 'doNumber', 'doLetter'].forEach(function (id) {
        $(id).addEventListener('change', syncDisabled)
    })
    document.addEventListener('input', function () { showError('') })
    document.addEventListener('change', function () { showError('') })

    if (window.GwFontCombo) {
        FONT_INPUTS.forEach(function (id) { window.GwFontCombo.attach($(id)) })
    }
    fill()
})(window)
