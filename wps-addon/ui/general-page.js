(function () {
    const $ = function (id) { return document.getElementById(id) }
    const settings = GwSettings.get()
    let dirty = false

    function showError(message) {
        $('error').textContent = message || ''
    }

    function fill() {
        const general = settings.general
        $('speakRate').value = general.speakRate || 1
        $('imageScale').value = String(general.imageScale == null ? 0 : general.imageScale)
        $('imageFormat').value = general.imageFormat === 'jpg' ? 'jpg' : 'png'
        $('redHeaderNumber').checked = general.redHeaderNumber !== false
        $('rulesIncludeTables').checked = settings.rulesIncludeTables === true
        $('autoCheckUpdate').checked = general.autoCheckUpdate !== false
        showError('')
    }

    function save() {
        const rate = Number($('speakRate').value)
        if (!Number.isFinite(rate) || rate < 0.5 || rate > 2) {
            showError('朗读语速必须是 0.5-2 之间的数字')
            $('speakRate').focus()
            return
        }
        showError('')
        const scale = Number($('imageScale').value)
        settings.general.speakRate = rate
        settings.general.imageScale = isNaN(scale) ? 0 : scale
        settings.general.imageFormat = $('imageFormat').value === 'jpg' ? 'jpg' : 'png'
        settings.general.redHeaderNumber = $('redHeaderNumber').checked
        settings.rulesIncludeTables = $('rulesIncludeTables').checked
        settings.general.autoCheckUpdate = $('autoCheckUpdate').checked
        GwSettings.save(settings)
        dirty = false
        window.close()
    }

    function cancel() {
        if (dirty && !confirm('有未保存的修改，确定关闭？')) return
        window.close()
    }

    fill()
    document.addEventListener('input', function () { dirty = true; showError('') })
    document.addEventListener('change', function () { dirty = true; showError('') })
    $('save').addEventListener('click', save)
    $('cancel').addEventListener('click', cancel)
    if (window.GwDialog) window.GwDialog.bind({ save: save, cancel: cancel })
})(window)
