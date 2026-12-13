(function () {
    const $ = function (id) { return document.getElementById(id) }
    const settings = GwSettings.get()
    let dirty = false

    function showError(message) {
        $('error').textContent = message || ''
    }

    function fillVoices() {
        const select = $('speakVoice')
        if (!select) return
        const synth = window.speechSynthesis
        let voices = []
        if (synth && typeof synth.getVoices === 'function') {
            voices = Array.prototype.slice.call(synth.getVoices() || [])
            const chinese = voices.filter(function (voice) { return /^zh/i.test(voice.lang || '') })
            if (chinese.length) voices = chinese
        }

        const saved = settings.general.speakVoice || ''
        const current = select.value || saved
        select.innerHTML = ''
        const fallback = document.createElement('option')
        fallback.value = ''
        fallback.textContent = '系统默认'
        select.appendChild(fallback)

        let matched = false
        voices.forEach(function (voice) {
            const option = document.createElement('option')
            option.value = voice.name
            option.textContent = voice.name
            if (voice.name === current) matched = true
            select.appendChild(option)
        })
        if (current && !matched) {
            const option = document.createElement('option')
            option.value = current
            option.textContent = current + '（当前不可用）'
            select.appendChild(option)
        }
        select.value = current
    }

    function fill() {
        const general = settings.general
        $('speakRate').value = general.speakRate || 1
        fillVoices()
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
        settings.general.speakVoice = $('speakVoice').value || ''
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
    try {
        if (window.speechSynthesis) window.speechSynthesis.onvoiceschanged = fillVoices
    } catch (e) { }
    document.addEventListener('input', function () { dirty = true; showError('') })
    document.addEventListener('change', function () { dirty = true; showError('') })
    $('save').addEventListener('click', save)
    $('cancel').addEventListener('click', cancel)
    if (window.GwDialog) window.GwDialog.bind({ save: save, cancel: cancel })
})(window)
