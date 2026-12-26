(function () {
    const $ = function (id) { return document.getElementById(id) }
    const settings = GwSettings.get()
    const activeTemplateId = settings.activeTemplateId
    const revision = GwSettings.revision ? GwSettings.revision() : ''
    let dirty = false

    // 版本号由打开窗口的一方通过 ?v= 传入，避免在页面里再写一份
    const version = new URLSearchParams(location.search).get('v')
    if (version) $('version').textContent = '版本 v' + version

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
        $('iconTheme').value = general.iconTheme === 'black' ? 'black' : 'blue'
        $('redHeaderNumber').checked = general.redHeaderNumber !== false
        $('rulesIncludeTables').checked = settings.rulesIncludeTables === true
        $('autoCheckUpdate').checked = general.autoCheckUpdate !== false
        const compile = settings.compile || {}
        $('compileAutoPageBreak').checked = compile.autoPageBreak === true
        $('compileAutoBlankLine').checked = compile.autoBlankLine === true
        $('attachmentAutoPageBreak').checked = settings.attachmentAutoPageBreak === true
        $('attachmentAutoBlankLine').checked = settings.attachmentAutoBlankLine === true
        $('titleAutoBlankLine').checked = settings.titleAutoBlankLine === true
        $('signatureAutoBlankLine').checked = settings.signatureAutoBlankLine === true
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
        // 只写本页负责的字段，避免旧快照覆盖其他窗口的修改；
        // 表格段落属于当前模板快照，模板期间被切换时放弃保存
        try {
            GwSettings.patch({
                general: {
                    speakRate: rate,
                    speakVoice: $('speakVoice').value || '',
                    imageScale: isNaN(scale) ? 0 : scale,
                    imageFormat: $('imageFormat').value === 'jpg' ? 'jpg' : 'png',
                    iconTheme: $('iconTheme').value === 'black' ? 'black' : 'blue',
                    redHeaderNumber: $('redHeaderNumber').checked,
                    autoCheckUpdate: $('autoCheckUpdate').checked
                },
                compile: {
                    autoPageBreak: $('compileAutoPageBreak').checked,
                    autoBlankLine: $('compileAutoBlankLine').checked
                },
                rulesIncludeTables: $('rulesIncludeTables').checked,
                attachmentAutoPageBreak: $('attachmentAutoPageBreak').checked,
                attachmentAutoBlankLine: $('attachmentAutoBlankLine').checked,
                titleAutoBlankLine: $('titleAutoBlankLine').checked,
                signatureAutoBlankLine: $('signatureAutoBlankLine').checked
            }, { activeTemplateId: activeTemplateId, revision: revision })
        } catch (e) {
            if (e && (e.code === 'template-changed' || e.code === 'revision-changed')) {
                showError(e.message)
                return
            }
            throw e
        }
        dirty = false
        invalidateRibbon()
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
        } catch (e) { }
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
