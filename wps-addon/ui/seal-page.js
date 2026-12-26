(function () {
    function $(id) {
        return document.getElementById(id)
    }

    function showError(message) {
        $('error').textContent = message || ''
    }

    function readNumber(id, fallback, min, max) {
        const raw = $(id).value.trim()
        if (!raw) return fallback
        const value = Number(raw)
        return Number.isFinite(value) && value >= min && value <= max ? value : NaN
    }

    function fill() {
        const seal = GwSettings.get().seal
        $('path').value = seal.path || ''
        $('mode').value = seal.mode || 'embed'
        $('size').value = seal.size
        $('position').value = seal.position || 'cursor'
        $('offsetX').value = seal.offsetX
        $('offsetY').value = seal.offsetY
        $('everyPage').checked = !!seal.everyPage
        $('behindText').checked = seal.behindText !== false
    }

    function collect() {
        const current = GwSettings.get().seal
        const size = readNumber('size', current.size, 0.5, 30)
        const offsetX = readNumber('offsetX', 0, -30, 30)
        const offsetY = readNumber('offsetY', 0, -30, 30)

        if (Number.isNaN(size)) {
            showError('公章大小必须是 0.5-30 cm')
            $('size').focus()
            return null
        }
        if (Number.isNaN(offsetX) || Number.isNaN(offsetY)) {
            showError('偏移量必须是 -30 到 30 cm 之间的数字')
            $('offsetX').focus()
            return null
        }

        showError('')

        return {
            path: $('path').value.trim(),
            mode: $('mode').value,
            size: size,
            position: $('position').value,
            offsetX: offsetX,
            offsetY: offsetY,
            everyPage: $('everyPage').checked,
            behindText: $('behindText').checked
        }
    }

    const revision = GwSettings.revision ? GwSettings.revision() : ''

    function apply() {
        const options = collect()
        if (!options) return
        if (!options.path) {
            showError('请先选择公章图片')
            $('path').focus()
            return
        }

        showError('')
        try {
            GwSeal.insertSeal(options)
        } catch (e) {
            GwApi.showError(e, '插入公章失败，设置未保存')
            return
        }

        try {
            GwSettings.patch({ seal: options }, { revision: revision })
        } catch (e) {
            if (e && e.code === 'revision-changed') {
                showError(e.message)
                return
            }
            console.warn('保存公章设置失败', e)
        }
        window.close()
    }

    $('browse').addEventListener('click', function () {
        const path = GwSeal.pickPicture()
        if (path) $('path').value = path
        showError('')
    })
    $('apply').addEventListener('click', apply)
    $('cancel').addEventListener('click', function () { window.close() })
    document.addEventListener('input', function () { showError('') })
    document.addEventListener('change', function () { showError('') })
    if (window.GwDialog) window.GwDialog.bind({ save: apply, cancel: function () { window.close() } })

    fill()
})(window)
