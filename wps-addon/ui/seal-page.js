(function () {
    function $(id) {
        return document.getElementById(id)
    }

    function readNumber(id, fallback) {
        const value = Number($(id).value)
        return Number.isFinite(value) ? value : fallback
    }

    function fill() {
        const seal = GwSettings.get().seal
        $('path').value = seal.path || ''
        $('mode').value = seal.mode || 'embed'
        $('size').value = seal.size
        $('position').value = seal.position || 'bottom-right'
        $('offsetX').value = seal.offsetX
        $('offsetY').value = seal.offsetY
        $('everyPage').checked = !!seal.everyPage
        $('behindText').checked = seal.behindText !== false
    }

    function collect() {
        const current = GwSettings.get().seal
        const size = readNumber('size', current.size)
        return {
            path: $('path').value.trim(),
            mode: $('mode').value,
            size: size > 0 ? size : current.size,
            position: $('position').value,
            offsetX: readNumber('offsetX', 0),
            offsetY: readNumber('offsetY', 0),
            everyPage: $('everyPage').checked,
            behindText: $('behindText').checked
        }
    }

    function apply() {
        const options = collect()
        if (!options.path) {
            alert('请先选择公章图片')
            return
        }

        const settings = GwSettings.get()
        settings.seal = options
        GwSettings.save(settings)

        try {
            GwSeal.insertSeal(options)
            window.close()
        } catch (e) {
            GwApi.showError(e, '插入公章失败')
        }
    }

    $('browse').addEventListener('click', function () {
        const path = GwSeal.pickPicture()
        if (path) $('path').value = path
    })
    $('apply').addEventListener('click', apply)
    $('cancel').addEventListener('click', function () { window.close() })

    fill()
})(window)
