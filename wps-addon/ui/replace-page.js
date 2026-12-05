(function () {
    const $ = function (id) { return document.getElementById(id) }
    const settings = GwSettings.get()
    let dirty = false

    function save() {
        const lines = $('replaceRules').value
            .split(/\r?\n/)
            .map(function (line) { return line.trim() })
            .filter(function (line) { return line.length > 0 })
        const invalid = lines.find(function (line) {
            return line.indexOf('=>') <= 0 || !line.substring(0, line.indexOf('=>')).trim()
        })
        if (invalid) {
            alert('替换规则格式有误：' + invalid + '\n请使用“查找 => 替换”的格式')
            return
        }
        settings.replaceRules = lines
        GwSettings.save(settings)
        dirty = false
        window.close()
    }

    function cancel() {
        if (dirty && !confirm('有未保存的修改，确定关闭？')) return
        window.close()
    }

    $('replaceRules').value = (settings.replaceRules || []).join('\n')
    document.addEventListener('input', function () { dirty = true })
    $('save').addEventListener('click', save)
    $('cancel').addEventListener('click', cancel)
    if (window.GwDialog) window.GwDialog.bind({ save: save, cancel: cancel })
})(window)
