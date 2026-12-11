(function () {
    const $ = function (id) { return document.getElementById(id) }
    const settings = GwSettings.get()
    let dirty = false

    function showError(message) {
        $('error').textContent = message || ''
    }

    function save() {
        const lines = $('replaceRules').value
            .split(/\r?\n/)
            .map(function (line) { return line.trim() })
            .filter(function (line) { return line.length > 0 })
        const invalid = lines.find(function (line) {
            const left = line.substring(0, line.indexOf('=>')).trim()
            return line.indexOf('=>') <= 0 || !left.replace(/^\*/, '').trim()
        })
        if (invalid) {
            showError('替换规则格式有误：' + invalid + '\n请使用“查找 => 替换”的格式')
            $('replaceRules').focus()
            return
        }
        showError('')
        settings.replaceRules = lines
        GwSettings.save(settings)
        dirty = false
        window.close()
    }

    function cancel() {
        if (dirty && !confirm('有未保存的修改，确定关闭？')) return
        window.close()
    }

    function resetRules() {
        if (!confirm('将恢复为内置规则，当前编辑内容会被覆盖。\n继续？')) return
        const builtin = GwSettings.BUILTIN_REPLACE_RULES || []
        $('replaceRules').value = builtin.join('\n')
        dirty = true
    }

    $('replaceRules').value = (settings.replaceRules || []).join('\n')
    document.addEventListener('input', function () { dirty = true; showError('') })
    document.addEventListener('change', function () { dirty = true; showError('') })
    $('resetRules').addEventListener('click', resetRules)
    $('save').addEventListener('click', save)
    $('cancel').addEventListener('click', cancel)
    if (window.GwDialog) window.GwDialog.bind({ save: save, cancel: cancel })
})(window)
