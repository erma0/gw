(function () {
    const PRESETS = {
        blank: ['removeParagraphLeadingSpaces', 'removeEmptyLines', 'removeBlankPages'],
        layout: ['removeEmptyLines', 'removePageBreaks', 'reflowParagraphs', 'convertLineBreaksToParagraphs'],
        final: ['removeHyperlinks', 'removeTableEmptyRows', 'removeHeaderWatermark']
    }

    function $(id) {
        return document.getElementById(id)
    }

    function boxes() {
        return Array.prototype.slice.call(document.querySelectorAll('input[data-action]'))
    }

    function selectedActions() {
        return boxes().filter(function (box) {
            return box.checked
        }).map(function (box) {
            return box.getAttribute('data-action')
        })
    }

    function updateCount() {
        $('selectedCount').textContent = '已选 ' + selectedActions().length + ' 项'
    }

    function setError(message) {
        const error = $('error')
        error.textContent = message || ''
        error.hidden = !message
    }

    function setStatus(text, failed) {
        const status = $('status')
        status.textContent = text
        status.className = failed ? 'status error-text' : 'status'
    }

    function applyPreset(name) {
        const preset = PRESETS[name] || []
        boxes().forEach(function (box) {
            box.checked = preset.indexOf(box.getAttribute('data-action')) >= 0
        })
        setError('')
        updateCount()
    }

    function run() {
        const actions = selectedActions()
        if (!actions.length) {
            setError('请至少选择一项')
            return
        }
        setError('')
        if (!confirm('将依次执行 ' + actions.length + ' 项清理操作，是否继续？')) return

        setStatus('正在执行…', false)
        const result = window.GwClean.runBatch(actions)
        const seconds = ((result.totalMs || 0) / 1000).toFixed(1)
        const text = (result.failed
            ? '完成 ' + result.done + ' 项，' + result.failed + ' 项失败'
            : '已完成 ' + result.done + ' 项') + '，耗时 ' + seconds + ' 秒'
        setStatus(text, !!result.failed)
        if (result.errors && result.errors.length) {
            setError(text + '\n' + result.errors.map(function (item) {
                return '• ' + item.name + '：' + item.message
            }).join('\n'))
        }
    }

    $('run').addEventListener('click', run)
    $('close').addEventListener('click', function () { window.close() })
    $('selectAll').addEventListener('click', function () {
        boxes().forEach(function (box) { box.checked = true })
        setError('')
        updateCount()
    })
    $('clearAll').addEventListener('click', function () {
        boxes().forEach(function (box) { box.checked = false })
        setError('')
        updateCount()
    })
    document.querySelectorAll('[data-preset]').forEach(function (button) {
        button.addEventListener('click', function () {
            applyPreset(button.getAttribute('data-preset'))
        })
    })
    document.addEventListener('change', function (event) {
        if (event.target && event.target.matches('input[data-action]')) {
            setError('')
            updateCount()
        }
    })
    document.addEventListener('keydown', function (event) {
        if (event.key !== 'Escape') return
        event.preventDefault()
        window.close()
    })

    updateCount()
})()
