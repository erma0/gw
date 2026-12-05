(function (global) {
    const api = global.GwApi
    let canceled = false
    let finished = false

    function $(id) {
        return document.getElementById(id)
    }

    function setProgress(done, total, text) {
        const max = total || 1
        $('bar').max = max
        $('bar').value = done
        $('percent').textContent = Math.round((done / max) * 100) + '%'
        if (text) $('status').textContent = text
    }

    async function run() {
        try {
            const result = await global.GwRules.fullFormatAsync({
                isCanceled: function () { return canceled },
                onProgress: setProgress
            })
            finished = true
            const stopped = result && result.canceled
            const summary = result && result.summary
            $('status').textContent = (stopped ? '已停止' : '已完成') + (summary ? '：' + summary : '')
            $('bar').value = $('bar').max
            $('percent').textContent = '100%'
            setTimeout(function () {
                try { window.close() } catch (e) { }
            }, 900)
        } catch (e) {
            finished = true
            api.showError(e, '一键排版失败')
        }
    }

    $('cancel').addEventListener('click', function () {
        if (finished) return
        canceled = true
        $('status').textContent = '正在停止…'
    })

    document.addEventListener('keydown', function (event) {
        if (event.key !== 'Escape') return
        event.preventDefault()
        $('cancel').click()
    })

    run()
})(window)
