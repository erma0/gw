(function (global) {
    function $(id) {
        return document.getElementById(id)
    }

    let closed = false

    function setProgress(done, total) {
        const max = total || 1
        const percent = Math.max(0, Math.min(100, Math.round((done / max) * 100)))
        $('percent').textContent = percent + '%'
        $('bar').classList.remove('loading')
        $('bar').firstElementChild.style.width = percent + '%'
    }

    function showClose() {
        $('actions').classList.add('show')
    }

    function closeWindow() {
        if (closed) return
        closed = true
        try { window.close() } catch (e) { }
    }

    async function run() {
        try {
            const result = await global.GwRules.fullFormatAsync({
                onProgress: function (done, total, text) {
                    setProgress(done, total)
                    if (text) $('status').textContent = text
                }
            })
            if (result && result.skipped) {
                closeWindow()
                return
            }
            if (result && result.aborted) {
                $('status').textContent = '排版已中止：文档内容发生变化'
                $('status').classList.add('error')
                showClose()
                return
            }
            $('percent').textContent = '100%'
            $('bar').classList.remove('loading')
            $('bar').firstElementChild.style.width = '100%'
            const seconds = result && result.elapsed ? (result.elapsed / 1000).toFixed(1) : ''
            $('status').textContent = '排版完成' + (seconds ? '，耗时 ' + seconds + ' 秒' : '')
            setTimeout(closeWindow, 900)
        } catch (e) {
            $('bar').classList.remove('loading')
            $('status').textContent = (e && e.message) || String(e)
            $('status').classList.add('error')
            showClose()
        }
    }

    $('close').addEventListener('click', closeWindow)
    run()
})(window)
