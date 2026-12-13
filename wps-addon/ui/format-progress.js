(function (global) {
    const params = new URLSearchParams(global.location.search)
    const jobId = params.get('job') || ''
    const docKey = params.get('doc') || 'default'
    const JOB_KEY = 'gwFormatJob:' + docKey + ':' + jobId
    const CANCEL_KEY = 'gwFormatCancel:' + docKey + ':' + jobId
    const storage = global.wps && global.wps.PluginStorage
    const titleText = params.get('title') || '一键排版'

    let closed = false
    let lastState = ''

    function $(id) {
        return document.getElementById(id)
    }

    $('title').textContent = titleText

    function readJob() {
        if (!storage) return null
        try {
            return JSON.parse(storage.getItem(JOB_KEY) || 'null')
        } catch (e) {
            return null
        }
    }

    function setBar(percent, loading) {
        const bar = $('bar')
        bar.classList.toggle('loading', !!loading)
        bar.firstElementChild.style.width = Math.max(0, Math.min(100, percent)) + '%'
    }

    function closeWindow() {
        if (closed) return
        closed = true
        try { window.close() } catch (e) { }
    }

    function cancel() {
        if (closed) return
        try { if (storage) storage.setItem(CANCEL_KEY, '1') } catch (e) { }
        $('cancel').disabled = true
        $('status').textContent = '正在取消…'
        setBar(0, true)
    }

    function terminal(state, job) {
        if (lastState === state) return
        lastState = state
        $('cancel').hidden = true
        $('close').hidden = false
        $('bar').classList.remove('loading')
        if (state === 'done') {
            setBar(100, false)
            $('percent').textContent = '100%'
            const seconds = job.elapsed ? (job.elapsed / 1000).toFixed(1) : ''
            const summary = job.summary ? '：' + job.summary : ''
            const doneText = job.doneText || '完成'
            $('status').textContent = doneText + summary + (seconds ? '，耗时 ' + seconds + ' 秒' : '')
            setTimeout(closeWindow, 1600)
        } else if (state === 'skipped') {
            $('status').textContent = job.text || '文档已是目标格式，未写回'
            setTimeout(closeWindow, 1200)
        } else if (state === 'cancelled') {
            $('status').textContent = job.cancelText || '已取消'
            setTimeout(closeWindow, 700)
        } else if (state === 'aborted') {
            $('status').textContent = job.text || '排版已中止：文档内容发生变化'
            $('status').classList.add('error')
            setTimeout(closeWindow, 3000)
        } else if (state === 'error') {
            $('status').textContent = job.text || '处理失败'
            $('status').classList.add('error')
        }
    }

    function tick() {
        if (closed || lastState === 'error') return
        const job = readJob()
        if (!job) {
            if (!lastState) {
                $('status').textContent = '任务已失效，请重新执行'
                $('status').classList.add('error')
                $('cancel').hidden = true
                $('close').hidden = false
            }
            return
        }
        if (job.state === 'running') {
            if (job.cancelable === false) $('cancel').hidden = true
            const total = job.total || 1
            const percent = Math.round(((job.done || 0) / total) * 100)
            $('percent').textContent = percent + '%'
            setBar(percent, job.total === 0)
            if (job.text) $('status').textContent = job.text
        } else {
            terminal(job.state, job)
        }
        setTimeout(tick, 120)
    }

    $('cancel').addEventListener('click', cancel)
    $('close').addEventListener('click', closeWindow)
    window.addEventListener('beforeunload', function () {
        // 关窗即取消，避免后台排版继续执行；任务已完成或已清理时不再写取消标记
        try {
            if (closed || lastState !== '' || !storage) return
            const job = readJob()
            if (!job || job.state !== 'running') return
            storage.setItem(CANCEL_KEY, '1')
        } catch (e) { }
    })

    if (!jobId || !storage) {
        $('status').textContent = '任务参数无效'
        $('status').classList.add('error')
        $('cancel').hidden = true
        $('close').hidden = false
        return
    }
    tick()
})(window)
