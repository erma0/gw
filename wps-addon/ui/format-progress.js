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

    function formatSeconds(ms) {
        const value = Number(ms) || 0
        if (value <= 0) return ''
        if (value < 100) return '<0.1 秒'
        return (value / 1000).toFixed(1) + ' 秒'
    }

    function showResult(job) {
        $('progressView').hidden = true
        $('resultView').hidden = false
        $('resultTitle').textContent = job.doneText || '完成'
        $('resultTime').textContent = formatSeconds(job.elapsed)

        const details = job.details && typeof job.details === 'object' ? job.details : null
        const meta = []
        if (details) {
            if (Number(details.compileCount) > 0) meta.push('汇编 ' + details.compileCount + ' 篇')
            if (Number(details.total) > 0) meta.push('共 ' + details.total + ' 段')
        }
        $('resultMeta').textContent = meta.join(' · ')

        const chips = $('resultChips')
        chips.textContent = ''
        if (details && Array.isArray(details.groups)) {
            details.groups.forEach(function (group) {
                if (!group || !group.label) return
                const chip = document.createElement('span')
                chip.className = 'result-chip'
                chip.appendChild(document.createTextNode(group.label))
                const count = document.createElement('b')
                count.textContent = String(group.count)
                chip.appendChild(count)
                chips.appendChild(chip)
            })
        }
        const summary = job.summary ? String(job.summary) : ''
        $('resultText').textContent = !chips.childNodes.length ? summary : ''
        $('resultWarning').textContent = job.warning ? String(job.warning) : ''
    }

    function terminal(state, job) {
        if (lastState === state) return
        lastState = state
        $('cancel').hidden = true
        $('close').hidden = false
        $('bar').classList.remove('loading')
        if (state === 'done') {
            showResult(job)
            setTimeout(closeWindow, 2400)
        } else if (state === 'skipped') {
            $('status').textContent = job.text || '文档已是目标格式，未写回'
            setTimeout(closeWindow, 1600)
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