(function () {
    const $ = function (id) { return document.getElementById(id) }
    const STATUS_TEXT = { supported: '可用', degraded: '降级', unavailable: '不可用' }
    let report = null

    function line(label, value, status) {
        const row = document.createElement('div')
        row.className = 'kv-row'
        const key = document.createElement('span')
        key.className = 'kv-key'
        key.textContent = label
        const val = document.createElement('span')
        val.className = 'kv-value'
        val.textContent = value || '—'
        if (status) {
            const badge = document.createElement('span')
            badge.className = 'kv-badge kv-' + status
            badge.textContent = STATUS_TEXT[status] || status
            val.insertBefore(badge, val.firstChild)
        }
        row.appendChild(key)
        row.appendChild(val)
        return row
    }

    function clear(node) {
        while (node.firstChild) node.removeChild(node.firstChild)
    }

    function render() {
        if (!window.GwPlatform) {
            $('summary').textContent = '诊断模块未加载'
            return
        }
        report = GwPlatform.diagnostics()
        const summary = $('summary')
        clear(summary)
        summary.appendChild(line('操作系统', report.os))
        summary.appendChild(line('WPS 版本', report.wpsVersion || '未知'))
        summary.appendChild(line('排版后端', report.backend.backend === 'xml'
            ? 'XML 快路径' : (report.backend.backend === 'com' ? 'COM 回退' : '无文档'),
            report.backend.backend === 'xml' ? 'supported' : 'degraded'))
        summary.appendChild(line('回退原因', report.backend.reason || '无'))

        const caps = $('caps')
        clear(caps)
        report.capabilities.forEach(function (item) {
            caps.appendChild(line(item.label, item.detail || '', item.status))
        })

        const failures = $('failures')
        clear(failures)
        if (!report.failures.length) {
            failures.appendChild(line('暂无', ''))
        } else {
            report.failures.slice().reverse().forEach(function (item) {
                failures.appendChild(line(item.scope, item.reason + '（' + item.time + '）',
                    item.scope === 'settings' ? 'unavailable' : 'degraded'))
            })
        }
        $('hint').textContent = '检测时间 ' + new Date().toLocaleTimeString()
    }

    function copyReport() {
        if (!report) render()
        const text = JSON.stringify(report, null, 2)
        let copied = false
        try { copied = window.GwPlatform ? GwPlatform.copyText(text) : false } catch (e) { }
        $('hint').textContent = copied ? '诊断报告已复制' : '复制失败，请检查剪贴板权限'
    }

    $('refresh').addEventListener('click', render)
    $('copy').addEventListener('click', copyReport)
    $('close').addEventListener('click', function () { window.close() })
    render()
})(window)