(function () {
    const api = window.GwApi

    function $(id) {
        return document.getElementById(id)
    }

    function boxes() {
        return Array.prototype.slice.call(document.querySelectorAll('input[data-action]'))
    }

    function run() {
        const actions = boxes().filter(function (box) {
            return box.checked
        }).map(function (box) {
            return box.getAttribute('data-action')
        })

        if (!actions.length) {
            $('status').textContent = '请至少选择一项'
            return
        }
        if (!confirm('将依次执行 ' + actions.length + ' 项清理操作，是否继续？')) return

        const result = window.GwClean.runBatch(actions)
        const seconds = ((result.totalMs || 0) / 1000).toFixed(1)
        const text = (result.failed
            ? '完成 ' + result.done + ' 项，' + result.failed + ' 项失败'
            : '已完成 ' + result.done + ' 项') + '，耗时 ' + seconds + ' 秒'
        $('status').textContent = text
        api.getApp().StatusBar = text
        if (result.errors && result.errors.length) {
            alert(text + '\n\n' + result.errors.map(function (item) {
                return '• ' + item.name + '：' + item.message
            }).join('\n'))
        }
    }

    $('run').addEventListener('click', run)
    $('close').addEventListener('click', function () { window.close() })
    $('selectAll').addEventListener('click', function () {
        boxes().forEach(function (box) { box.checked = true })
    })
    $('clearAll').addEventListener('click', function () {
        boxes().forEach(function (box) { box.checked = false })
    })
    document.addEventListener('keydown', function (event) {
        if (event.key !== 'Escape') return
        event.preventDefault()
        window.close()
    })
})()
