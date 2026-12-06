(function (global) {
    const KEY = 'gwToast'
    const OPEN_KEY = 'gwToastOpen'
    const storage = global.wps && global.wps.PluginStorage

    let shownId = ''
    let closed = false

    function readPayload() {
        if (!storage) return null
        try {
            const raw = storage.getItem(KEY)
            return raw ? JSON.parse(raw) : null
        } catch (e) {
            return null
        }
    }

    function close() {
        if (closed) return
        closed = true
        try { if (storage) storage.setItem(OPEN_KEY, '0') } catch (e) { }
        try { window.close() } catch (e) { }
    }

    function render(payload) {
        document.getElementById('text').textContent = payload.text || ''
        const life = document.getElementById('life')
        const remain = Math.max(400, (payload.expire || 0) - Date.now())
        life.style.animation = 'none'
        void life.offsetWidth
        life.style.animation = 'gw-life ' + remain + 'ms linear forwards'
    }

    function tick() {
        if (closed) return
        const payload = readPayload()
        if (!payload) {
            close()
            return
        }
        if (payload.id !== shownId) {
            shownId = payload.id
            render(payload)
        }
        if (payload.expire && Date.now() >= payload.expire) {
            close()
            return
        }
        setTimeout(tick, 100)
    }

    try { if (storage) storage.setItem(OPEN_KEY, '1') } catch (e) { }
    document.addEventListener('click', close)
    window.addEventListener('beforeunload', function () {
        try { if (storage) storage.setItem(OPEN_KEY, '0') } catch (e) { }
    })
    tick()
})(window)
