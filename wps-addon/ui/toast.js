(function (global) {
    const params = new URLSearchParams(global.location.search)
    const docKey = params.get('key') || 'default'
    const initialText = params.get('text') || ''
    const initialDuration = Number(params.get('duration')) || 2200
    const KEY = 'gwToast:' + docKey
    const OPEN_KEY = 'gwToastOpen:' + docKey
    const SEEN_KEY = 'gwToastSeen:' + docKey
    const storage = global.wps && global.wps.PluginStorage

    let shownId = ''
    let closed = false
    let displayUntil = 0
    let lastSeen = 0

    function readPayload() {
        if (!storage) return null
        try {
            const raw = storage.getItem(KEY)
            return raw ? JSON.parse(raw) : null
        } catch (e) {
            return null
        }
    }

    function heartbeat(force) {
        const now = Date.now()
        if (!force && now - lastSeen < 250) return
        lastSeen = now
        try { if (storage) storage.setItem(SEEN_KEY, String(now)) } catch (e) { }
    }

    function close() {
        if (closed) return
        closed = true
        try {
            if (storage) {
                storage.setItem(OPEN_KEY, '0')
                storage.setItem(SEEN_KEY, '0')
            }
        } catch (e) { }
        try { window.close() } catch (e) { }
    }

    function render(payload) {
        document.getElementById('text').textContent = payload.text || ''
        const now = Date.now()
        const duration = Number(payload.duration)
        if (duration > 0) {
            displayUntil = now + duration
        } else {
            displayUntil = Math.max(payload.expire || 0, now + 900)
        }
        const life = document.getElementById('life')
        const remain = Math.max(400, displayUntil - now)
        life.style.animation = 'none'
        void life.offsetWidth
        life.style.animation = 'gw-life ' + remain + 'ms linear forwards'
    }

    function tick() {
        if (closed) return
        heartbeat(false)
        const payload = readPayload()
        if (!payload) {
            if (initialText && Date.now() < displayUntil) {
                setTimeout(tick, 100)
                return
            }
            close()
            return
        }
        if (payload.id !== shownId) {
            shownId = payload.id
            render(payload)
        }
        if (Date.now() >= displayUntil) {
            close()
            return
        }
        setTimeout(tick, 100)
    }

    try { if (storage) storage.setItem(OPEN_KEY, '1') } catch (e) { }
    heartbeat(true)
    document.addEventListener('click', close)
    window.addEventListener('beforeunload', function () {
        try {
            if (storage) {
                storage.setItem(OPEN_KEY, '0')
                storage.setItem(SEEN_KEY, '0')
            }
        } catch (e) { }
    })
    if (initialText) {
        render({
            id: 'initial',
            text: initialText,
            duration: initialDuration,
            expire: Date.now() + initialDuration
        })
    }
    tick()
})(window)
