(function (global) {
    function bind(options) {
        const settings = options || {}
        document.addEventListener('keydown', function (event) {
            if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return
            if (event.key === 'Escape') {
                event.preventDefault()
                if (settings.cancel) settings.cancel()
                else window.close()
                return
            }
            if (event.key !== 'Enter') return
            const target = event.target
            if (!target || target.tagName === 'TEXTAREA' || target.tagName === 'BUTTON' || target.tagName === 'SELECT') return
            if (settings.save) {
                event.preventDefault()
                settings.save()
            }
        })
    }

    global.GwDialog = { bind: bind }
})(window)
