(function (global) {
    const KEY = 'xkl-gw-settings-v1'

    const DEFAULTS = {
        page: {
            top: 37,
            bottom: 35,
            left: 28,
            right: 26,
            footer: 24.7,
            chars: 28,
            lines: 22,
            lineSpacing: 28,
            allowLineSpacing: false,
            gongwenLayout: true,
            embedFonts: false,
            pageNumberStart: 1,
            pageNumberMode: 'outside'
        },
        fonts: {
            title: { name: '方正小标宋简体', size: 22, bold: false, italic: false },
            title1: { name: '黑体', size: 16, bold: false, italic: false },
            title2: { name: '楷体', size: 16, bold: false, italic: false },
            title3: { name: '仿宋', size: 16, bold: false, italic: false },
            title4: { name: '仿宋', size: 16, bold: false, italic: false },
            body: { name: '仿宋', size: 16, bold: false, italic: false },
            head: { name: '黑体', size: 16, bold: false, italic: false },
            name: { name: '楷体', size: 16, bold: false, italic: false },
            foot: { name: '仿宋', size: 14, bold: false, italic: false },
            pageNumber: { name: '宋体', size: 14, bold: false, italic: false }
        },
        general: {
            latinFont: 'Times New Roman',
            numberFont: 'Times New Roman',
            dpi: 200,
            speakRate: 1
        },
        seal: {
            path: '',
            mode: 'embed',
            size: 4.2,
            position: 'cursor',
            offsetX: 0,
            offsetY: 0,
            everyPage: false,
            behindText: false
        },
        rules: [],
        rulesAutoNumber: false,
        replaceRules: []
    }

    let cache = null

    function clone(value) {
        return JSON.parse(JSON.stringify(value))
    }

    function merge(base, patch) {
        if (!patch || typeof patch !== 'object') return base
        Object.keys(patch).forEach(function (key) {
            const value = patch[key]
            if (Array.isArray(value)) {
                base[key] = value.slice()
            } else if (value && typeof value === 'object') {
                base[key] = merge(base[key] && typeof base[key] === 'object' ? base[key] : {}, value)
            } else if (value !== undefined) {
                base[key] = value
            }
        })
        return base
    }

    function load() {
        try {
            const raw = localStorage.getItem(KEY)
            return raw ? merge(clone(DEFAULTS), JSON.parse(raw)) : clone(DEFAULTS)
        } catch (e) {
            console.warn('读取设置失败', e)
            return clone(DEFAULTS)
        }
    }

    function get() {
        if (!cache) cache = load()
        return cache
    }

    function save(settings) {
        cache = merge(clone(DEFAULTS), settings || {})
        localStorage.setItem(KEY, JSON.stringify(cache))
        return cache
    }

    function reset() {
        cache = clone(DEFAULTS)
        localStorage.removeItem(KEY)
        return cache
    }

    global.GwSettings = {
        DEFAULTS: DEFAULTS,
        get: get,
        save: save,
        reset: reset
    }
})(window)
