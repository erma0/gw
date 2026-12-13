(function (global) {
    const KEY = 'xkl-gw-settings-v1'
    const REV_KEY = KEY + ':rev'
    const SETTINGS_VERSION = 3

    // 行首 * 表示 Word 通配符，替换文本可用 \1、\2 引用
    const BUILTIN_REPLACE_RULES = [
        '* \\[([0-9]{1,8})\\] => 〔\\1〕',
        '* 【([0-9]{1,8})】 => 〔\\1〕',
        '... => ……',
        '--- => ——'
    ]

    const DEFAULTS = {
        version: SETTINGS_VERSION,
        page: {
            top: 37,
            bottom: 35,
            left: 28,
            right: 26,
            footer: 24.7,
            lineSpacing: 28,
            gongwenLayout: true,
            embedFonts: true,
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
            redHeaderNumber: true,
            imageScale: 0,
            imageFormat: 'png',
            speakRate: 1,
            speakVoice: '',
            autoCheckUpdate: true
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
        rulesVersion: 1,
        rulesAutoNumber: false,
        rulesIncludeTables: false,
        replaceRules: BUILTIN_REPLACE_RULES.slice(),
        replaceRulesMigrated: true
    }

    let cache = null
    let cacheRev = null

    function clone(value) {
        return JSON.parse(JSON.stringify(value))
    }

    function normalizeByType(base, patch) {
        if (Array.isArray(base)) {
            return Array.isArray(patch) ? patch.slice() : base.slice()
        }
        if (base && typeof base === 'object') {
            if (!patch || typeof patch !== 'object' || Array.isArray(patch)) return clone(base)
            const result = {}
            Object.keys(base).forEach(function (key) {
                result[key] = normalizeByType(base[key], patch[key])
            })
            Object.keys(patch).forEach(function (key) {
                if (!(key in result)) result[key] = patch[key]
            })
            return result
        }
        if (typeof base === 'number') {
            return typeof patch === 'number' && Number.isFinite(patch) ? patch : base
        }
        if (typeof base === 'boolean') return typeof patch === 'boolean' ? patch : base
        if (typeof base === 'string') return typeof patch === 'string' ? patch : base
        return patch === undefined ? base : patch
    }

    // v2 及更早版本可能把西文默认值留成 Arial（WPS/Word 的默认西文）或空串。
    // 公文场景统一回 Times New Roman，只迁移这两个值，不动用户自选的其他字体。
    function migrate(parsed) {
        const version = Number(parsed.version) || 1
        if (version >= SETTINGS_VERSION) return false
        const general = parsed.general
        if (general && typeof general === 'object') {
            const latin = String(general.latinFont == null ? '' : general.latinFont).trim()
            const number = String(general.numberFont == null ? '' : general.numberFont).trim()
            if (!latin || latin.toLowerCase() === 'arial') general.latinFont = 'Times New Roman'
            if (!number || number.toLowerCase() === 'arial') general.numberFont = general.latinFont || 'Times New Roman'
        }
        parsed.version = SETTINGS_VERSION
        return true
    }

    function load() {
        try {
            const raw = localStorage.getItem(KEY)
            if (!raw) return clone(DEFAULTS)
            const parsed = JSON.parse(raw)
            if (!parsed || typeof parsed !== 'object') return clone(DEFAULTS)

            const migrated = migrate(parsed)

            // 旧版内置 4 条是硬编码的；迁移成可编辑列表，保留旧自定义规则
            const builtinEnabled = parsed.replaceBuiltinEnabled !== false
            delete parsed.replaceBuiltinEnabled
            if (parsed.replaceRulesMigrated !== true) {
                const existing = Array.isArray(parsed.replaceRules) ? parsed.replaceRules : []
                const custom = existing.filter(function (line) {
                    return typeof line === 'string' && line.trim() &&
                        BUILTIN_REPLACE_RULES.indexOf(line.trim()) < 0
                }).map(function (line) { return line.trim() })
                parsed.replaceRules = (builtinEnabled ? BUILTIN_REPLACE_RULES : []).concat(custom)
                parsed.replaceRulesMigrated = true
            }

            const data = normalizeByType(DEFAULTS, parsed)
            if (data.page) delete data.page.pageNumberStart
            if (data.general) delete data.general.dpi
            if (migrated) {
                try { localStorage.setItem(KEY, JSON.stringify(data)) } catch (e) { }
            }
            return data
        } catch (e) {
            console.warn('读取设置失败', e)
            return clone(DEFAULTS)
        }
    }

    function get() {
        let rev = ''
        try { rev = localStorage.getItem(REV_KEY) || '' } catch (e) { }
        if (!cache || rev !== cacheRev) {
            cache = load()
            cacheRev = rev
        }
        return cache
    }

    function save(settings) {
        cache = normalizeByType(DEFAULTS, settings || {})
        localStorage.setItem(KEY, JSON.stringify(cache))
        cacheRev = String(Date.now()) + '-' + Math.random().toString(36).slice(2, 8)
        try { localStorage.setItem(REV_KEY, cacheRev) } catch (e) { }
        return cache
    }

    function revision() {
        try { return localStorage.getItem(REV_KEY) || '' } catch (e) { return '' }
    }

    if (typeof global.addEventListener === 'function') {
        global.addEventListener('storage', function (event) {
            if (!event || event.key === null || event.key === KEY) cache = null
        })
    }

    const api = {
        DEFAULTS: DEFAULTS,
        BUILTIN_REPLACE_RULES: BUILTIN_REPLACE_RULES,
        get: get,
        save: save,
        revision: revision
    }

    global.GwSettings = api
})(window)
