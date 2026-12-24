(function (global) {
    const KEY = 'xkl-gw-settings-v1'
    const REV_KEY = KEY + ':rev'
    const SETTINGS_VERSION = 6
    const DEFAULT_TEMPLATE_ID = 'tpl-gongwen'
    const DEFAULT_TEMPLATE_NAME = '公文'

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
            attachmentLabel: { name: '黑体', size: 16, bold: false, italic: false },
            attachmentTitle: { name: '方正小标宋简体', size: 22, bold: false, italic: false },
            head: { name: '黑体', size: 16, bold: false, italic: false },
            name: { name: '楷体', size: 16, bold: false, italic: false },
            foot: { name: '仿宋', size: 14, bold: false, italic: false },
            caption: { name: '仿宋', size: 12, bold: false, italic: false },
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
        // 校对是全局工具设置，不进多模板快照（与 seal、replaceRules 同类）
        proofread: {
            base: { typo: true, punct: true, format: true, spacing: false },
            includeTables: false,
            applyMode: 'direct',
            batchHighConfidenceOnly: false,
            disabledRules: [],
            whitelist: [],
            ai: {
                enabledByDefault: false,
                noticeAccepted: false,
                providerId: 'siliconflow',
                providers: [],
                temperature: 0,
                timeout: 60,
                retries: 1,
                batchChars: 1500,
                maxTokens: 0,
                headers: {},
                extraBody: {},
                prompts: { proofread: '', rewrite: '', chat: '' }
            },
            chat: {
                applyMode: 'direct',
                preview: true,
                maxParagraphs: 30,
                maxChars: 3000,
                context: '128k',
                reasoning: 'off'
            }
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
        // 汇编排版是全局工作流偏好，不随模板切换
        compile: {
            appendToCurrent: true,
            autoPageBreak: false,
            autoBlankLine: false,
            autoToc: false
        },
        rules: [],
        rulesVersion: 1,
        rulesAutoNumber: false,
        rulesIncludeTables: false,
        attachmentAutoPageBreak: true,
        attachmentAutoBlankLine: true,
        titleAutoBlankLine: true,
        signatureAutoBlankLine: true,
        templates: [],
        activeTemplateId: '',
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

    // 模板只保存排版相关字段，公章、朗读、替换规则等其余设置全局共用
    function pickText(value, fallback) {
        return typeof value === 'string' && value ? value : fallback
    }

    function newTemplateId() {
        return 'tpl-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6)
    }

    function findTemplate(list, id) {
        if (!Array.isArray(list)) return null
        for (let i = 0; i < list.length; i++) {
            if (list[i].id === id) return list[i]
        }
        return null
    }

    function normalizeTemplate(source) {
        const data = source && typeof source === 'object' ? source : {}
        const general = data.general || {}
        return {
            id: pickText(data.id, '') || newTemplateId(),
            name: pickText(data.name, '').trim() || DEFAULT_TEMPLATE_NAME,
            page: clone(normalizeByType(DEFAULTS.page, data.page)),
            fonts: clone(normalizeByType(DEFAULTS.fonts, data.fonts)),
            rules: Array.isArray(data.rules) ? clone(data.rules) : [],
            rulesVersion: typeof data.rulesVersion === 'number' ? data.rulesVersion : DEFAULTS.rulesVersion,
            rulesAutoNumber: data.rulesAutoNumber === true,
            rulesIncludeTables: data.rulesIncludeTables === true,
            attachmentAutoPageBreak: data.attachmentAutoPageBreak !== false,
            attachmentAutoBlankLine: data.attachmentAutoBlankLine !== false,
            titleAutoBlankLine: data.titleAutoBlankLine !== false,
            signatureAutoBlankLine: data.signatureAutoBlankLine !== false,
            latinFont: pickText(data.latinFont, pickText(general.latinFont, DEFAULTS.general.latinFont)),
            numberFont: pickText(data.numberFont, pickText(general.numberFont, DEFAULTS.general.numberFont))
        }
    }

    function normalizeTemplateList(list) {
        if (!Array.isArray(list)) return []
        return list
            .filter(function (item) { return item && typeof item === 'object' && !Array.isArray(item) })
            .map(normalizeTemplate)
    }

    // 顶层字段始终是当前模板的快照，现有排版代码直接读 page/fonts/rules 即可
    function applyTemplate(settings, template) {
        settings.page = clone(template.page)
        settings.fonts = clone(template.fonts)
        settings.rules = clone(template.rules)
        settings.rulesVersion = template.rulesVersion
        settings.rulesAutoNumber = template.rulesAutoNumber
        settings.rulesIncludeTables = template.rulesIncludeTables
        settings.attachmentAutoPageBreak = template.attachmentAutoPageBreak !== false
        settings.attachmentAutoBlankLine = template.attachmentAutoBlankLine !== false
        settings.titleAutoBlankLine = template.titleAutoBlankLine !== false
        settings.signatureAutoBlankLine = template.signatureAutoBlankLine !== false
        settings.general.latinFont = template.latinFont
        settings.general.numberFont = template.numberFont
    }

    function captureTemplate(template, settings) {
        const general = settings.general || {}
        template.page = clone(normalizeByType(DEFAULTS.page, settings.page))
        template.fonts = clone(normalizeByType(DEFAULTS.fonts, settings.fonts))
        template.rules = Array.isArray(settings.rules) ? clone(settings.rules) : []
        template.rulesVersion = typeof settings.rulesVersion === 'number' ? settings.rulesVersion : DEFAULTS.rulesVersion
        template.rulesAutoNumber = settings.rulesAutoNumber === true
        template.rulesIncludeTables = settings.rulesIncludeTables === true
        template.attachmentAutoPageBreak = settings.attachmentAutoPageBreak !== false
        template.attachmentAutoBlankLine = settings.attachmentAutoBlankLine !== false
        template.titleAutoBlankLine = settings.titleAutoBlankLine !== false
        template.signatureAutoBlankLine = settings.signatureAutoBlankLine !== false
        template.latinFont = pickText(general.latinFont, DEFAULTS.general.latinFont)
        template.numberFont = pickText(general.numberFont, DEFAULTS.general.numberFont)
    }

    function uniqueTemplateName(list, base) {
        const name = String(base == null ? '' : base).trim() || DEFAULT_TEMPLATE_NAME
        let candidate = name
        let index = 2
        while (list.some(function (item) { return item.name === candidate })) {
            candidate = name + ' ' + index
            index++
        }
        return candidate
    }

    // 读取时把当前模板回填到顶层；没有模板（旧版设置）时用当前设置生成第一个模板
    function applyActiveTemplate(settings) {
        const source = Array.isArray(settings.templates) ? settings.templates : []
        const templates = normalizeTemplateList(source)
        let changed = !Array.isArray(settings.templates) || templates.length !== source.length
        settings.templates = templates

        let active = findTemplate(templates, settings.activeTemplateId)
        if (!active && templates.length) {
            active = templates[0]
            changed = true
        }
        if (!active) {
            const template = normalizeTemplate({ id: DEFAULT_TEMPLATE_ID, name: DEFAULT_TEMPLATE_NAME })
            captureTemplate(template, settings)
            settings.templates = [template]
            active = template
            changed = true
        }
        if (settings.activeTemplateId !== active.id) {
            settings.activeTemplateId = active.id
            changed = true
        }
        applyTemplate(settings, active)
        return changed
    }

    // 写入时把顶层字段同步回当前模板
    function syncActiveTemplate(settings) {
        const templates = normalizeTemplateList(settings.templates)
        settings.templates = templates
        let active = findTemplate(templates, settings.activeTemplateId)
        if (!active) {
            active = templates[0]
            if (!active) {
                active = normalizeTemplate({ id: DEFAULT_TEMPLATE_ID, name: DEFAULT_TEMPLATE_NAME })
                templates.push(active)
            }
            settings.activeTemplateId = active.id
        }
        captureTemplate(active, settings)
        applyTemplate(settings, active)
    }

    // v2 及更早版本可能把西文默认值留成 Arial（WPS/Word 的默认西文）或空串。
    // 公文场景统一回 Times New Roman，只迁移这两个值，不动用户自选的其他字体。
    function migrate(parsed) {
        let version = Number(parsed.version) || 1
        let changed = false
        if (version < 3) {
            const general = parsed.general
            if (general && typeof general === 'object') {
                const latin = String(general.latinFont == null ? '' : general.latinFont).trim()
                const number = String(general.numberFont == null ? '' : general.numberFont).trim()
                if (!latin || latin.toLowerCase() === 'arial') general.latinFont = 'Times New Roman'
                if (!number || number.toLowerCase() === 'arial') general.numberFont = general.latinFont || 'Times New Roman'
            }
            version = 3
            changed = true
        }
        // v4：附件自动分页与标题前空行原本一直执行，恢复为默认开启；之后关闭会按模板保存
        if (version < 4) {
            if (Array.isArray(parsed.templates)) {
                parsed.templates.forEach(function (template) {
                    if (!template || typeof template !== 'object') return
                    template.attachmentAutoPageBreak = true
                    template.attachmentAutoBlankLine = true
                })
            }
            parsed.attachmentAutoPageBreak = true
            parsed.attachmentAutoBlankLine = true
            version = 4
            changed = true
        }
        // v5：文件标题下自动空行新增为模板字段，旧模板按默认开启补齐
        if (version < 5) {
            if (Array.isArray(parsed.templates)) {
                parsed.templates.forEach(function (template) {
                    if (!template || typeof template !== 'object') return
                    template.titleAutoBlankLine = template.titleAutoBlankLine !== false
                })
            }
            version = 5
            changed = true
        }
        // v6：落款前自动空行新增为模板字段，旧模板按默认开启补齐
        if (version < 6) {
            if (Array.isArray(parsed.templates)) {
                parsed.templates.forEach(function (template) {
                    if (!template || typeof template !== 'object') return
                    template.signatureAutoBlankLine = template.signatureAutoBlankLine !== false
                })
            }
            version = 6
            changed = true
        }
        if (changed) parsed.version = version
        return changed
    }

    function freshSettings() {
        const data = normalizeByType(DEFAULTS, {})
        applyActiveTemplate(data)
        return data
    }

    function load() {
        try {
            const raw = localStorage.getItem(KEY)
            if (!raw) return freshSettings()
            const parsed = JSON.parse(raw)
            if (!parsed || typeof parsed !== 'object') return freshSettings()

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
            if (applyActiveTemplate(data) || migrated) {
                try { localStorage.setItem(KEY, JSON.stringify(data)) } catch (e) { }
            }
            return data
        } catch (e) {
            console.warn('读取设置失败', e)
            return freshSettings()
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
        const data = normalizeByType(DEFAULTS, settings || {})
        syncActiveTemplate(data)
        cache = data
        localStorage.setItem(KEY, JSON.stringify(cache))
        cacheRev = String(Date.now()) + '-' + Math.random().toString(36).slice(2, 8)
        try { localStorage.setItem(REV_KEY, cacheRev) } catch (e) { }
        return cache
    }

    function mergePatch(target, changes) {
        if (!changes || typeof changes !== 'object' || Array.isArray(changes)) return target
        Object.keys(changes).forEach(function (key) {
            const value = changes[key]
            if (value === undefined) return
            const current = target[key]
            if (value && typeof value === 'object' && !Array.isArray(value) &&
                current && typeof current === 'object' && !Array.isArray(current)) {
                mergePatch(current, value)
                return
            }
            target[key] = clone(value)
        })
        return target
    }

    // 按字段合并写入：先读最新设置，只覆盖 patch 给出的字段，避免并发窗口的改动被旧快照覆盖。
    // options.activeTemplateId 用于写入模板字段时确认活动模板未被其他窗口切换。
    function patch(changes, options) {
        const opts = options || {}
        const data = load()
        if (opts.activeTemplateId && data.activeTemplateId !== opts.activeTemplateId) {
            const err = new Error('当前排版模板已切换，请关闭后重新打开设置再保存。')
            err.code = 'template-changed'
            throw err
        }
        const previousActive = data.activeTemplateId
        mergePatch(data, changes)
        if (data.activeTemplateId !== previousActive) {
            const active = findTemplate(data.templates, data.activeTemplateId)
            if (active) applyTemplate(data, active)
            else data.activeTemplateId = previousActive
        }
        return save(data)
    }

    function revision() {
        try { return localStorage.getItem(REV_KEY) || '' } catch (e) { return '' }
    }

    // 模板列表只暴露 id 和名称，切换后用 get() 拿当前模板的完整设置
    function getTemplates() {
        return get().templates.map(function (item) {
            return { id: item.id, name: item.name }
        })
    }

    function getActiveTemplateId() {
        return get().activeTemplateId
    }

    function getActiveTemplateName() {
        const settings = get()
        const active = findTemplate(settings.templates, settings.activeTemplateId)
        return active ? active.name : ''
    }

    function switchTemplate(id) {
        const settings = get()
        const target = findTemplate(settings.templates, id)
        if (!target) return false
        if (target.id === settings.activeTemplateId) return true
        settings.activeTemplateId = target.id
        applyTemplate(settings, target)
        save(settings)
        return true
    }

    // 新模板复制当前模板，随后可直接用页面设置、字体设置或排版规则调整
    function createTemplate(name) {
        const settings = get()
        const active = findTemplate(settings.templates, settings.activeTemplateId)
        const template = normalizeTemplate(active || {})
        template.id = newTemplateId()
        template.name = uniqueTemplateName(settings.templates, name)
        settings.templates.push(template)
        settings.activeTemplateId = template.id
        save(settings)
        return { id: template.id, name: template.name }
    }

    function renameTemplate(id, name) {
        const settings = get()
        const target = findTemplate(settings.templates, id)
        const next = String(name == null ? '' : name).trim()
        if (!target || !next) return false
        const duplicated = settings.templates.some(function (item) {
            return item.id !== id && item.name === next
        })
        if (duplicated) return false
        target.name = next
        save(settings)
        return true
    }

    function removeTemplate(id) {
        const settings = get()
        if (settings.templates.length <= 1) return false
        const index = settings.templates.findIndex(function (item) { return item.id === id })
        if (index < 0) return false
        const removingActive = settings.templates[index].id === settings.activeTemplateId
        settings.templates.splice(index, 1)
        if (removingActive) {
            const next = settings.templates[0]
            settings.activeTemplateId = next.id
            applyTemplate(settings, next)
        }
        save(settings)
        return true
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
        patch: patch,
        revision: revision,
        getTemplates: getTemplates,
        getActiveTemplateId: getActiveTemplateId,
        getActiveTemplateName: getActiveTemplateName,
        switchTemplate: switchTemplate,
        createTemplate: createTemplate,
        renameTemplate: renameTemplate,
        removeTemplate: removeTemplate
    }

    global.GwSettings = api
})(window)
