(function (global) {
    const KEY = 'xkl-gw-settings-v1'
    const REV_KEY = KEY + ':rev'
    const SETTINGS_VERSION = 7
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
            pageNumber: { name: '宋体', size: 14, bold: false, italic: false },
            subTitle: { name: '楷体', size: 16, bold: false, italic: false }
        },
        general: {
            latinFont: 'Times New Roman',
            numberFont: 'Times New Roman',
            redHeaderNumber: true,
            imageScale: 0,
            imageFormat: 'png',
            speakRate: 1,
            speakVoice: '',
            autoCheckUpdate: true,
            iconTheme: 'blue'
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
        // 单位信息是文档身份，全局共用、不进多模板快照（与 seal、proofread 同类）
        orgProfiles: [],
        activeOrgProfileId: '',
        org: {
            name: '',
            shortName: '',
            code: '',
            mark: '文件',
            joint: [],
            year: '',
            seq: '',
            issueDate: '',
            printer: '',
            cc: '',
            tailNote: '',
            useCurrentDate: false,
            words: {
                orgSuffix: '',
                position: '',
                docType: '',
                subTitle: ''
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
    let lastError = null
    let memoryOnly = false
    const ORG_KEYS = Object.keys(DEFAULTS.org)

    function newOrgProfileId() {
        return 'org-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6)
    }

    function orgFieldsFrom(source) {
        const out = {}
        ORG_KEYS.forEach(function (key) {
            out[key] = clone(source && source[key] !== undefined ? source[key] : DEFAULTS.org[key])
        })
        return out
    }

    function normalizeOrgProfile(profile) {
        const data = profile && typeof profile === 'object' && !Array.isArray(profile) ? profile : {}
        const fields = normalizeByType(DEFAULTS.org, data)
        return Object.assign({
            id: pickText(data.id, '') || newOrgProfileId(),
            profileName: pickText(data.profileName, '').trim() || pickText(data.name, '').trim() || '默认单位'
        }, fields)
    }

    function uniqueOrgName(list, base) {
        const name = String(base == null ? '' : base).trim() || '新单位'
        let candidate = name
        let index = 2
        while (list.some(function (item) { return item.profileName === candidate })) {
            candidate = name + ' ' + index
            index++
        }
        return candidate
    }

    function findOrgProfile(list, id) {
        if (!Array.isArray(list)) return null
        for (let i = 0; i < list.length; i++) {
            if (list[i].id === id) return list[i]
        }
        return null
    }

    // 读取时：确保至少一套单位配置，并把活动配置回填到平铺的 settings.org
    function syncOrgProfiles(data) {
        let changed = false
        const source = Array.isArray(data.orgProfiles) ? data.orgProfiles : []
        let profiles = source
            .filter(function (item) { return item && typeof item === 'object' && !Array.isArray(item) })
            .map(normalizeOrgProfile)
        if (profiles.length !== source.length) changed = true
        for (let i = 0; i < profiles.length; i++) {
            if (!source[i] || source[i].id !== profiles[i].id) changed = true
        }
        if (!profiles.length) {
            const fields = orgFieldsFrom(data.org)
            profiles = [Object.assign({ id: 'org-default', profileName: fields.name || '默认单位' }, fields)]
            changed = true
        }
        let active = findOrgProfile(profiles, data.activeOrgProfileId)
        if (!active) {
            active = profiles[0]
            data.activeOrgProfileId = active.id
            changed = true
        }
        data.orgProfiles = profiles
        data.org = orgFieldsFrom(active)
        return changed
    }

    // 写入时：把当前平铺 org 同步回活动配置
    function syncOrgProfilesForSave(data) {
        let profiles = Array.isArray(data.orgProfiles) ? data.orgProfiles.map(normalizeOrgProfile) : []
        let active = findOrgProfile(profiles, data.activeOrgProfileId)
        if (!active) {
            active = profiles[0]
            if (!active) {
                const fields = orgFieldsFrom(data.org)
                active = Object.assign({ id: 'org-default', profileName: fields.name || '默认单位' }, fields)
                profiles = [active]
            }
            data.activeOrgProfileId = active.id
        }
        Object.assign(active, orgFieldsFrom(data.org))
        data.orgProfiles = profiles
        data.org = orgFieldsFrom(active)
    }

    function recordStorageError(stage, error) {
        const message = (error && error.message) ? error.message : String(error)
        lastError = {
            code: stage === 'read' ? 'storage-read-failed' : 'storage-write-failed',
            stage: stage || 'write',
            message: message,
            time: Date.now()
        }
        try {
            if (global.GwPlatform && typeof global.GwPlatform.recordFailure === 'function') {
                global.GwPlatform.recordFailure('settings', stage + '：' + message)
            }
        } catch (e) { }
        try {
            if (global.GwApi && typeof global.GwApi.notify === 'function') {
                global.GwApi.notify((stage === 'read' ? '读取设置失败，已使用默认设置：' : '设置保存失败，仅本次会话生效：') + message, 4000)
            }
        } catch (e) { }
    }

    function getLastError() {
        return lastError
    }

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
        // v7：单位信息升级为多套配置 orgProfiles + activeOrgProfileId，旧平铺 org 迁移为默认配置
        if (version < 7) {
            if (!Array.isArray(parsed.orgProfiles) || !parsed.orgProfiles.length) {
                const fields = orgFieldsFrom(parsed.org)
                parsed.orgProfiles = [Object.assign({ id: 'org-default', profileName: fields.name || '默认单位' }, fields)]
                parsed.activeOrgProfileId = 'org-default'
            }
            version = 7
            changed = true
        }
        if (changed) parsed.version = version
        return changed
    }

    function freshSettings() {
        const data = normalizeByType(DEFAULTS, {})
        syncOrgProfiles(data)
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
            const orgChanged = syncOrgProfiles(data)
            if (applyActiveTemplate(data) || migrated || orgChanged) {
                try { localStorage.setItem(KEY, JSON.stringify(data)) } catch (e) { }
            }
            return data
        } catch (e) {
            console.warn('读取设置失败', e)
            recordStorageError('read', e)
            return freshSettings()
        }
    }

    function get() {
        if (memoryOnly && cache) return cache
        let rev = ''
        try { rev = localStorage.getItem(REV_KEY) || '' } catch (e) { }
        if (!cache || rev !== cacheRev) {
            cache = load()
            cacheRev = rev
        }
        return cache
    }

    // 写入失败不抛错：保留内存副本并记录结构化错误，页面提示后仍可继续使用
    function save(settings) {
        const data = normalizeByType(DEFAULTS, settings || {})
        syncActiveTemplate(data)
        syncOrgProfilesForSave(data)
        cache = data
        cacheRev = String(Date.now()) + '-' + Math.random().toString(36).slice(2, 8)
        try {
            localStorage.setItem(KEY, JSON.stringify(cache))
            try { localStorage.setItem(REV_KEY, cacheRev) } catch (e) { }
            lastError = null
            memoryOnly = false
        } catch (e) {
            memoryOnly = true
            recordStorageError('write', e)
        }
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
        const data = memoryOnly && cache ? cache : load()
        if (Object.prototype.hasOwnProperty.call(opts, 'revision') && revision() !== opts.revision) {
            const err = new Error('设置已在其他窗口被修改，请关闭后重新打开再保存。')
            err.code = 'revision-changed'
            throw err
        }
        if (opts.activeTemplateId && data.activeTemplateId !== opts.activeTemplateId) {
            const err = new Error('当前排版模板已切换，请关闭后重新打开设置再保存。')
            err.code = 'template-changed'
            throw err
        }
        const previousActive = data.activeTemplateId
        const previousProfile = data.activeOrgProfileId
        mergePatch(data, changes)
        if (data.activeTemplateId !== previousActive) {
            const active = findTemplate(data.templates, data.activeTemplateId)
            if (active) applyTemplate(data, active)
            else data.activeTemplateId = previousActive
        }
        if (data.activeOrgProfileId !== previousProfile) {
            const profile = findOrgProfile(data.orgProfiles, data.activeOrgProfileId)
            if (profile) data.org = orgFieldsFrom(profile)
            else data.activeOrgProfileId = previousProfile
        }
        return save(data)
    }

    // 只修改指定模板的字段。规则迁移等读取阶段写回必须走这里，
    // 避免拿着旧的顶层设置快照覆盖其他设置页刚保存的字段。
    function patchTemplate(templateId, changes, options) {
        const opts = options || {}
        const data = memoryOnly && cache ? cache : load()
        if (Object.prototype.hasOwnProperty.call(opts, 'revision') && revision() !== opts.revision) {
            const err = new Error('设置已在其他窗口被修改，请关闭后重新打开再保存。')
            err.code = 'revision-changed'
            throw err
        }
        if (opts.activeTemplateId && data.activeTemplateId !== opts.activeTemplateId) {
            const err = new Error('当前排版模板已切换，请关闭后重新打开设置再保存。')
            err.code = 'template-changed'
            throw err
        }
        const target = findTemplate(data.templates, templateId)
        if (!target) return false
        mergePatch(target, changes)
        if (target.id === data.activeTemplateId) applyTemplate(data, target)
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

    // 多套单位配置：与模板无关，全局共用
    function getOrgProfiles() {
        const settings = get()
        return (settings.orgProfiles || []).map(function (item) {
            return { id: item.id, name: item.profileName }
        })
    }

    function getActiveOrgProfileId() {
        return get().activeOrgProfileId
    }

    function switchOrgProfile(id) {
        const data = memoryOnly && cache ? cache : load()
        const target = findOrgProfile(data.orgProfiles, id)
        if (!target) return false
        if (data.activeOrgProfileId === id) return true
        data.activeOrgProfileId = id
        data.org = orgFieldsFrom(target)
        save(data)
        return true
    }

    function createOrgProfile(name) {
        const data = memoryOnly && cache ? cache : load()
        const base = findOrgProfile(data.orgProfiles, data.activeOrgProfileId) || data.orgProfiles[0]
        const profile = Object.assign({
            id: newOrgProfileId(),
            profileName: uniqueOrgName(data.orgProfiles, name)
        }, orgFieldsFrom(base))
        data.orgProfiles.push(profile)
        data.activeOrgProfileId = profile.id
        data.org = orgFieldsFrom(profile)
        save(data)
        return { id: profile.id, name: profile.profileName }
    }

    function renameOrgProfile(id, name) {
        const data = memoryOnly && cache ? cache : load()
        const target = findOrgProfile(data.orgProfiles, id)
        const next = String(name == null ? '' : name).trim()
        if (!target || !next) return false
        if (data.orgProfiles.some(function (item) { return item.id !== id && item.profileName === next })) return false
        target.profileName = next
        save(data)
        return true
    }

    function removeOrgProfile(id) {
        const data = memoryOnly && cache ? cache : load()
        if (!Array.isArray(data.orgProfiles) || data.orgProfiles.length <= 1) return false
        const index = data.orgProfiles.findIndex(function (item) { return item.id === id })
        if (index < 0) return false
        const removingActive = data.orgProfiles[index].id === data.activeOrgProfileId
        data.orgProfiles.splice(index, 1)
        if (removingActive) {
            const next = data.orgProfiles[0]
            data.activeOrgProfileId = next.id
            data.org = orgFieldsFrom(next)
        }
        save(data)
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
        patchTemplate: patchTemplate,
        revision: revision,
        getLastError: getLastError,
        getTemplates: getTemplates,
        getActiveTemplateId: getActiveTemplateId,
        getActiveTemplateName: getActiveTemplateName,
        switchTemplate: switchTemplate,
        createTemplate: createTemplate,
        renameTemplate: renameTemplate,
        removeTemplate: removeTemplate,
        getOrgProfiles: getOrgProfiles,
        getActiveOrgProfileId: getActiveOrgProfileId,
        switchOrgProfile: switchOrgProfile,
        createOrgProfile: createOrgProfile,
        renameOrgProfile: renameOrgProfile,
        removeOrgProfile: removeOrgProfile
    }

    global.GwSettings = api
})(window)
