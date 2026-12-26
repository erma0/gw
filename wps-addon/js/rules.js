(function (global) {
    const api = global.GwApi

    const DEFAULT_RULES = [
        {
            id: 'title', name: '文件标题', builtin: true, enabled: true,
            matchType: 'firstParagraph', pattern: '', fontRole: 'title',
            paragraph: { alignment: 1, firstLineIndent: 0, outlineLevel: 1, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'subTitle', name: '副标题', builtin: true, enabled: true,
            matchType: 'recognizer', pattern: '', fontRole: 'subTitle',
            paragraph: { alignment: 1, firstLineIndent: 0, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'addressee', name: '主送机关', builtin: true, enabled: true,
            matchType: 'recognizer', pattern: '', fontRole: 'body',
            paragraph: { alignment: 3, firstLineIndent: 0, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'title1', name: '一级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[一二三四五六七八九十百零〇两]+、', fontRole: 'title1',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 2, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'title2', name: '二级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[（(][一二三四五六七八九十百零〇两]+[）)]', fontRole: 'title2',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 3, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'title3', name: '三级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^\\d+(?:[．](?!\\d)|、|\\.(?!\\d))', fontRole: 'title3',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 4, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'title4', name: '四级标题', builtin: true, enabled: true,
            matchType: 'regex', pattern: '^[（(]\\d+[）)]', fontRole: 'title4',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 5, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'title3Seq', name: '序号式三级标题', builtin: true, enabled: true,
            matchType: 'recognizer', pattern: '', fontRole: 'title3',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'headingPartial', name: '段首式标题', builtin: true, enabled: true,
            matchType: 'recognizer', pattern: '', fontRole: 'body',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'attachmentNote', name: '附件说明', builtin: true, enabled: true,
            matchType: 'context', context: 'attachmentNote', pattern: '', fontRole: 'body',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'attachmentLabel', name: '附件标识', builtin: true, enabled: true,
            matchType: 'context', context: 'attachmentLabel', pattern: '', fontRole: 'attachmentLabel',
            paragraph: { alignment: 0, firstLineIndent: 0, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'attachmentTitle', name: '附件标题', builtin: true, enabled: true,
            matchType: 'context', context: 'attachmentTitle', pattern: '', fontRole: 'attachmentTitle',
            paragraph: { alignment: 1, firstLineIndent: 0, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'image', name: '图片', builtin: true, enabled: true,
            matchType: 'image', pattern: '', fontRole: 'body',
            paragraph: {
                alignment: 1, firstLineIndent: 0, outlineLevel: 10,
                spaceBefore: 0, spaceAfter: 0, lineSpacingRule: 0
            }
        },
        {
            id: 'caption', name: '图注', builtin: true, enabled: true,
            matchType: 'caption', pattern: '', fontRole: 'caption',
            paragraph: {
                alignment: 1, firstLineIndent: 0, outlineLevel: 10,
                spaceBefore: 0, spaceAfter: 0, lineSpacingRule: 0
            }
        },
        {
            id: 'signatureName', name: '落款署名', builtin: true, enabled: true,
            matchType: 'context', context: 'signatureName', pattern: '', fontRole: 'body',
            paragraph: { alignment: 2, firstLineIndent: 0, rightIndent: 4, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'signatureDate', name: '成文日期', builtin: true, enabled: true,
            matchType: 'context', context: 'signatureDate', pattern: '', fontRole: 'body',
            paragraph: { alignment: 2, firstLineIndent: 0, rightIndent: 4, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        },
        {
            id: 'body', name: '正文', builtin: true, enabled: true,
            matchType: 'fallback', pattern: '', fontRole: 'body',
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        }
    ]

    const STYLE_NAMES = {
        title: '公文:标题',
        title1: '公文:1级标题',
        title2: '公文:2级标题',
        title3: '公文:3级标题',
        title4: '公文:4级标题',
        body: '公文:正文(缩进)'
    }

    function clone(value) {
        return JSON.parse(JSON.stringify(value))
    }

    let regexCache = Object.create(null)

    function compileRegex(pattern) {
        if (Object.prototype.hasOwnProperty.call(regexCache, pattern)) return regexCache[pattern]
        const regex = new RegExp(pattern)
        regexCache[pattern] = regex
        return regex
    }

    function defaultsById(id) {
        return DEFAULT_RULES.find(function (rule) { return rule.id === id })
    }

    function normalizeRule(rule) {
        const defaults = rule.id ? defaultsById(rule.id) : null
        const merged = Object.assign({}, defaults || {}, rule)
        merged.paragraph = Object.assign({}, defaults ? defaults.paragraph : {}, rule.paragraph || {})
        if (merged.paragraph.spaceBefore === undefined) merged.paragraph.spaceBefore = 0
        if (merged.paragraph.spaceAfter === undefined) merged.paragraph.spaceAfter = 0
        merged.enabled = merged.enabled !== false
        merged.builtin = !!(defaults ? defaults.builtin : merged.builtin)
        // 旧编辑器曾允许任意规则选择内部类型。修复内置类型，自定义项保留内容但不意外启用。
        if (defaults && (defaults.matchType === 'recognizer' || defaults.matchType === 'context')) {
            merged.matchType = defaults.matchType
            if (defaults.context) merged.context = defaults.context
        } else if (['recognizer', 'partial', 'context'].includes(merged.matchType)) {
            merged.matchType = defaults ? defaults.matchType : 'regex'
            if (!defaults) merged.enabled = false
        }
        return merged
    }

    const RULES_VERSION = 6
    const OLD_OUTLINE_DEFAULTS = { title: 10, title1: 1, title2: 2, title3: 3, title4: 4 }
    const NEW_OUTLINE_DEFAULTS = { title: 1, title1: 2, title2: 3, title3: 4, title4: 5 }

    function ensureBuiltinRules(list) {
        let changed = false
        if (!Array.isArray(list) || list.length === 0) {
            return { rules: clone(DEFAULT_RULES), changed: true }
        }
        DEFAULT_RULES.forEach(function (rule, index) {
            if (list.some(function (item) { return item.id === rule.id })) return
            // 缺失的内置规则按默认顺序插到下一个仍存在的内置规则前面，避免跑到正文兜底之后
            let insertAt = list.length
            for (let j = index + 1; j < DEFAULT_RULES.length; j++) {
                const nextIndex = list.findIndex(function (item) {
                    return item.id === DEFAULT_RULES[j].id
                })
                if (nextIndex >= 0) {
                    insertAt = nextIndex
                    break
                }
            }
            list.splice(insertAt, 0, clone(rule))
            changed = true
        })
        return { rules: list, changed: changed }
    }

    function migrateRuleList(list, version) {
        let changed = false
        if (!Array.isArray(list)) return false
        if (version < 2) {
            list.forEach(function (rule) {
                if (/^title[1-4]$/.test(rule.id) && rule.paragraph && rule.paragraph.firstLineIndent === 0) {
                    rule.paragraph.firstLineIndent = 2
                    changed = true
                }
            })
        }
        if (version < 3) {
            list.forEach(function (rule) {
                if (!/^(title[1-4]|body)$/.test(rule.id) || !rule.paragraph) return
                if (rule.paragraph.alignment === 0) {
                    rule.paragraph.alignment = 3
                    changed = true
                }
                if (rule.paragraph.spaceBefore === undefined) {
                    rule.paragraph.spaceBefore = 0
                    changed = true
                }
                if (rule.paragraph.spaceAfter === undefined) {
                    rule.paragraph.spaceAfter = 0
                    changed = true
                }
            })
        }
        if (version < 4) {
            list.forEach(function (rule) {
                const oldLevel = OLD_OUTLINE_DEFAULTS[rule.id]
                if (!rule.paragraph || oldLevel === undefined) return
                if (rule.paragraph.outlineLevel === oldLevel) {
                    rule.paragraph.outlineLevel = NEW_OUTLINE_DEFAULTS[rule.id]
                    changed = true
                }
            })
        }
        return changed
    }

    function getRules() {
        const settings = GwSettings.get()
        let changed = false
        const migratedTemplates = []
        const templates = Array.isArray(settings.templates) ? settings.templates : null
        if (templates && templates.length) {
            let active = templates.find(function (item) { return item.id === settings.activeTemplateId }) || templates[0]
            templates.forEach(function (template) {
                const nextRules = clone(Array.isArray(template.rules) ? template.rules : [])
                const ensured = ensureBuiltinRules(nextRules)
                const nextVersion = Number(template.rulesVersion) || 1
                let templateChanged = ensured.changed
                let version = nextVersion
                if (version < RULES_VERSION) {
                    if (migrateRuleList(ensured.rules, version)) templateChanged = true
                    version = RULES_VERSION
                    templateChanged = true
                }
                if (templateChanged) {
                    changed = true
                    if (typeof GwSettings.patchTemplate !== 'function') {
                        // 旧宿主兼容路径：这里才回写夹具/旧设置模块的副本，
                        // 正式设置模块会用 patchTemplate 按模板逐条写入。
                        template.rules = ensured.rules
                        template.rulesVersion = version
                    }
                    migratedTemplates.push({
                        id: template.id,
                        rules: ensured.rules,
                        rulesVersion: version
                    })
                }
                if (template.id === active.id) {
                    active = Object.assign({}, active, {
                        rules: ensured.rules,
                        rulesVersion: version
                    })
                }
            })
            settings.rules = clone(active.rules)
            settings.rulesVersion = active.rulesVersion
        } else {
            const ensured = ensureBuiltinRules(clone(settings.rules))
            settings.rules = ensured.rules
            if (ensured.changed) changed = true
            const rulesVersion = Number(settings.rulesVersion) || 1
            if (rulesVersion < RULES_VERSION) {
                migrateRuleList(settings.rules, rulesVersion)
                settings.rulesVersion = RULES_VERSION
                changed = true
            }
        }

        if (changed) {
            // 规则读取可能发生在多个设置页同时打开时。只写入实际迁移的模板，
            // 避免用一次旧快照覆盖其他页面刚保存的常规设置或其他模板。
            if (migratedTemplates.length && typeof GwSettings.patchTemplate === 'function') {
                migratedTemplates.forEach(function (item) {
                    GwSettings.patchTemplate(item.id, {
                        rules: clone(item.rules),
                        rulesVersion: item.rulesVersion
                    })
                })
            } else if (typeof GwSettings.patch === 'function' && settings.activeTemplateId) {
                GwSettings.patch({
                    rules: clone(settings.rules),
                    rulesVersion: settings.rulesVersion
                }, { activeTemplateId: settings.activeTemplateId })
            } else {
                // 兼容旧测试夹具和旧宿主，正式设置模块提供 patchTemplate。
                GwSettings.save(settings)
            }
        }
        return settings.rules.map(normalizeRule)
    }

    // 未经启用过滤的全量规则，供文件大标题等显式边界强制取用
    function getRawRule(id) {
        const list = getRules()
        return list.find(function (rule) { return rule.id === id }) || null
    }

    function saveRules(rules, extraPatch, options) {
        const changes = Object.assign({}, extraPatch || {}, { rules: clone(rules) })
        if (typeof GwSettings.patch === 'function') {
            GwSettings.patch(changes, options || {})
        } else {
            const settings = GwSettings.get()
            Object.assign(settings, changes)
            GwSettings.save(settings)
        }
        regexCache = Object.create(null)
        confirmedFontWarning = ''
    }

    function resolveFont(rule) {
        if (rule.fontRole && rule.fontRole !== 'custom') return GwSettings.get().fonts[rule.fontRole]
        return rule.font
    }

    function applyRule(rule, paragraph, paragraphOnly) {
        if (!paragraphOnly) {
            const font = resolveFont(rule)
            if (font) {
                if (api.setRangeFont) {
                    api.setRangeFont(paragraph.Range.Font, font)
                } else {
                    const rangeFont = paragraph.Range.Font
                    rangeFont.Name = font.name
                    rangeFont.NameFarEast = font.name
                    rangeFont.Size = font.size
                    rangeFont.Bold = font.bold ? 1 : 0
                    rangeFont.Italic = font.italic ? 1 : 0
                }
            }
        }

        const format = rule.paragraph || {}
        const hanging = typeof format.firstLineIndent === 'number' && format.firstLineIndent < 0
        if (typeof format.alignment === 'number') {
            // 0/1/2/3 对应左/中/右/两端，未知值与 XML 路径一样退到两端对齐
            const alignment = format.alignment
            paragraph.Alignment = alignment >= 0 && alignment <= 3 ? alignment : 3
        }
        if (hanging) {
            // WPS 的 CharacterUnitFirstLineIndent 负数会把悬挂量再加到左缩进上，
            // 悬挂缩进直接按磅设置 LeftIndent/FirstLineIndent，与 XML 路径保持一致。
            const font = resolveFont(rule)
            const fontSize = font && typeof font.size === 'number' ? font.size : 16
            const left = typeof format.leftIndent === 'number' ? Math.max(0, format.leftIndent) : 0
            try {
                paragraph.CharacterUnitLeftIndent = 0
                paragraph.CharacterUnitFirstLineIndent = 0
            } catch (e) { }
            try { paragraph.LeftIndent = left * fontSize } catch (e) { }
            try { paragraph.FirstLineIndent = format.firstLineIndent * fontSize } catch (e) { }
        } else if (typeof format.alignment === 'number' || typeof format.firstLineIndent === 'number' ||
            typeof format.leftIndent === 'number' || typeof format.rightIndent === 'number') {
            try {
                paragraph.CharacterUnitLeftIndent = typeof format.leftIndent === 'number'
                    ? Math.max(0, format.leftIndent)
                    : 0
                paragraph.LeftIndent = 0
            } catch (e) { }
            if (typeof format.rightIndent === 'number') {
                try {
                    paragraph.CharacterUnitRightIndent = Math.max(0, format.rightIndent)
                    paragraph.RightIndent = 0
                } catch (e) { }
            }
        }
        if (!hanging && typeof format.firstLineIndent === 'number') {
            paragraph.CharacterUnitFirstLineIndent = format.firstLineIndent
            if (format.firstLineIndent === 0) {
                try { paragraph.FirstLineIndent = 0 } catch (e) { }
            }
        }
        if (typeof format.pageBreakBefore === 'boolean') {
            const value = format.pageBreakBefore ? -1 : 0
            try { paragraph.PageBreakBefore = value } catch (e) {
                try { paragraph.Format.PageBreakBefore = value } catch (err) { }
            }
        }
        if (typeof format.outlineLevel === 'number') {
            paragraph.OutlineLevel = Math.max(1, Math.min(10, format.outlineLevel))
        }
        try {
            // 与 XML 路径同步：写字号间距前清掉按行/自动间距，避免旧值覆盖磅值
            if (typeof format.spaceBefore === 'number') {
                try { paragraph.Format.LineUnitBefore = 0 } catch (e) { }
                try { paragraph.Format.SpaceBeforeAuto = 0 } catch (e) { }
                paragraph.Format.SpaceBefore = format.spaceBefore
            }
            if (typeof format.spaceAfter === 'number') {
                try { paragraph.Format.LineUnitAfter = 0 } catch (e) { }
                try { paragraph.Format.SpaceAfterAuto = 0 } catch (e) { }
                paragraph.Format.SpaceAfter = format.spaceAfter
            }
        } catch (e) { }
        if (typeof format.lineSpacingRule === 'number' || typeof format.lineSpacing === 'number') {
            try {
                if (typeof format.lineSpacingRule === 'number') {
                    const rule = format.lineSpacingRule
                    // 与 XML 路径一致：4=固定值，3=最小值，0/1/2=单倍/1.5倍/两倍，其余按多倍
                    paragraph.Format.LineSpacingRule = rule === 4 ? 4
                        : rule === 3 ? 3
                            : rule >= 0 && rule <= 2 ? rule : 5
                    if (typeof format.lineSpacing !== 'number' && rule >= 0 && rule <= 2) {
                        // 对应 XML 的 240 + 120 * rule（磅）：12 / 18 / 24
                        paragraph.Format.LineSpacing = 12 + 6 * rule
                    }
                }
                if (typeof format.lineSpacing === 'number') {
                    paragraph.Format.LineSpacing = format.lineSpacing
                }
            } catch (e) { }
        }
    }

    function matches(rule, text) {
        if (rule.matchType === 'fallback') return true
        if (rule.matchType !== 'regex' || !rule.pattern) return false
        try {
            return compileRegex(rule.pattern).test(text)
        } catch (e) {
            console.warn('排版规则正则无效：' + rule.name, e)
            return false
        }
    }

    const HEADING_MAX_LENGTH = 50

    function getParagraphInfo(paragraph) {
        const text = paragraph.Range.Text.replace(/[\r\u0007]/g, '').trim()
        let listString = ''
        try {
            listString = String(paragraph.Range.ListFormat.ListString || '')
                .replace(/[\r\u0007\t]/g, '')
                .trim()
        } catch (e) {
            // 非列表段落读取 ListString 可能报错
        }
        let image = false
        if (/^\/+$/.test(text)) {
            try {
                const shapes = paragraph.Range.InlineShapes
                image = !!(shapes && Number(shapes.Count) > 0)
            } catch (e) { }
        }
        return {
            text: text,
            listString: listString,
            full: (listString + text).trim(),
            image: image
        }
    }

    // 自动编号开启时，标准文字序号要转成自动编号重排；自定义规则匹配的前缀或读不到编号解析时保持原样
    function isAutoNumbered(matched, info) {
        if (info.listString) return true
        if (!matches(matched, info.text)) return true
        const heading = global.GwHeading
        if (!heading || typeof heading.parseManual !== 'function') return true
        try {
            return !heading.parseManual(info.text)
        } catch (e) {
            return true
        }
    }

    function isHeadingMatch(rule, text) {
        if (!/^title[1-4]$/.test(rule.id || '') && !/^title[1-4]$/.test(rule.fontRole || '')) return true
        let plain = text
        if (rule.pattern) {
            try { plain = text.replace(compileRegex(rule.pattern), '') } catch (e) { }
        }
        if (plain.length > HEADING_MAX_LENGTH) return false
        if (plain.indexOf('。') >= 0) return false
        return true
    }

    const CN_ORDINAL = /^[（(]?[一二三四五六七八九十百零〇两]+[）)、]/

    const CAPTION_PATTERN = /^图\s*[0-9０-９]+(?:[.．\-－—][0-9０-９]+)*/
    const CAPTION_MAX_LENGTH = 60

    function isCaptionCandidate(text) {
        if (!text || text.length > CAPTION_MAX_LENGTH) return false
        if (!CAPTION_PATTERN.test(text)) return false
        // 句号、冒号结尾的多是正文引导语（“图1为……，说明如下：”），不当图注
        return !/[。；;！!？?：:]$/.test(text)
    }

    function isTitleCandidate(info) {
        if (CN_ORDINAL.test(info.listString) || info.field || info.revision) return false
        const rec = global.GwRecognizer
        return !!rec && rec.isTitleCandidate(info.text)
    }

    // COM 区间字体：按段落原始文本 offset 设置字符范围字体
    function applyComRangeFont(paragraph, start, end, font) {
        if (!font || !font.name) return false
        try {
            const doc = api.getDocument()
            const base = Number(paragraph.Range.Start)
            if (!isFinite(base)) return false
            const range = doc.Range(base + start, base + end)
            if (!range || !range.Font) return false
            api.setRangeFont(range.Font, font)
            return true
        } catch (e) {
            return false
        }
    }

    // 决定、决议等文件标题下常紧跟括注的通过日期，不是正文，不能在其间补空行
    const TITLE_DATE_NOTE_PATTERN = /\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日|[〇零一二三四五六七八九]{4}\s*年\s*[一二三四五六七八九十]{1,3}\s*月\s*[一二三四五六七八九十]{1,3}\s*日/
    function isTitleDateNote(text) {
        const value = String(text == null ? '' : text).trim()
        if (!value || value.length > 80) return false
        if (value.charAt(0) !== '（' && value.charAt(0) !== '(') return false
        if (!/[）)]$/.test(value)) return false
        return TITLE_DATE_NOTE_PATTERN.test(value)
    }

    // 附件区上下文：附件说明在正文末尾，其后才可能出现附件页。
    // 单个附件的标识是“附件”二字，多个附件才是“附件1”“附件2”……
    const ATTACHMENT_NOTE_PATTERN = /^附件\s*[：:]/
    const ATTACHMENT_LABEL_PATTERN = /^附件(?:\s*[0-9０-９]{1,2})?$/
    const ATTACHMENT_ITEM_PATTERN = /^[0-9０-９]{1,2}\s*[.．、]/

    function isAttachmentTitleCandidate(text) {
        if (!text || text.length > 80) return false
        if (/[。；;，,：:！!？?]$/.test(text)) return false
        if (CN_ORDINAL.test(text)) return false
        if (/^[（(][0-9０-９]+[）)]/.test(text)) return false
        if (/^[0-9０-９]+\s*[.．、]/.test(text)) return false
        return true
    }

    // 估算前缀显示宽度（全角字符 1 列，数字/字母 0.5 列，半角句点 0.25 列），供附件说明对齐
    function displayWidthChars(text) {
        let width = 0
        for (let i = 0; i < text.length; i++) {
            const code = text.charCodeAt(i)
            if (code >= 0x2E80) width += 1
            else if (text.charAt(i) === '.' || text.charAt(i) === ',') width += 0.25
            else width += 0.5
        }
        return width
    }

    // 落款区：成文日期只认整行日期（阿拉伯数字或汉字数字），前一段须是短、无句末标点的署名候选。
    // 默认按「加盖印章」公文口径：成文日期右空四字，署名以成文日期为准居中。
    const SIGNATURE_DATE_PATTERN = /^\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日$|^[〇零一二三四五六七八九]{4}\s*年\s*[一二三四五六七八九十]{1,3}\s*月\s*[一二三四五六七八九十]{1,3}\s*日$/
    const SIGNATURE_NAME_MAX_LENGTH = 30
    function isSignatureDateLine(text) {
        const value = String(text == null ? '' : text).trim()
        if (!value) return false
        return SIGNATURE_DATE_PATTERN.test(value)
    }

    function isSignatureNameCandidate(text) {
        const value = String(text == null ? '' : text).trim()
        if (!value || value.length > SIGNATURE_NAME_MAX_LENGTH) return false
        if (/[。；;：:！!？?，,、]/.test(value)) return false
        if (isSignatureDateLine(value)) return false
        if (isTitleDateNote(value)) return false
        return true
    }

    function createSignatureTracker() {
        const state = { prevName: '', prevCandidate: false, nameText: '', dateText: '' }
        function reset() {
            state.prevName = ''
            state.prevCandidate = false
            state.nameText = ''
            state.dateText = ''
        }
        function observe(rawText) {
            const text = String(rawText == null ? '' : rawText).trim()
            if (!text) {
                state.prevName = ''
                state.prevCandidate = false
                return null
            }
            if (state.prevCandidate && isSignatureDateLine(text)) {
                state.nameText = state.prevName
                state.dateText = text
                state.prevName = ''
                state.prevCandidate = false
                return 'signatureDate'
            }
            state.prevName = text
            state.prevCandidate = isSignatureNameCandidate(text)
            return null
        }
        return { state: state, observe: observe, reset: reset }
    }

    // 署名以成文日期为准居中：右空字数 = 日期右空字数 + (日期宽度 - 署名宽度) / 2，保底右空二字
    function withSignatureNameLayout(nameRule, dateRule, nameText, dateText) {
        const dateFormat = (dateRule && dateRule.paragraph) || {}
        const configured = Number(dateFormat.rightIndent)
        const dateRight = Number.isFinite(configured) ? Math.max(0, configured) : 4
        const delta = (displayWidthChars(String(dateText || '')) - displayWidthChars(String(nameText || ''))) / 2
        let right = dateRight + delta
        if (right < 2) right = 2
        right = Math.round(right * 2) / 2
        return Object.assign({}, nameRule, {
            paragraph: Object.assign({}, nameRule && nameRule.paragraph ? nameRule.paragraph : {}, { rightIndent: right })
        })
    }

    function createAttachmentTracker() {
        const state = {
            noteSeen: false,
            noteActive: false,
            inAttachment: false,
            expectTitle: false,
            blankSeen: false,
            missingTitleBlank: false,
            notePrefixWidth: 3
        }
        // 传入段落纯文本（可为空串），返回本段应走的附件上下文类型；null 表示按普通规则处理
        function observe(rawText) {
            const text = String(rawText == null ? '' : rawText).trim()
            if (!text) {
                state.noteActive = false
                if (!state.expectTitle) return null
                state.blankSeen = true
                return 'attachmentBlank'
            }
            if (state.noteActive) {
                if (ATTACHMENT_ITEM_PATTERN.test(text)) return 'attachmentNoteItem'
                state.noteActive = false
            }
            if (!state.noteSeen && ATTACHMENT_NOTE_PATTERN.test(text) &&
                text.length <= 120 && text.indexOf('。') < 0) {
                const prefix = text.match(/^(附件\s*[：:]\s*)/)
                state.notePrefixWidth = displayWidthChars(prefix ? prefix[1] : '附件：')
                state.noteSeen = true
                state.noteActive = true
                return 'attachmentNote'
            }
            if (state.noteSeen && ATTACHMENT_LABEL_PATTERN.test(text)) {
                state.inAttachment = true
                state.expectTitle = true
                state.blankSeen = false
                state.missingTitleBlank = false
                return 'attachmentLabel'
            }
            if (state.expectTitle) {
                state.expectTitle = false
                state.missingTitleBlank = !state.blankSeen
                return isAttachmentTitleCandidate(text) ? 'attachmentTitle' : null
            }
            return null
        }
        return { state: state, observe: observe }
    }

    function detectRule(rules, info, isFirstContent, selectionOnly, contextKind, options) {
        if (options && options.boundaryTitleRule) return options.boundaryTitleRule
        let matched = null

        if (contextKind) {
            const contextKey = contextKind === 'attachmentNoteItem' ? 'attachmentNote' : contextKind
            matched = rules.find(function (rule) {
                return rule.matchType === 'context' && rule.context === contextKey
            })
        }
        if (!matched && info.image) {
            matched = rules.find(function (rule) { return rule.matchType === 'image' })
        }
        if (!matched && info.afterImage && isCaptionCandidate(info.text)) {
            matched = rules.find(function (rule) { return rule.matchType === 'caption' })
        }
        if (!matched && !selectionOnly && isFirstContent && !info.image) {
            const titleRule = rules.find(function (rule) { return rule.matchType === 'firstParagraph' })
            if (titleRule && isTitleCandidate(info)) matched = titleRule
        }
        if (!matched) {
            matched = rules.find(function (rule) {
                return rule.matchType === 'regex' && matches(rule, info.full) && isHeadingMatch(rule, info.full)
            })
        }
        if (!matched) {
            matched = rules.find(function (rule) { return rule.matchType === 'fallback' })
        }
        return matched
    }

    // 附件标识与标题之间的空行按正文格式规范行高，让附件标题落在版心第三行
    function getBlankSpacerRule(rules) {
        const body = rules.find(function (rule) { return rule.matchType === 'fallback' })
        if (!body) return null
        return Object.assign({}, body, {
            paragraph: Object.assign({}, body.paragraph, { firstLineIndent: 0 })
        })
    }

    function getAttachmentBlankRule(rules) {
        return getBlankSpacerRule(rules)
    }

    function hasPageBreakBeforeCom(paragraph) {
        try {
            const value = paragraph && paragraph.Format && paragraph.Format.PageBreakBefore
            return !!(value && value !== 9999999 && value !== 0)
        } catch (e) {
            return false
        }
    }

    // 段落里有手动分页符或分节符（WPS Range.Text 里都是 \f），下一段会另起一页
    function hasPageBreakCharCom(paragraph) {
        try {
            return String(paragraph.Range.Text || '').indexOf('\f') >= 0
        } catch (e) {
            return false
        }
    }

    function isSafeBlankCom(paragraph) {
        try {
            const raw = String(paragraph.Range.Text || '')
            if (raw.replace(/[\r\u0007]/g, '').length) return false
        } catch (e) {
            return false
        }
        if (hasPageBreakBeforeCom(paragraph)) return false
        const names = ['InlineShapes', 'ShapeRange', 'Fields']
        for (let i = 0; i < names.length; i++) {
            try {
                const collection = paragraph.Range[names[i]]
                if (collection && Number(collection.Count) > 0) return false
            } catch (e) { }
        }
        return true
    }

    // 汇编空行复用：允许段前分页，避免“分页+空行”二次排版重复补空段
    function isCompileSafeBlankCom(paragraph) {
        try {
            if (paragraph.Range.Information(api.ENUM.informationInTable)) return false
        } catch (e) { }
        try {
            const raw = String(paragraph.Range.Text || '')
            if (raw.replace(/[\r\u0007]/g, '').length) return false
        } catch (e) {
            return false
        }
        const names = ['InlineShapes', 'ShapeRange', 'Fields', 'Hyperlinks', 'Bookmarks']
        for (let i = 0; i < names.length; i++) {
            try {
                const collection = paragraph.Range[names[i]]
                if (collection && Number(collection.Count) > 0) return false
            } catch (e) { }
        }
        return true
    }

    // 附件说明（含多附件续行）按悬挂缩进排版：
    // 首行仍从首行缩进位置起，回行与上一行附件名称首字对齐；续行首行先对齐到序号位置
    function withAttachmentNoteLayout(rule, tracker, text, isContinuation) {
        const base = Number(rule.paragraph && rule.paragraph.firstLineIndent) || 0
        const prefix = tracker && tracker.state ? Number(tracker.state.notePrefixWidth) || 3 : 3
        const source = String(text || '')
        const itemMatch = isContinuation
            ? source.match(/^([0-9０-９]{1,2}\s*[.．、])/)
            : source.match(/^附件\s*[：:]\s*([0-9０-９]{1,2}\s*[.．、])/)
        const marker = displayWidthChars(itemMatch ? itemMatch[1] : '')
        const leftIndent = Math.round((base + prefix + marker) * 100) / 100
        const firstLineIndent = isContinuation
            ? -Math.round(marker * 100) / 100
            : -Math.round((prefix + marker) * 100) / 100
        return Object.assign({}, rule, {
            paragraph: Object.assign({}, rule.paragraph, {
                firstLineIndent: firstLineIndent,
                leftIndent: leftIndent
            })
        })
    }

    function isTruthyPageBreak(value) {
        return !!value && value !== 0 && value !== 9999999
    }

    function rangeHasPageBreakCom(paragraph) {
        try {
            return String(paragraph.Range.Text || '').indexOf('\f') >= 0
        } catch (e) {
            return false
        }
    }

    // COM 路径：附件标识是否已在页首；不在页首才补段落“段前分页”
    function attachmentNeedsPageBreakCom(paragraphs, index) {
        if (index <= 1) return false
        let current = null
        try { current = paragraphs.Item(index) } catch (e) { return false }
        if (!current) return false
        if (isTruthyPageBreak(current.Format && current.Format.PageBreakBefore)) return false
        if (rangeHasPageBreakCom(current)) return false
        for (let j = index - 1; j >= 1; j--) {
            let prev = null
            try { prev = paragraphs.Item(j) } catch (e) { break }
            if (!prev) break
            const raw = String((prev.Range && prev.Range.Text) || '')
            const text = raw.replace(/[\r\u0007\f]/g, '').trim()
            if (text) return raw.indexOf('\f') < 0
            if (isTruthyPageBreak(prev.Format && prev.Format.PageBreakBefore)) return false
            if (raw.indexOf('\f') >= 0) return false
        }
        return false
    }

    // XML 路径：与 COM 同口径判断附件标识前是否有分页/分节（或段前分页）
    function attachmentNeedsPageBreakXml(paragraphs, index) {
        const xml = global.GwDocXml
        if (!xml || index <= 0) return false
        const current = paragraphs[index]
        if (!current) return false
        if (xml.hasPageBreakBefore(current) || xml.hasPageBreak(current)) return false
        for (let j = index - 1; j >= 0; j--) {
            const prev = paragraphs[j]
            if (!prev) break
            const text = xml.paragraphText(prev).replace(/[\r\u0007]/g, '').trim()
            if (text) return !xml.hasPageBreak(prev)
            if (xml.hasPageBreakBefore(prev) || xml.hasPageBreak(prev)) return false
        }
        return false
    }

    function isWholeDocument(selection, doc) {
        try {
            const content = doc.Content
            return selection.Start <= content.Start + 1 && selection.End >= content.End - 2
        } catch (e) {
            return false
        }
    }

    let confirmedFontWarning = ''

    function checkMissingFonts(rules) {
        const list = rules || getRules().filter(function (rule) { return rule.enabled !== false })
        const names = []
        list.forEach(function (rule) {
            const font = resolveFont(rule)
            if (font && font.name && names.indexOf(font.name) < 0) names.push(font.name)
        })

        const installed = Object.create(null)
        try {
            const names = typeof api.getInstalledFonts === 'function' ? api.getInstalledFonts() : null
            if (names) {
                names.forEach(function (name) { installed[name.toLowerCase()] = true })
            } else {
                const fontNames = api.getApp().FontNames
                for (let i = 1; i <= fontNames.Count; i++) {
                    installed[String(fontNames.Item(i)).toLowerCase()] = true
                }
            }
        } catch (e) {
            return true
        }
        if (!Object.keys(installed).length) return true

        const missing = names.filter(function (name) {
            return !installed[name.toLowerCase()]
        })
        if (!missing.length) {
            confirmedFontWarning = ''
            return true
        }

        const key = JSON.stringify([names.sort(), Object.keys(installed).sort()])
        if (key === confirmedFontWarning) return true
        const ok = confirm('以下字体未安装，排版后会由系统替代显示：\n' +
            missing.join('、') + '\n\n建议安装后再排版。是否继续？')
        if (ok) confirmedFontWarning = key
        return ok
    }

    function applyBuiltin(id) {
        const rule = getRules().find(function (item) { return item.id === id })
        if (!rule) return
        if (!checkMissingFonts([rule])) return

        api.withBulk('套用规则：' + rule.name, function () {
            const paragraphs = api.getSelection().Paragraphs
            for (let i = 1; i <= paragraphs.Count; i++) {
                const paragraph = paragraphs.Item(i)
                if (id === 'body' || id === 'title') {
                    try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                }
                applyRule(rule, paragraph)
            }
        })
    }

    function getOrCreateStyle(doc, name) {
        try {
            return { style: doc.Styles.Item(name), created: false }
        } catch (e) {
            return { style: doc.Styles.Add(name, 1), created: true }
        }
    }

    function setStyleFont(item, font, general) {
        if (!font) return
        const stFont = item.font
        stFont.NameFarEast = font.name
        general = general || {}
        if (general.latinFont) {
            try { stFont.NameAscii = general.latinFont } catch (e) { }
            try { stFont.NameOther = general.latinFont } catch (e) { }
        }
        stFont.Size = font.size
        stFont.Bold = font.bold ? 1 : 0
        stFont.Italic = font.italic ? 1 : 0
        try { item.style.BaseStyle = -1 } catch (e) { }
    }

    function normalizeBool(value) {
        return value === true || value === -1 || value === 1
    }

    function styleSpecs(fonts) {
        const justify = api.ENUM.alignJustify
        const center = api.ENUM.alignCenter
        return [
            {
                name: STYLE_NAMES.title, font: fonts.title,
                paragraph: { alignment: center, firstLineIndent: 0, leftIndent: 0, outlineLevel: 1 }
            },
            {
                name: STYLE_NAMES.title1, font: fonts.title1, heading: 1,
                numberStyle: 39, numberFormat: '%1、',
                paragraph: { alignment: justify, firstLineIndent: 2, leftIndent: 0, outlineLevel: 2, spaceBefore: 0, spaceAfter: 0 }
            },
            {
                name: STYLE_NAMES.title2, font: fonts.title2, heading: 2,
                numberStyle: 39, numberFormat: '（%1）',
                paragraph: { alignment: justify, firstLineIndent: 2, leftIndent: 0, outlineLevel: 3, spaceBefore: 0, spaceAfter: 0 }
            },
            {
                name: STYLE_NAMES.title3, font: fonts.title3, heading: 3,
                numberStyle: 0, numberFormat: '%1.',
                paragraph: { alignment: justify, firstLineIndent: 2, leftIndent: 0, outlineLevel: 4, spaceBefore: 0, spaceAfter: 0 }
            },
            {
                name: STYLE_NAMES.title4, font: fonts.title4, heading: 4,
                numberStyle: 0, numberFormat: '（%1）',
                paragraph: { alignment: justify, firstLineIndent: 2, leftIndent: 0, outlineLevel: 5, spaceBefore: 0, spaceAfter: 0 }
            },
            {
                name: '公文:正文', font: fonts.body,
                paragraph: { alignment: justify, firstLineIndent: 0 }
            },
            {
                name: STYLE_NAMES.body, font: fonts.body,
                paragraph: { alignment: justify, firstLineIndent: 2 }
            }
        ]
    }

    function styleHasNumbering(style) {
        try {
            return !!style.ListTemplate && Number(style.ListLevelNumber) > 0
        } catch (e) {
            return false
        }
    }

    function inspectStyle(item, spec, general) {
        const issues = []
        const font = spec.font
        if (font) {
            const stFont = item.font
            if (font.name) {
                try { if (stFont.NameFarEast !== font.name) issues.push('字体') } catch (e) { }
            }
            if (font.size) {
                try {
                    const size = Number(stFont.Size)
                    if (Number.isFinite(size) && Math.abs(size - font.size) > 0.1) issues.push('字号')
                } catch (e) { }
            }
            try { if (normalizeBool(stFont.Bold) !== !!font.bold) issues.push('加粗') } catch (e) { }
            try { if (normalizeBool(stFont.Italic) !== !!font.italic) issues.push('斜体') } catch (e) { }
            if (general && general.latinFont) {
                try { if (stFont.NameAscii !== general.latinFont) issues.push('西文字体') } catch (e) { }
                try { if (stFont.NameOther !== general.latinFont) issues.push('西文字体') } catch (e) { }
            }
        }

        const p = spec.paragraph || {}
        const pf = item.format
        if (p.alignment !== undefined) {
            try { if (pf.Alignment !== p.alignment) issues.push('对齐') } catch (e) { }
        }
        if (p.firstLineIndent !== undefined) {
            try { if (pf.CharacterUnitFirstLineIndent !== p.firstLineIndent) issues.push('首行缩进') } catch (e) { }
        }
        if (p.leftIndent !== undefined) {
            try { if (pf.CharacterUnitLeftIndent !== p.leftIndent) issues.push('左缩进') } catch (e) { }
        }
        if (p.outlineLevel !== undefined) {
            try { if (pf.OutlineLevel !== p.outlineLevel) issues.push('大纲级别') } catch (e) { }
        }
        if (p.spaceBefore !== undefined) {
            try { if (pf.SpaceBefore !== p.spaceBefore) issues.push('段前') } catch (e) { }
        }
        if (p.spaceAfter !== undefined) {
            try { if (pf.SpaceAfter !== p.spaceAfter) issues.push('段后') } catch (e) { }
        }
        if (spec.heading) {
            if (!styleHasNumbering(item.style)) issues.push('编号')
        }
        return issues
    }

    function ensureHeadingNumbering(doc, style, spec, font) {
        if (!spec.heading) return false
        if (styleHasNumbering(style)) return false
        const template = doc.ListTemplates.Add(false)
        const level = template.ListLevels.Item(1)
        level.NumberStyle = spec.numberStyle
        level.NumberFormat = spec.numberFormat
        level.TrailingCharacter = 2
        level.TextPosition = 0
        level.NumberPosition = 0
        if (font) {
            const numberFont = level.Font
            numberFont.Name = font.name
            numberFont.NameFarEast = font.name
            numberFont.Size = font.size
            numberFont.Bold = font.bold ? 1 : 0
            numberFont.Italic = font.italic ? 1 : 0
        }
        style.LinkToListTemplate(template)
        return true
    }

    function applyStyleSpec(doc, item, spec, general) {
        setStyleFont(item, spec.font, general)
        const p = spec.paragraph || {}
        const pf = item.format
        if (p.alignment !== undefined) pf.Alignment = p.alignment
        if (p.firstLineIndent !== undefined) pf.CharacterUnitFirstLineIndent = p.firstLineIndent
        if (p.leftIndent !== undefined) pf.CharacterUnitLeftIndent = p.leftIndent
        if (p.outlineLevel !== undefined) pf.OutlineLevel = p.outlineLevel
        if (p.spaceBefore !== undefined) pf.SpaceBefore = p.spaceBefore
        if (p.spaceAfter !== undefined) pf.SpaceAfter = p.spaceAfter
        ensureHeadingNumbering(doc, item.style, spec, spec.font)
    }

    function ensureDocumentStyles() {
        const doc = api.getDocument()
        const settings = api.getSettings()
        const fonts = settings.fonts
        const general = settings.general || {}
        const specs = styleSpecs(fonts)
        const result = { created: 0, repaired: 0, failures: [] }

        specs.forEach(function (spec) {
            try {
                const item = getOrCreateStyle(doc, spec.name)
                // 同一个样式的检查和修复共享 COM 对象，单项失败不打断其余样式。
                item.font = spec.font && item.style.Font
                item.format = item.style.ParagraphFormat
                if ((spec.font && !item.font) || !item.format) throw new Error('无法读取字体或段落格式')
                if (!item.created && !inspectStyle(item, spec, general).length) return
                applyStyleSpec(doc, item, spec, general)
                if (item.created) result.created++
                else result.repaired++
            } catch (error) {
                result.failures.push(spec.name + '（' + ((error && error.message) || String(error)) + '）')
            }
        })

        return result
    }

    function showStylePane() {
        const app = api.getApp()
        let shown = false
        try {
            const pane = app.TaskPanes.Item(api.ENUM.taskPaneFormatting)
            if (pane) {
                pane.Visible = true
                shown = true
            }
        } catch (e) { }
        if (!shown) {
            try {
                const bars = app.CommandBars
                if (bars && typeof bars.ExecuteMso === 'function') {
                    bars.ExecuteMso('StylesPane')
                }
            } catch (e) { }
        }
        try { app.ShowStylePreviews = true } catch (e) { }
    }

    function createDocumentStyles() {
        let result = null
        api.withBulk('创建公文样式', function () {
            result = ensureDocumentStyles()
        })
        showStylePane()
        const summary = '已创建 ' + result.created + ' 个、校正 ' + result.repaired + ' 个公文样式'
        if (result.failures.length) {
            api.showError(new Error(result.failures.join('\n')), summary + '，失败 ' + result.failures.length + ' 个')
        } else if (result.created || result.repaired) {
            api.notify(summary)
        }
    }

    let formatRunning = false

    function copyCounts(counts) {
        const copy = {}
        Object.keys(counts || {}).forEach(function (name) {
            copy[name] = counts[name]
        })
        return copy
    }

    function describeFormatGroups(counts) {
        let headings = 0
        let body = 0
        let images = 0
        let captions = 0
        let attachments = 0
        const extras = []
        Object.keys(counts || {}).forEach(function (name) {
            const count = Number(counts[name]) || 0
            if (!count) return
            if (name === '文件标题' || /^[一二三四]级标题$/.test(name)) headings += count
            else if (name === '正文') body += count
            else if (name === '图片') images += count
            else if (name === '图注') captions += count
            else if (name.indexOf('附件') === 0) attachments += count
            else extras.push({ label: name, count: count })
        })
        const groups = []
        if (headings) groups.push({ label: '标题', count: headings })
        if (body) groups.push({ label: '正文', count: body })
        if (images) groups.push({ label: '图片', count: images })
        if (captions) groups.push({ label: '图注', count: captions })
        if (attachments) groups.push({ label: '附件', count: attachments })
        return groups.concat(extras)
    }

    // fullFormatAsync 的结果映射到进度窗终态，避免“跳过/中止”都显示成完成
    function describeFormatResult(result) {
        if (result && result.skipped) {
            const warning = result.warning ? '；' + result.warning : ''
            return { state: 'skipped', text: '文档已是目标格式，未写回' + warning }
        }
        if (result && result.aborted) return { state: 'aborted', text: '排版已中止：文档内容发生变化' }
        if (result && result.cancelled) {
            if (result.reason === 'complex-field') {
                return { state: 'aborted', text: '已取消：请先删除目录/交叉引用/题注域后再试' }
            }
            return { state: 'cancelled', cancelText: '排版已取消' }
        }
        let details = null
        if (result && result.counts && typeof result.counts === 'object') {
            details = {
                total: Number(result.total) || 0,
                compileCount: Number(result.compileCount) || 0,
                groups: describeFormatGroups(result.counts)
            }
        }
        return {
            state: 'done',
            summary: (result && result.summary) || '',
            warning: (result && result.warning) || '',
            details: details,
            doneText: '排版完成'
        }
    }

    function openFullFormat() {
        if (formatRunning) {
            api.notify('正在排版，请稍候')
            return
        }
        if (global.GwCompile && typeof global.GwCompile.isRunning === 'function' && global.GwCompile.isRunning()) {
            api.notify('正在汇编排版，请稍候')
            return
        }
        const allRules = getRules()
        const rules = allRules.filter(function (rule) { return rule.enabled !== false })
        const titleRule = allRules.find(function (rule) { return rule.id === 'title' }) ||
            allRules.find(function (rule) { return rule.matchType === 'firstParagraph' }) || null
        const fontRules = rules.slice()
        if (titleRule && fontRules.indexOf(titleRule) < 0) fontRules.push(titleRule)

        let detection = null
        if (global.GwCompileCore && typeof global.GwCompileCore.detectFullFormatContext === 'function') {
            try {
                const selection = api.getSelection()
                const whole = !api.hasSelection(selection) || isWholeDocument(selection, api.getDocument())
                if (whole) {
                    detection = global.GwCompileCore.detectFullFormatContext({
                        document: api.getDocument(),
                        rules: allRules,
                        api: api,
                        xml: global.GwDocXml
                    })
                }
            } catch (e) {
                console.warn('汇编上下文检测失败，按单文件排版继续', e)
                detection = null
            }
        }
        if (detection && detection.mode === 'legacy') {
            const goOn = confirm('检测到疑似旧版汇编排版文档。\n直接按单文件排版可能压扁后续文件标题，建议改用汇编侧栏「排版当前文件」重排。\n\n确定仍按普通单文件排版继续吗？')
            if (!goOn) return
            detection = null
        }
        const compileCtx = detection && detection.mode === 'protect' ? detection.compile : null
        if (!checkMissingFonts(fontRules)) return

        const startedAt = Date.now()
        formatRunning = true
        api.runTask({
            title: '一键排版',
            total: 1,
            delay: 1500,
            modal: false,
            doneText: '排版完成',
            cancelText: '排版已取消',
            work: function (ctx) {
                return fullFormatAsync({
                    skipFontCheck: true,
                    compile: compileCtx,
                    ignoreSelection: !!compileCtx,
                    onProgress: ctx.update,
                    shouldCancel: ctx.isCancelled
                }).then(function (result) {
                    if (!result || result.cancelled || result.aborted) return result
                    if (compileCtx) {
                        const count = (compileCtx.boundaries || []).length
                        if (count > 0) {
                            result.compileCount = count
                            result.summary = '汇编 ' + count + ' 篇' + (result.summary ? '；' + result.summary : '')
                        }
                    }
                    if (compileCtx && global.GwCompile && typeof global.GwCompile.finishAutoFormatToc === 'function') {
                        return global.GwCompile.finishAutoFormatToc({
                            tocRanges: compileCtx.tocRanges || []
                        }).then(function (tocResult) {
                            if (tocResult && tocResult.warning) {
                                result.warning = (result.warning ? result.warning + '；' : '') + tocResult.warning
                            }
                            if (tocResult && tocResult.changed) {
                                result.changed = true
                                if (result.skipped) {
                                    delete result.skipped
                                    if (!result.summary) result.summary = '已更新目录'
                                }
                            }
                            return result
                        })
                    }
                    return result
                })
            },
            describe: describeFormatResult
        }).then(function (result) {
            formatRunning = false
            // 1.5 秒内结束的任务不会开进度窗，异常终态在标题栏补一句
            if (!result || Date.now() - startedAt >= 1500) return
            const view = describeFormatResult(result)
            if (view.state === 'done' || view.state === 'cancelled') return
            if (!view.text) return
            if (api.notifyQuick) api.notifyQuick(view.text)
            else api.notify(view.text)
        }, function () {
            formatRunning = false
        })
    }

    // 识别强依赖：GwRecognizer / GwFormatPlan 未加载时退回旧的首段式判断（单测只加载 rules.js 时兼容）
    function recognizerReady() {
        return !!(global.GwRecognizer && typeof global.GwRecognizer.recognize === 'function' &&
            global.GwFormatPlan && typeof global.GwFormatPlan.build === 'function')
    }

    function xmlModelOf(paragraph, index, wpsNo, listString, xml, structure) {
        const rawText = xml.paragraphText(paragraph, structure)
        const model = {
            index: index,
            wpsNo: wpsNo,
            text: rawText.replace(/[\r\u0007]/g, '').trim(),
            rawText: rawText,
            field: structure.field,
            revision: structure.revision,
            headingBarrier: structure.headingBarrier,
            listString: listString || '',
            inTable: xml.isInTable(paragraph),
            image: xml.isImageParagraph(paragraph),
            pageBreakBefore: typeof xml.hasPageBreakBefore === 'function' ? xml.hasPageBreakBefore(paragraph) : false,
            pageBreak: typeof xml.hasPageBreak === 'function' ? xml.hasPageBreak(paragraph) : false,
            backend: 'xml'
        }
        return global.GwParagraph ? global.GwParagraph.createModel(model) : model
    }

    function containsField(range) {
        try {
            const fields = range.Fields
            if (fields && Number(fields.Count) > 0) return true
        } catch (e) {
            return true
        }
        // 跨段域的中间段可能没有独立的 Fields 条目。部分宿主不提供这两项 Information。
        try {
            return !!(range.Information(44) || range.Information(45)) // wdInFieldCode / wdInFieldResult
        } catch (e) { return false }
    }

    function comModelOf(paragraph, index, wpsNo) {
        const info = getParagraphInfo(paragraph)
        const range = paragraph.Range
        let inTable = false
        let revision = false
        try { inTable = !!range.Information(api.ENUM.informationInTable) } catch (e) { }
        try {
            const revisions = range.Revisions
            revision = !!revisions && Number(revisions.Count) > 0
        } catch (e) { revision = true }
        return {
            index: index,
            wpsNo: wpsNo,
            text: info.text,
            rawText: String(range.Text || ''),
            field: containsField(range),
            revision: revision,
            listString: info.listString,
            inTable: inTable,
            image: info.image === true,
            headingBarrier: !info.text && !isSafeBlankCom(paragraph),
            pageBreakBefore: hasPageBreakBeforeCom(paragraph),
            pageBreak: hasPageBreakCharCom(paragraph),
            backend: 'com'
        }
    }

    // 构造识别计划：编译时按篇边界分段、每篇重置状态；普通全文和选区跑一段。
    // 返回的 byIndex / skippedIndexes / blockEnds 均以原始模型下标（数组位置）为键。
    function buildRecognitionPlan(models, context) {
        const ctx = context || {}
        const result = {
            active: false,
            byIndex: Object.create(null),
            skippedIndexes: Object.create(null),
            blockEnds: Object.create(null),
            headingBlockEnds: []
        }
        if (!recognizerReady() || !models || !models.length) return result
        const rules = ctx.rules || []
        const allRules = ctx.allRules || rules
        const skipSet = ctx.skipSet || new Set()
        const tocRanges = ctx.tocRanges || []
        const includeTables = ctx.includeTables === true
        function isExcluded(model) {
            if (!model) return true
            if (skipSet.has(model.wpsNo)) return true
            for (let r = 0; r < tocRanges.length; r++) {
                if (tocRanges[r] && model.wpsNo >= tocRanges[r].start && model.wpsNo <= tocRanges[r].end) return true
            }
            if (!includeTables && model.inTable) return true
            return false
        }
        function sectionList(start, end) {
            return models.slice(start, end).map(function (model) {
                if (isExcluded(model) || model.inTable) {
                    return {
                        ref: model.ref || ('stub-' + model.index),
                        headingBarrier: true,
                        index: model.index,
                        text: '',
                        listString: '',
                        inTable: false,
                        image: false,
                        field: false,
                        revision: false,
                        pageBreak: false
                    }
                }
                return model
            })
        }
        function applySection(start, end, forced) {
            if (end <= start) return
            const list = sectionList(start, end)
            const recognition = global.GwRecognizer.recognize(list, {
                rules: rules,
                allRules: allRules,
                titleRule: ctx.titleRule || null,
                org: ctx.org || {},
                forcedTitleIndex: forced,
                includeTables: includeTables,
                bodyOnly: ctx.selectionOnly === true
            })
            const overrideKeys = Object.keys(recognition.overrides || {})
            if (!recognition.hasMainTitle && !overrideKeys.length && !recognition.leadingHeaderLines.length) return
            const plan = global.GwFormatPlan.build({
                models: list,
                recognition: recognition,
                rules: rules,
                allRules: allRules,
                titleRule: ctx.titleRule || null
            })
            Object.keys(plan.byIndex).forEach(function (localKey) {
                const globalIndex = start + Number(localKey)
                result.byIndex[globalIndex] = plan.byIndex[localKey]
            })
            Object.keys(plan.skippedIndexes).forEach(function (localKey) {
                const globalIndex = start + Number(localKey)
                result.skippedIndexes[globalIndex] = plan.skippedIndexes[localKey]
            })
            if (typeof plan.headingBlockEnd === 'number' && plan.headingBlockEnd >= 0) {
                const globalEnd = start + plan.headingBlockEnd
                result.blockEnds[globalEnd] = true
                result.headingBlockEnds.push(globalEnd)
            }
            if (recognition.hasMainTitle) result.active = true
        }

        const boundaries = (ctx.boundaries || []).filter(function (n) { return n > 0 })
            .sort(function (a, b) { return a - b })
        if (boundaries.length) {
            const starts = []
            boundaries.forEach(function (wpsNo) {
                let found = -1
                for (let i = 0; i < models.length; i++) {
                    if (models[i].wpsNo >= wpsNo) { found = i; break }
                }
                if (found >= 0 && starts.indexOf(found) < 0) starts.push(found)
            })
            starts.sort(function (a, b) { return a - b })
            starts.forEach(function (start, index) {
                const end = index + 1 < starts.length ? starts[index + 1] : models.length
                applySection(start, end, 0)
            })
        } else {
            applySection(0, models.length, undefined)
        }
        return result
    }

    // paragraphs：document.xml 里的段落节点；wpsIndexes：各节点在 WPS Paragraphs 里的 1 基序号
    // （表格行末会被 WPS 多算一段，二者不完全等同）；expectedCount：WPS 侧应有的段落总数。
    function readNumberingListStrings(doc, paragraphs, hasNumbering, wpsIndexes, expectedCount) {
        const result = { map: Object.create(null), numbered: 0, error: '' }
        if (!paragraphs || !paragraphs.length || typeof hasNumbering !== 'function') return result
        const indexes = []
        for (let i = 0; i < paragraphs.length; i++) {
            if (hasNumbering(paragraphs[i])) indexes.push(i)
        }
        if (!indexes.length) return result
        const total = expectedCount || paragraphs.length
        let comCount = 0
        try { comCount = Number(doc.Paragraphs.Count) || 0 } catch (e) {
            result.error = 'numbering-count-unavailable'
            return result
        }
        // WordOpenXML 段落与 WPS Paragraphs 必须一一对应，否则编号会错位
        if (comCount !== total) {
            result.error = 'numbering-count-mismatch:' + total + '/' + comCount
            return result
        }
        for (let i = 0; i < indexes.length; i++) {
            const index = indexes[i]
            const wpsIndex = wpsIndexes ? wpsIndexes[index] : index + 1
            if (!wpsIndex) {
                result.error = 'numbering-index-missing:' + index
                return result
            }
            try {
                const value = String(doc.Paragraphs.Item(wpsIndex).Range.ListFormat.ListString || '')
                    .replace(/[\r\u0007\t]/g, '').trim()
                if (value) result.map[index] = value
            } catch (e) {
                result.error = 'numbering-list-read:' + index
                return result
            }
        }
        result.numbered = indexes.length
        return result
    }

    async function tryFullFormatXml(options) {
        const opts = options || {}
        if (opts.selectionOnly || !global.GwDocXml || typeof global.DOMParser !== 'function') return null
        const rules = opts.rules || []
        const allRules = Array.isArray(opts.allRules) && opts.allRules.length ? opts.allRules : rules
        const titleRule = opts.titleRule || allRules.find(function (rule) { return rule.id === 'title' }) ||
            allRules.find(function (rule) { return rule.matchType === 'firstParagraph' }) || null
        const settings = opts.settings || GwSettings.get()
        const includeTables = settings.rulesIncludeTables === true
        const attachmentAutoPageBreak = settings.attachmentAutoPageBreak === true
        const attachmentAutoBlankLine = settings.attachmentAutoBlankLine === true
        const titleAutoBlankLine = settings.titleAutoBlankLine === true
        const signatureAutoBlankLine = settings.signatureAutoBlankLine === true
        const compile = opts.compile || null
        const boundaries = compile && Array.isArray(compile.boundaries)
            ? compile.boundaries.map(Number).filter(function (n) { return n > 0 }).sort(function (a, b) { return a - b })
            : []
        const boundaryOrdinals = {}
        boundaries.forEach(function (value, index) { boundaryOrdinals[value] = index + 1 })
        const skipSet = new Set(compile && Array.isArray(compile.skipIndexes)
            ? compile.skipIndexes.map(Number).filter(function (n) { return n > 0 }) : [])
        const tocRanges = compile && Array.isArray(compile.tocRanges) ? compile.tocRanges : []
        const autoPageBreak = !!(compile && compile.autoPageBreak)
        const autoBlankLine = !!(compile && compile.autoBlankLine)
        const skipFrontMatter = !compile || compile.skipFrontMatter !== false
        const resetAutoNumber = !!(compile && compile.resetAutoNumber)
        const managedUndo = opts.undo === false
        function isSkippedIndex(index) {
            if (!index) return false
            if (skipSet.has(index)) return true
            for (let r = 0; r < tocRanges.length; r++) {
                if (tocRanges[r] && index >= tocRanges[r].start && index <= tocRanges[r].end) return true
            }
            return false
        }
        const shouldCancel = typeof opts.shouldCancel === 'function' ? opts.shouldCancel : null
        const onProgress = typeof opts.onProgress === 'function' ? opts.onProgress : null
        const latinFont = (settings.general && settings.general.latinFont) || ''
        const started = Date.now()
        let session = null
        const openStarted = Date.now()
        try {
            session = global.GwDocXml.open()
        } catch (e) {
            console.warn('XML 快路径不可用，回退逐段排版', e)
            if (api.perfLog) api.perfLog('XML排版回退', 0, 'open:' + ((e && e.message) || e))
            return null
        }
        const readMs = Date.now() - openStarted
        const doc = api.getDocument()
        let restoreTrack = false
        let trackPolicy = 'off'

        function fallback(reason) {
            if (api.perfLog) api.perfLog('XML排版回退', 0, reason)
            return null
        }

        try {
            if (global.GwDocXml.hasRiskyMarkup(session, {
                allowRevisions: true,
                allowComments: true,
                allowFields: true,
                allowDrawings: true
            })) return fallback('risky-markup')
            const fieldTypes = global.GwDocXml.complexFieldTypes(session, { ignoreRanges: tocRanges })
            if (fieldTypes.length) {
                const proceed = confirm('检测到目录/交叉引用/题注域：' + fieldTypes.join('、') +
                    '。\n\n快速排版不会重建这些域，可能影响域结果。\n\n' +
                    '确定=仍然继续；取消=先返回，删除或转静态后再试。')
                if (!proceed) {
                    if (api.perfLog) api.perfLog('XML排版取消', 0, 'complex-field:' + fieldTypes.join(','))
                    return { cancelled: true, reason: 'complex-field', fields: fieldTypes }
                }
            }
            if (doc.TrackRevisions === true) {
                const closeTrack = confirm('文档正在跟踪修订。\n\n' +
                    '确定=临时关闭修订跟踪，执行快速排版（完成后恢复原设置）\n' +
                    '取消=保留修订跟踪，直接执行快速排版（会新增一条修订记录）\n\n' +
                    '是否关闭修订跟踪？')
                if (closeTrack) {
                    try {
                        doc.TrackRevisions = false
                        restoreTrack = true
                        trackPolicy = 'off'
                    } catch (e) {
                        if (api.perfLog) api.perfLog('XML排版回退', 0, 'track-locked:' + ((e && e.message) || e))
                        return fallback('track-locked')
                    }
                } else {
                    trackPolicy = 'keep'
                }
            }
            const allParagraphs = global.GwDocXml.paragraphs(session, true)
            if (!allParagraphs.length) return fallback('empty')
            const indexByParagraph = new WeakMap()
            allParagraphs.forEach(function (paragraph, index) {
                paragraph.__gwIndex = index
                indexByParagraph.set(paragraph, index)
            })
            // WPS 的 Paragraphs 在每个表格行末多算一段，按段落流算出各自的 WPS 序号，
            // 否则文档带表格时编号会整体错位、numberTargets 也会指错段。
            const wpsIndex = []
            const stream = global.GwDocXml.paragraphStream(session.documentNode, true)
            for (let i = 0; i < stream.length; i++) {
                if (stream[i]) wpsIndex.push(i + 1)
            }
            if (wpsIndex.length !== allParagraphs.length) return fallback('paragraph-index-desync')
            const numbering = readNumberingListStrings(doc, allParagraphs, global.GwDocXml.hasNumbering,
                wpsIndex, stream.length)
            if (numbering.error) return fallback(numbering.error)
            const listStrings = numbering.map
            const numberTargets = []
            const autoNumberActive = settings.rulesAutoNumber === true ||
                rules.some(function (rule) {
                    return /^title[1-4]$/.test(rule.id) && rule.autoNumber === true
                })
            // XML 不能安全重启列表编号：篇间存在自动编号且要求按篇重启时回退 COM
            if (resetAutoNumber && boundaries.length > 1 && numbering.numbered > 0 && autoNumberActive) {
                return fallback('need-auto-number-restart')
            }

            // 统一段落模型 + 结构化标题识别：XML 与 COM 消费同一份识别结果
            const structure = { fieldDepth: 0 }
            const models = allParagraphs.map(function (paragraph, index) {
                return xmlModelOf(paragraph, index, wpsIndex[index] || 0, listStrings[index] || '', global.GwDocXml, structure)
            })
            const recognitionPlan = buildRecognitionPlan(models, {
                rules: rules,
                allRules: allRules,
                titleRule: titleRule,
                org: settings.org,
                boundaries: boundaries,
                skipSet: skipSet,
                tocRanges: tocRanges,
                includeTables: includeTables
            })
            const insertMap = global.GwParagraph ? global.GwParagraph.createInsertMap() : null

            // 每 500 段让出一次；让出期间只做轻量文本/段数校验，不再重读整包 XML
            let baselineParagraphCount = 0
            if (allParagraphs.length > 500) {
                try { baselineParagraphCount = Number(doc.Paragraphs.Count) || 0 } catch (e) { baselineParagraphCount = 0 }
            }

            let firstContentHandled = false
            let afterImage = false
            let counts = {}
            let done = 0
            let attachmentTracker = createAttachmentTracker()
            let signatureTracker = createSignatureTracker()
            const blankRule = getBlankSpacerRule(rules)
            const insertedNodes = []

            function recordBlankInsertion(blank, originalIndex) {
                insertedNodes.push(blank)
                if (insertMap) insertMap.insertBefore(wpsIndex[originalIndex])
                session.dirty = true
            }

            // 标题块最后一段之后补安全空段；首版不删除或移动已有空段
            function insertTitleBlankAfterXml(index) {
                const next = allParagraphs[index + 1]
                if (!next || global.GwDocXml.isInTable(next)) return
                const nextText = global.GwDocXml.paragraphText(next).replace(/[\r\u0007]/g, '').trim()
                const nextImage = global.GwDocXml.isImageParagraph(next)
                if (!nextText && !nextImage) {
                    if (blankRule && global.GwDocXml.canFormatBlank(next)) {
                        if (global.GwDocXml.applyParagraph(next, blankRule, resolveFont(blankRule), false, latinFont, false)) {
                            session.dirty = true
                        }
                    }
                    return
                }
                if (nextImage || global.GwDocXml.hasPageBreakBefore(next) ||
                    global.GwDocXml.hasPageBreak(allParagraphs[index]) || isTitleDateNote(nextText)) return
                const blank = global.GwDocXml.insertBlankParagraphBefore(next)
                if (blank) {
                    if (blankRule) {
                        global.GwDocXml.applyParagraph(blank, blankRule, resolveFont(blankRule), false, latinFont, false)
                    }
                    recordBlankInsertion(blank, index + 1)
                }
            }

            const applyStarted = Date.now()
            for (let i = 0; i < allParagraphs.length; i++) {
                if (shouldCancel && (i === 0 || i % 200 === 0) && shouldCancel()) {
                    return { cancelled: true, changed: false }
                }
                // 每 500 段让出一帧，长文档下进度窗不会冻住；让出期间文档被改动就放弃 XML 路径
                if (i > 0 && i % 500 === 0) {
                    await new Promise(function (resolve) { setTimeout(resolve, 0) })
                    let liveText = ''
                    try { liveText = global.GwDocXml.normalizeText(doc.Content.Text) } catch (e) { liveText = '' }
                    if (liveText && liveText !== global.GwDocXml.normalizeText(session.textBefore)) {
                        return fallback('edited-during-yield')
                    }
                    if (baselineParagraphCount) {
                        let liveCount = 0
                        try { liveCount = Number(doc.Paragraphs.Count) || 0 } catch (e) { liveCount = 0 }
                        if (liveCount && liveCount !== baselineParagraphCount) {
                            return fallback('edited-during-yield')
                        }
                    }
                }
                const paragraph = allParagraphs[i]
                const inTable = global.GwDocXml.isInTable(paragraph)
                if (inTable && !includeTables) continue
                const gwIndex = indexByParagraph.get(paragraph)
                const wpsNo = gwIndex === undefined ? 0 : (wpsIndex[gwIndex] || 0)
                if (isSkippedIndex(wpsNo)) continue
                if (boundaries.length && skipFrontMatter && wpsNo && wpsNo < boundaries[0]) continue
                const text = global.GwDocXml.paragraphText(paragraph).replace(/[\r\u0007]/g, '').trim()
                const image = global.GwDocXml.isImageParagraph(paragraph)
                const boundaryOrdinal = boundaryOrdinals[wpsNo] || 0
                const listString = gwIndex === undefined ? '' : (listStrings[gwIndex] || '')

                // 无主标题时也要保护文号等前导行，不能交给首段规则二次判断。
                if (recognitionPlan.skippedIndexes[i]) continue

                if (boundaryOrdinal && titleRule) {
                    attachmentTracker = createAttachmentTracker()
                    signatureTracker = createSignatureTracker()
                    firstContentHandled = false
                    afterImage = false
                    let needsBreak = false
                    if (boundaryOrdinal > 1 && autoPageBreak) {
                        needsBreak = attachmentNeedsPageBreakXml(allParagraphs, i)
                    }
                    let pageBreakOnTitle = false
                    if (boundaryOrdinal > 1 && autoBlankLine) {
                        let blank = null
                        const prev = i > 0 ? allParagraphs[i - 1] : null
                        if (prev && global.GwDocXml.canFormatCompileBlank(prev)) {
                            blank = prev
                        } else {
                            blank = global.GwDocXml.insertBlankParagraphBefore(paragraph)
                            if (blank) {
                                recordBlankInsertion(blank, i)
                            }
                        }
                        if (blank) {
                            const needBlankBreak = autoPageBreak && needsBreak
                            let blankRuleEffective = blankRule
                            if (needBlankBreak) {
                                if (blankRuleEffective) {
                                    blankRuleEffective = Object.assign({}, blankRuleEffective, {
                                        paragraph: Object.assign({}, blankRuleEffective.paragraph || {}, { pageBreakBefore: true })
                                    })
                                } else {
                                    blankRuleEffective = { id: 'compileBlank', name: '空段', paragraph: { pageBreakBefore: true } }
                                }
                            }
                            if (blankRuleEffective) {
                                const blankChanged = global.GwDocXml.applyParagraph(blank, blankRuleEffective,
                                    resolveFont(blankRuleEffective), false, latinFont, false)
                                if (blankChanged) session.dirty = true
                            }
                        }
                    } else if (boundaryOrdinal > 1 && autoPageBreak && needsBreak) {
                        pageBreakOnTitle = true
                    }
                    let matched = titleRule
                    if (pageBreakOnTitle) {
                        matched = Object.assign({}, matched, {
                            paragraph: Object.assign({}, matched.paragraph, { pageBreakBefore: true })
                        })
                    }
                    const info = {
                        text: text,
                        listString: listString,
                        full: (listString + text).trim(),
                        image: image,
                        afterImage: false
                    }
                    counts[matched.name] = (counts[matched.name] || 0) + 1
                    const applied = global.GwDocXml.applyParagraph(paragraph, matched, resolveFont(matched),
                        false, latinFont, matched.id === 'title')
                    if (applied) session.dirty = true
                    firstContentHandled = true
                    afterImage = false
                    done++
                    if (i === 0 || i % 200 === 0 || i === allParagraphs.length - 1) {
                        if (onProgress) onProgress(i + 1, allParagraphs.length, '正在排版第 ' + (i + 1) + ' / ' + allParagraphs.length + ' 段')
                    }
                    continue
                }

                // 识别覆盖：主标题续行与副标题只按一份识别结果套格式
                const overridePlan = recognitionPlan.byIndex[i]
                if (overridePlan && overridePlan.rule) {
                    const overrideRule = overridePlan.rule
                    if (overrideRule.id === 'title' && overridePlan.outlineLevel === 1) {
                        attachmentTracker = createAttachmentTracker()
                        signatureTracker = createSignatureTracker()
                        afterImage = false
                    }
                    counts[overrideRule.name] = (counts[overrideRule.name] || 0) + 1
                    if (titleAutoBlankLine && !boundaries.length && recognitionPlan.blockEnds[i] &&
                        (overrideRule.id === 'title' || overrideRule.id === 'subTitle')) {
                        insertTitleBlankAfterXml(i)
                    }
                    const applied = global.GwDocXml.applyParagraph(paragraph, overrideRule,
                        resolveFont(overrideRule), false, latinFont, overrideRule.id === 'title')
                    if (applied) session.dirty = true
                    if (overridePlan.rangeFonts && overridePlan.rangeFonts.length) {
                        // 先整段基础格式，再按原始文本 offset 应用区间字体；复杂结构回退 COM
                        const rawParagraphText = global.GwDocXml.paragraphText(paragraph)
                        const lead = rawParagraphText.indexOf(text)
                        if (lead < 0) return fallback('range-font-offset')
                        for (let rf = 0; rf < overridePlan.rangeFonts.length; rf++) {
                            const item = overridePlan.rangeFonts[rf]
                            let rangeFont = item.font || resolveFont({ fontRole: item.fontRole || overrideRule.fontRole })
                            if (rangeFont && item.bold) rangeFont = Object.assign({}, rangeFont, { bold: true })
                            const rangeResult = global.GwDocXml.applyRangeFont(paragraph,
                                lead + item.start, lead + item.end, rangeFont, latinFont)
                            if (!rangeResult || rangeResult.reason) return fallback('range-font:' + (rangeResult && rangeResult.reason))
                            if (rangeResult.applied || rangeResult.split) session.dirty = true
                        }
                    }
                    firstContentHandled = true
                    afterImage = false
                    done++
                    if (i === 0 || i % 200 === 0 || i === allParagraphs.length - 1) {
                        if (onProgress) onProgress(i + 1, allParagraphs.length, '正在排版第 ' + (i + 1) + ' / ' + allParagraphs.length + ' 段')
                    }
                    continue
                }

                if (image || inTable) signatureTracker.reset()
                const attachmentKind = inTable || image ? null : attachmentTracker.observe(text)
                const signatureKind = inTable || image || !firstContentHandled ? null : signatureTracker.observe(text)
                let signatureDateText = ''
                if (!inTable && !image && text && firstContentHandled && isSignatureNameCandidate(text)) {
                    // 向后看一段：紧跟整行成文日期的短署名段才按落款署名排版
                    const nextPara = allParagraphs[i + 1]
                    if (nextPara && !global.GwDocXml.isInTable(nextPara) && !global.GwDocXml.isImageParagraph(nextPara)) {
                        const nextText = global.GwDocXml.paragraphText(nextPara).replace(/[\r\u0007]/g, '').trim()
                        if (isSignatureDateLine(nextText)) signatureDateText = nextText
                    }
                }
                const contextKind = signatureDateText ? 'signatureName' : (signatureKind || attachmentKind)
                if (!text && !image) {
                    if (contextKind === 'attachmentBlank' && blankRule &&
                        global.GwDocXml.canFormatBlank(paragraph)) {
                        const changed = global.GwDocXml.applyParagraph(paragraph, blankRule,
                            resolveFont(blankRule), false, latinFont, false)
                        if (changed) session.dirty = true
                    }
                    continue
                }
                const info = {
                    text: text,
                    listString: listString,
                    full: (listString + text).trim(),
                    image: image,
                    afterImage: afterImage
                }
                const matched = detectRule(rules, info, !firstContentHandled && !models[i].field && !models[i].revision, false, contextKind)
                if (image) {
                    afterImage = true
                } else {
                    firstContentHandled = true
                    afterImage = false
                }
                if (!matched) continue
                counts[matched.name] = (counts[matched.name] || 0) + 1

                let effectiveRule = matched
                if (contextKind === 'signatureName' && matched.id === 'signatureName' && signatureDateText) {
                    const dateRule = rules.find(function (rule) {
                        return rule.matchType === 'context' && rule.context === 'signatureDate'
                    }) || null
                    effectiveRule = withSignatureNameLayout(matched, dateRule, info.text, signatureDateText)
                    if (signatureAutoBlankLine && i > 0) {
                        const prev = allParagraphs[i - 1]
                        if (!global.GwDocXml.isInTable(prev) && !global.GwDocXml.isImageParagraph(prev)) {
                            const prevText = global.GwDocXml.paragraphText(prev).replace(/[\r\u0007]/g, '').trim()
                            if (!prevText) {
                                // 已有空段只规范格式，重复排版不再补一段
                                if (blankRule && global.GwDocXml.canFormatBlank(prev)) {
                                    if (global.GwDocXml.applyParagraph(prev, blankRule, resolveFont(blankRule),
                                        false, latinFont, false)) session.dirty = true
                                }
                            } else if (!global.GwDocXml.hasPageBreakBefore(paragraph) &&
                                !global.GwDocXml.hasPageBreak(prev)) {
                                const blank = global.GwDocXml.insertBlankParagraphBefore(paragraph)
                                if (blank) {
                                    if (blankRule) {
                                        global.GwDocXml.applyParagraph(blank, blankRule, resolveFont(blankRule),
                                            false, latinFont, false)
                                    }
                                    recordBlankInsertion(blank, i)
                                }
                            }
                        }
                    }
                } else if (contextKind === 'attachmentNote' && matched.id === 'attachmentNote') {
                    effectiveRule = withAttachmentNoteLayout(matched, attachmentTracker, info.text, false)
                } else if (contextKind === 'attachmentNoteItem' && matched.id === 'attachmentNote') {
                    effectiveRule = withAttachmentNoteLayout(matched, attachmentTracker, info.text, true)
                } else if (matched.id === 'attachmentLabel' && attachmentAutoPageBreak &&
                    attachmentNeedsPageBreakXml(allParagraphs, i)) {
                    effectiveRule = Object.assign({}, matched, {
                        paragraph: Object.assign({}, matched.paragraph, { pageBreakBefore: true })
                    })
                } else if (matched.id === 'attachmentTitle' && attachmentAutoBlankLine &&
                    attachmentTracker.state.missingTitleBlank) {
                    const blank = global.GwDocXml.insertBlankParagraphBefore(paragraph)
                    if (blank) {
                        if (blankRule) {
                            global.GwDocXml.applyParagraph(blank, blankRule, resolveFont(blankRule),
                                false, latinFont, false)
                        }
                        recordBlankInsertion(blank, i)
                    }
                } else if (matched.id === 'title' && titleAutoBlankLine &&
                    (recognitionPlan.active ? recognitionPlan.blockEnds[i] === true : true)) {
                    insertTitleBlankAfterXml(i)
                }

                const autoNumber = matched.autoNumber === undefined
                    ? settings.rulesAutoNumber
                    : matched.autoNumber !== false
                if (autoNumber && /^title[1-4]$/.test(matched.id)) {
                    const alreadyNumbered = isAutoNumbered(matched, info)
                    if (!alreadyNumbered) return fallback('need-auto-number')
                    if (info.listString && gwIndex !== undefined && wpsIndex[gwIndex]) {
                        numberTargets.push({
                            index: insertMap ? insertMap.shift(wpsIndex[gwIndex] || 0)
                                : (wpsIndex[gwIndex] || 0) + insertedNodes.length,
                            level: Number(matched.id.slice(-1))
                        })
                    }
                }

                const applied = global.GwDocXml.applyParagraph(
                    paragraph,
                    effectiveRule,
                    resolveFont(matched),
                    false,
                    latinFont,
                    matched.id === 'title'
                )
                if (applied) session.dirty = true
                done++
                if (i === 0 || i % 200 === 0 || i === allParagraphs.length - 1) {
                    if (onProgress) onProgress(i + 1, allParagraphs.length, '正在排版第 ' + (i + 1) + ' / ' + allParagraphs.length + ' 段')
                }
            }

            const applyMs = Date.now() - applyStarted
            const modelText = global.GwDocXml.fullText(session.documentNode)
            const compareText = insertedNodes.length
                ? global.GwDocXml.fullText(session.documentNode, insertedNodes)
                : modelText
            if (session.textBefore !== compareText) {
                const before = session.textBefore
                const after = compareText
                const afterList = global.GwDocXml.paragraphs(session, includeTables)
                const sample = afterList.slice(0, 3).map(function (p) {
                    return global.GwDocXml.paragraphText(p).slice(0, 20)
                })
                let diff = 0
                while (diff < before.length && diff < after.length && before.charAt(diff) === after.charAt(diff)) diff++
                return fallback('model-text-changed@' + diff + ' count=' + afterList.length +
                    ' sample=' + JSON.stringify(sample) + ' ' +
                    JSON.stringify(before.slice(diff, diff + 20)) + '→' +
                    JSON.stringify(after.slice(diff, diff + 20)))
            }
            if (session.dirty === false) {
                const skippedMs = Date.now() - started
                if (api.perfLog) api.perfLog('XML阶段', 0,
                    'read=' + readMs + ' apply=' + applyMs + ' write=0 skipped=1' +
                    ' parse=' + (session.parseMode || 'package') +
                    ' paragraphs=' + allParagraphs.length + ' done=' + done)
                if (api.perfLog) api.perfLog('一键排版', skippedMs, 'skipped 已是最新格式 ' + done + '段')
                return { skipped: true, summary: '', elapsed: skippedMs, total: done, viaXml: true, changed: false }
            }
            if (onProgress) onProgress(allParagraphs.length, allParagraphs.length, '正在写回文档…')
            const writeStarted = Date.now()
            const writeAction = async function () {
                const app = api.getApp ? api.getApp() : null
                let previous = true
                try { if (app) previous = app.ScreenUpdating } catch (e) { }
                try { if (app) app.ScreenUpdating = false } catch (e) { }
                try {
                    global.GwDocXml.write(session, insertedNodes.length ? modelText : undefined, {
                        allowTrackChanges: trackPolicy === 'keep',
                        undo: managedUndo ? false : undefined
                    })
                    // XML 写回后再同步自动编号字体，避免编号仍沿用旧字体
                    numberTargets.forEach(function (target) {
                        try {
                            if (global.GwHeading && global.GwHeading.syncAutoNumberFont) {
                                global.GwHeading.syncAutoNumberFont(doc.Paragraphs.Item(target.index), target.level)
                            }
                        } catch (e) { }
                    })
                } finally {
                    try { if (app) app.ScreenUpdating = previous } catch (e) { }
                }
            }
            if (managedUndo) await writeAction()
            else await api.withUndoAsync('规则化排版', writeAction)
            const writeMs = Date.now() - writeStarted
            const elapsed = Date.now() - started
            if (api.perfLog) {
                api.perfLog('XML阶段', 0,
                    'read=' + readMs + ' apply=' + applyMs + ' write=' + writeMs +
                    ' parse=' + (session.parseMode || 'package') +
                    ' paragraphs=' + allParagraphs.length + ' done=' + done +
                    ' autoNumber=' + numberTargets.length + ' numbered=' + numbering.numbered)
                api.perfLog('一键排版', elapsed, done + '段 XML')
            }
            return {
                summary: Object.keys(counts).map(function (name) {
                    return name + ' ' + counts[name]
                }).join('、'),
                counts: copyCounts(counts),
                elapsed: elapsed,
                total: done,
                viaXml: true,
                changed: true
            }
        } catch (e) {
            // 撤销未能恢复原文档时，禁止在已写入的文档上继续逐段排版
            if (e && (e.fatal || e.xmlWriteFailed)) {
                // 延迟撤销模式下写回已改动文档但校验失败，必须让调用方知道需要整体回滚
                if (opts.changeTracker) opts.changeTracker.changed = true
                throw e
            }
            console.warn('XML 快路径失败，回退逐段排版', e)
            if (api.perfLog) api.perfLog('XML排版回退', 0, 'exception:' + ((e && e.message) || e))
            return null
        } finally {
            if (restoreTrack) {
                try { doc.TrackRevisions = true } catch (e) { }
            }
        }
    }

    async function fullFormatAsync(options) {
        const opts = options || {}
        const onProgress = typeof opts.onProgress === 'function' ? opts.onProgress : null
        const shouldCancel = typeof opts.shouldCancel === 'function' ? opts.shouldCancel : null
        const perfStart = Date.now()
        const selection = api.getSelection()
        const doc = api.getDocument()
        const selectionOnly = (opts.ignoreSelection || opts.compile)
            ? false
            : (api.hasSelection(selection) && !isWholeDocument(selection, doc))
        const allRules = getRules()
        const rules = allRules.filter(function (rule) { return rule.enabled !== false })
        const titleRule = opts.titleRule || allRules.find(function (rule) { return rule.id === 'title' }) ||
            allRules.find(function (rule) { return rule.matchType === 'firstParagraph' }) || null
        const fontRules = rules.slice()
        if (titleRule && fontRules.indexOf(titleRule) < 0) fontRules.push(titleRule)
        if (!opts.skipFontCheck && !checkMissingFonts(fontRules)) return { summary: '', skipped: true, changed: false }

        const app = api.getApp()
        const paragraphs = selectionOnly ? selection.Paragraphs : doc.Paragraphs
        let total = paragraphs.Count
        const settings = GwSettings.get()
        const includeTables = settings.rulesIncludeTables === true
        const attachmentAutoPageBreak = settings.attachmentAutoPageBreak === true
        const attachmentAutoBlankLine = settings.attachmentAutoBlankLine === true
        const titleAutoBlankLine = settings.titleAutoBlankLine === true
        const signatureAutoBlankLine = settings.signatureAutoBlankLine === true
        const managedUndo = opts.undo === false
        const changeTracker = opts.changeTracker || null
        const compile = opts.compile || null
        const boundaries = compile && Array.isArray(compile.boundaries)
            ? compile.boundaries.map(Number).filter(function (n) { return n > 0 }).sort(function (a, b) { return a - b })
            : []
        const boundaryOrdinals = {}
        boundaries.forEach(function (value, index) { boundaryOrdinals[value] = index + 1 })
        const skipSet = new Set(compile && Array.isArray(compile.skipIndexes)
            ? compile.skipIndexes.map(Number).filter(function (n) { return n > 0 }) : [])
        const tocRanges = compile && Array.isArray(compile.tocRanges) ? compile.tocRanges : []
        const autoPageBreak = !!(compile && compile.autoPageBreak)
        const autoBlankLine = !!(compile && compile.autoBlankLine)
        const skipFrontMatter = !compile || compile.skipFrontMatter !== false
        const resetAutoNumber = !!(compile && compile.resetAutoNumber)
        function isSkippedIndex(index) {
            if (!index) return false
            if (skipSet.has(index)) return true
            for (let r = 0; r < tocRanges.length; r++) {
                if (tocRanges[r] && index >= tocRanges[r].start && index <= tocRanges[r].end) return true
            }
            return false
        }
        const counts = {}
        let firstContentHandled = false
        let afterImage = false
        let attachmentTracker = selectionOnly ? null : createAttachmentTracker()
        let signatureTracker = selectionOnly ? null : createSignatureTracker()
        const blankRule = getBlankSpacerRule(rules)
        let lastProgressAt = 0
        let progressDone = 0
        let screenUpdating = true
        try { screenUpdating = app.ScreenUpdating } catch (e) { }
        function notify(done, doneTotal, text) {
            progressDone = done
            if (!onProgress) return
            try {
                onProgress(done, doneTotal, text)
            } catch (e) {
            }
        }

        notify(0, total, '正在准备排版…')
        let aborted = false
        let cancelled = false
        let formatted = false
        let autoNumberResetFailed = false
        function markChanged() {
            formatted = true
            if (changeTracker) changeTracker.changed = true
        }
        // 取消/中止/异常时把已经改过的半成品整体撤掉；调用方管理撤销时不单独 Undo
        function undoFormatting() {
            if (!formatted) return
            formatted = false
            if (managedUndo) return
            try {
                if (doc && typeof doc.Undo === 'function') doc.Undo(1)
            } catch (e) { }
        }
        try {
            if (!selectionOnly && !opts.skipPageSetup) {
                api.applyPageSetup(managedUndo ? { undo: false } : undefined)
            }

            const xmlResult = await tryFullFormatXml({
                selectionOnly: selectionOnly,
                rules: rules,
                allRules: allRules,
                titleRule: titleRule,
                settings: settings,
                compile: compile,
                changeTracker: changeTracker,
                undo: managedUndo ? false : undefined,
                shouldCancel: shouldCancel,
                onProgress: notify
            })
            if (xmlResult) {
                if (xmlResult.cancelled) {
                    const cancelText = xmlResult.reason === 'complex-field'
                        ? '已取消：请先删除目录/交叉引用/题注域后再试'
                        : '排版已取消'
                    notify(progressDone, total, cancelText)
                    return { summary: '', cancelled: true, reason: xmlResult.reason, total: total, changed: !!xmlResult.changed }
                }
                if (xmlResult.skipped) {
                    notify(total, total, '文档已是目标格式，未写回')
                    return {
                        summary: '',
                        elapsed: xmlResult.elapsed,
                        total: total,
                        viaXml: true,
                        skipped: true,
                        changed: false
                    }
                }
                if (xmlResult.viaXml) {
                    const xmlSummary = xmlResult.summary || ''
                    if (xmlResult.changed) markChanged()
                    notify(total, total, '已按规则完成' + (selectionOnly ? '所选范围' : '全文') +
                        '排版' + (xmlSummary ? '：' + xmlSummary : '') +
                        '（' + (xmlResult.elapsed / 1000).toFixed(1) + 's）')
                    return {
                        summary: xmlSummary,
                        elapsed: xmlResult.elapsed,
                        total: total,
                        viaXml: true,
                        changed: !!xmlResult.changed
                    }
                }
            }

            const formatCom = async function () {
                let comInserted = 0
                const seenBySection = {}
                let i = 1

                // COM 侧同样构造 ParagraphModel 并跑同一份识别器（一次扫描，后面的循环只查结果）
                const comModels = []
                for (let n = 1; n <= total; n++) {
                    let modelParagraph = null
                    try { modelParagraph = paragraphs.Item(n) } catch (e) { modelParagraph = null }
                    if (!modelParagraph) {
                        comModels.push({ index: n - 1, wpsNo: n, text: '', inTable: false, image: false })
                        continue
                    }
                    try {
                        comModels.push(comModelOf(modelParagraph, n - 1, n))
                    } catch (e) {
                        comModels.push({ index: n - 1, wpsNo: n, text: '', inTable: false, image: false })
                    }
                }
                const recognitionPlan = buildRecognitionPlan(comModels, {
                    rules: rules,
                    allRules: allRules,
                    titleRule: titleRule,
                    org: settings.org,
                    boundaries: boundaries,
                    skipSet: skipSet,
                    tocRanges: tocRanges,
                    includeTables: includeTables,
                    selectionOnly: selectionOnly
                })

                // 标题块末段后补/规范安全空段（与 XML 同口径）；不删除已有空段
                function insertTitleBlankAfterCom(paragraph) {
                    let next = null
                    try { next = paragraphs.Item(i + 1) } catch (e) { next = null }
                    if (!next || i >= total) return
                    let nextInTable = false
                    try { nextInTable = !!next.Range.Information(api.ENUM.informationInTable) } catch (e) { }
                    if (nextInTable) return
                    const nextInfo = getParagraphInfo(next)
                    if (!nextInfo.text && !nextInfo.image) {
                        if (blankRule && isSafeBlankCom(next)) applyRule(blankRule, next)
                        return
                    }
                    if (nextInfo.image || hasPageBreakBeforeCom(next) ||
                        hasPageBreakCharCom(paragraph) || isTitleDateNote(nextInfo.text)) return
                    let inserted = false
                    try {
                        paragraph.Range.InsertParagraphAfter()
                        inserted = true
                    } catch (e) { }
                    if (!inserted) return
                    total += 1
                    comInserted += 1
                    i += 1
                    const blankParagraph = paragraphs.Item(i)
                    if (blankRule && isSafeBlankCom(blankParagraph)) applyRule(blankRule, blankParagraph)
                }

                while (i <= total) {
                    if (shouldCancel && (i === 1 || i % 10 === 0) && shouldCancel()) {
                        cancelled = true
                        break
                    }
                    const now = Date.now()
                    if (i === total || now - lastProgressAt >= 300) {
                        lastProgressAt = now
                        notify(i, total, '正在排版第 ' + i + ' / ' + total + ' 段' +
                            '（' + Math.round((i / total) * 100) + '%）')
                    }
                    if (i % 10 === 0) {
                        await new Promise(function (resolve) { setTimeout(resolve, 0) })
                        // 异步让出期间用户可能编辑文档，段落数变化会导致索引错位，直接中止
                        if (paragraphs.Count !== total) {
                            aborted = true
                            break
                        }
                    }

                    const originalIndex = i - comInserted
                    const modelIndex = originalIndex - 1
                    if (recognitionPlan.skippedIndexes[modelIndex]) {
                        i++
                        continue
                    }
                    if (isSkippedIndex(originalIndex)) {
                        i++
                        continue
                    }
                    if (boundaries.length && skipFrontMatter && originalIndex < boundaries[0]) {
                        i++
                        continue
                    }
                    let paragraph = paragraphs.Item(i)
                    if (!paragraph) {
                        i++
                        continue
                    }

                    let inTable = false
                    try {
                        inTable = !!paragraph.Range.Information(api.ENUM.informationInTable)
                    } catch (e) { }
                    if (!includeTables && inTable) {
                        i++
                        continue
                    }

                    let info = getParagraphInfo(paragraph)
                    const image = info.image === true
                    const boundaryOrdinal = boundaryOrdinals[originalIndex] || 0

                    // 识别覆盖：主标题续行与副标题（汇编篇首由边界分支处理）
                    const overridePlan = recognitionPlan.byIndex[modelIndex]
                    if (overridePlan && overridePlan.rule && !boundaryOrdinal) {
                        const overrideRule = overridePlan.rule
                        if (overrideRule.id === 'title' && overridePlan.outlineLevel === 1) {
                            if (!selectionOnly) {
                                attachmentTracker = createAttachmentTracker()
                                signatureTracker = createSignatureTracker()
                            }
                            afterImage = false
                        }
                        counts[overrideRule.name] = (counts[overrideRule.name] || 0) + 1
                        if (overrideRule.id === 'title') {
                            try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                        }
                        markChanged()
                        if (titleAutoBlankLine && !boundaries.length && !selectionOnly &&
                            recognitionPlan.blockEnds[modelIndex] &&
                            (overrideRule.id === 'title' || overrideRule.id === 'subTitle')) {
                            insertTitleBlankAfterCom(paragraph)
                        }
                        applyRule(overrideRule, paragraph)
                        if (overridePlan.rangeFonts && overridePlan.rangeFonts.length) {
                            const rawText = String(paragraph.Range.Text || '').replace(/\r/g, '')
                            const lead = rawText.indexOf(info.text)
                            if (lead >= 0) {
                                for (let rf = 0; rf < overridePlan.rangeFonts.length; rf++) {
                                    const item = overridePlan.rangeFonts[rf]
                                    let rangeFont = item.font || resolveFont({ fontRole: item.fontRole || overrideRule.fontRole })
                                    if (rangeFont && item.bold) rangeFont = Object.assign({}, rangeFont, { bold: true })
                                    applyComRangeFont(paragraph, lead + item.start, lead + item.end, rangeFont)
                                }
                            }
                        }
                        firstContentHandled = true
                        afterImage = false
                        i++
                        continue
                    }

                    if (boundaryOrdinal && titleRule) {
                        attachmentTracker = selectionOnly ? null : createAttachmentTracker()
                        signatureTracker = selectionOnly ? null : createSignatureTracker()
                        firstContentHandled = false
                        afterImage = false
                        for (const key in seenBySection) delete seenBySection[key]
                        let needsBreak = false
                        if (boundaryOrdinal > 1 && autoPageBreak) {
                            needsBreak = attachmentNeedsPageBreakCom(paragraphs, i)
                        }
                        let blankHandled = false
                        if (boundaryOrdinal > 1 && autoBlankLine) {
                            let blank = null
                            if (i > 1 && isCompileSafeBlankCom(paragraphs.Item(i - 1))) {
                                blank = paragraphs.Item(i - 1)
                            } else if (i > 1) {
                                let prevInTable = false
                                try {
                                    prevInTable = !!paragraphs.Item(i - 1).Range.Information(api.ENUM.informationInTable)
                                } catch (e) { }
                                try {
                                    if (prevInTable) paragraph.Range.InsertParagraphBefore()
                                    else paragraphs.Item(i - 1).Range.InsertParagraphAfter()
                                    total += 1
                                    comInserted += 1
                                    i += 1
                                    paragraph = paragraphs.Item(i)
                                    blank = paragraphs.Item(i - 1)
                                } catch (e) { blank = null }
                            }
                            if (blank) {
                                let blankRuleEffective = blankRule
                                if (autoPageBreak && needsBreak) {
                                    if (blankRuleEffective) {
                                        blankRuleEffective = Object.assign({}, blankRuleEffective, {
                                            paragraph: Object.assign({}, blankRuleEffective.paragraph || {}, { pageBreakBefore: true })
                                        })
                                    } else {
                                        blankRuleEffective = { id: 'compileBlank', name: '空段', paragraph: { pageBreakBefore: true } }
                                    }
                                }
                                markChanged()
                                if (blankRuleEffective) applyRule(blankRuleEffective, blank)
                                blankHandled = true
                            }
                        }
                        let effective = Object.assign({}, titleRule)
                        if (boundaryOrdinal > 1 && autoPageBreak && needsBreak && !blankHandled) {
                            effective.paragraph = Object.assign({}, effective.paragraph, { pageBreakBefore: true })
                        }
                        counts[effective.name] = (counts[effective.name] || 0) + 1
                        try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                        markChanged()
                        applyRule(effective, paragraph)
                        firstContentHandled = true
                        afterImage = false
                        i++
                        continue
                    }

                    info.afterImage = afterImage
                    if (image || inTable) {
                        if (signatureTracker) signatureTracker.reset()
                    }
                    const attachmentKind = attachmentTracker && !inTable && !image
                        ? attachmentTracker.observe(info.text)
                        : null
                    const signatureKind = signatureTracker && !inTable && !image && firstContentHandled
                        ? signatureTracker.observe(info.text)
                        : null
                    let signatureDateText = ''
                    if (signatureTracker && !inTable && !image && info.text && firstContentHandled &&
                        isSignatureNameCandidate(info.text)) {
                        // 向后看一段：紧跟整行成文日期的短署名段才按落款署名排版
                        let next = null
                        try { next = paragraphs.Item(i + 1) } catch (e) { next = null }
                        if (next) {
                            let nextInTable = false
                            try { nextInTable = !!next.Range.Information(api.ENUM.informationInTable) } catch (e) { }
                            if (!nextInTable) {
                                const nextInfo = getParagraphInfo(next)
                                if (!nextInfo.image && isSignatureDateLine(nextInfo.text)) signatureDateText = nextInfo.text
                            }
                        }
                    }
                    const contextKind = signatureDateText ? 'signatureName' : (signatureKind || attachmentKind)
                    if (!info.text && !image) {
                        if (contextKind === 'attachmentBlank' && blankRule &&
                            isSafeBlankCom(paragraph)) {
                            markChanged()
                            applyRule(blankRule, paragraph)
                        }
                        i++
                        continue
                    }

                    const model = comModels[modelIndex]
                    const matched = detectRule(rules, info, !firstContentHandled && model && !model.field && !model.revision, selectionOnly, contextKind)
                    if (image) {
                        afterImage = true
                    } else {
                        firstContentHandled = true
                        afterImage = false
                    }
                    if (!matched) {
                        i++
                        continue
                    }
                    counts[matched.name] = (counts[matched.name] || 0) + 1

                    let effective = matched
                    if (contextKind === 'signatureName' && matched.id === 'signatureName' && signatureDateText) {
                        const dateRule = rules.find(function (rule) {
                            return rule.matchType === 'context' && rule.context === 'signatureDate'
                        }) || null
                        effective = withSignatureNameLayout(matched, dateRule, info.text, signatureDateText)
                        if (signatureAutoBlankLine && !selectionOnly && i > 1) {
                            let prev = null
                            try { prev = paragraphs.Item(i - 1) } catch (e) { prev = null }
                            let prevInTable = false
                            if (prev) {
                                try { prevInTable = !!prev.Range.Information(api.ENUM.informationInTable) } catch (e) { }
                            }
                            if (prev && !prevInTable) {
                                const prevInfo = getParagraphInfo(prev)
                                if (!prevInfo.text && !prevInfo.image) {
                                    // 已有空段只规范格式，重复排版不再补一段
                                    if (blankRule && isSafeBlankCom(prev)) applyRule(blankRule, prev)
                                } else if (!prevInfo.image && !hasPageBreakBeforeCom(paragraph) &&
                                    !hasPageBreakCharCom(prev)) {
                                    let inserted = false
                                    try {
                                        prev.Range.InsertParagraphAfter()
                                        inserted = true
                                    } catch (e) { }
                                    if (inserted) {
                                        total += 1
                                        comInserted += 1
                                        i += 1
                                        paragraph = paragraphs.Item(i)
                                        const blankParagraph = paragraphs.Item(i - 1)
                                        if (blankRule && isSafeBlankCom(blankParagraph)) applyRule(blankRule, blankParagraph)
                                    }
                                }
                            }
                        }
                    } else if (contextKind === 'attachmentNote' && matched.id === 'attachmentNote') {
                        effective = withAttachmentNoteLayout(matched, attachmentTracker, info.text, false)
                    } else if (contextKind === 'attachmentNoteItem' && matched.id === 'attachmentNote') {
                        effective = withAttachmentNoteLayout(matched, attachmentTracker, info.text, true)
                    } else if (matched.id === 'attachmentLabel' && attachmentAutoPageBreak &&
                        attachmentNeedsPageBreakCom(paragraphs, i)) {
                        effective = Object.assign({}, matched, {
                            paragraph: Object.assign({}, matched.paragraph, { pageBreakBefore: true })
                        })
                    } else if (matched.id === 'attachmentTitle' && attachmentAutoBlankLine &&
                        attachmentTracker.state.missingTitleBlank && i > 1) {
                        let inserted = false
                        try {
                            paragraphs.Item(i - 1).Range.InsertParagraphAfter()
                            inserted = true
                        } catch (e) { }
                        if (inserted) {
                            total += 1
                            comInserted += 1
                            i += 1
                            paragraph = paragraphs.Item(i)
                            const blankParagraph = paragraphs.Item(i - 1)
                            if (blankRule && isSafeBlankCom(blankParagraph)) applyRule(blankRule, blankParagraph)
                        }
                    } else if (matched.id === 'title' && titleAutoBlankLine && !selectionOnly &&
                        (recognitionPlan.active ? recognitionPlan.blockEnds[modelIndex] === true : true)) {
                        insertTitleBlankAfterCom(paragraph)
                    }
                    markChanged()

                    if (matched.id === 'title') {
                        try { paragraph.Range.ListFormat.RemoveNumbers(api.ENUM.numberAllNumbers) } catch (e) { }
                    }

                    const autoNumber = matched.autoNumber === undefined
                        ? settings.rulesAutoNumber
                        : matched.autoNumber !== false
                    if (autoNumber && /^title[1-4]$/.test(matched.id)) {
                        const level = Number(matched.id.slice(-1))
                        const alreadyNumbered = isAutoNumbered(matched, info)
                        if (alreadyNumbered) {
                            if (info.listString && resetAutoNumber && !seenBySection[level]) {
                                try {
                                    GwHeading.applyToRange(paragraph.Range, level, { restart: true })
                                } catch (e) {
                                    autoNumberResetFailed = true
                                }
                                applyRule(effective, paragraph, true)
                                seenBySection[level] = true
                            } else {
                                applyRule(effective, paragraph)
                            }
                            GwHeading.syncAutoNumberFont(paragraph, level)
                        } else {
                            const restart = resetAutoNumber && !seenBySection[level]
                            GwHeading.applyToRange(paragraph.Range, level, restart ? { restart: true } : undefined)
                            seenBySection[level] = true
                            applyRule(effective, paragraph, true)
                        }
                        try {
                            paragraph.Format.SpaceBefore = 0
                            paragraph.Format.SpaceAfter = 0
                        } catch (e) { }
                    } else {
                        applyRule(effective, paragraph)
                    }
                    i++
                }
            }
            try {
                app.ScreenUpdating = false
            } catch (e) { }
            if (managedUndo) await formatCom()
            else await api.withUndoAsync('规则化排版', formatCom)
            if (cancelled || aborted) undoFormatting()
        } catch (e) {
            undoFormatting()
            if (global.GwPlatform && typeof global.GwPlatform.recordFailure === 'function') {
                const failureScope = e && (e.fatal || e.xmlWriteFailed) ? 'xml' : 'com'
                global.GwPlatform.recordFailure(failureScope, '一键排版：' + ((e && e.message) || e))
            }
            throw e
        } finally {
            try { app.ScreenUpdating = screenUpdating } catch (e) { }
        }

        if (cancelled) {
            notify(progressDone, total, '排版已取消')
            if (api.perfLog) api.perfLog('一键排版', Date.now() - perfStart, '取消')
            return { summary: '', cancelled: true, total: total, changed: formatted }
        }

        if (aborted) {
            notify(progressDone, total, '排版已中止：文档内容发生变化')
            if (api.perfLog) api.perfLog('一键排版', Date.now() - perfStart, '中止')
            return { summary: '', aborted: true, changed: formatted }
        }

        const summary = Object.keys(counts).map(function (name) {
            return name + ' ' + counts[name]
        }).join('、')
        const elapsed = Date.now() - perfStart
        if (api.perfLog) api.perfLog('一键排版', elapsed, total + '段')
        const warning = autoNumberResetFailed ? '自动编号可能未按篇重启' : ''
        notify(total, total, '已按规则完成' + (selectionOnly ? '所选范围' : '全文') +
            '排版' + (summary ? '：' + summary : '') +
            '（' + (elapsed / 1000).toFixed(1) + 's）')
        return {
            summary: summary,
            counts: copyCounts(counts),
            elapsed: elapsed,
            total: total,
            changed: formatted,
            warning: warning,
            autoNumberResetFailed: autoNumberResetFailed
        }
    }

    function openEditor() {
        api.showDialog('/ui/rules.html', '排版规则', 760, 660)
    }

    function diagnoseXml() {
        const xml = global.GwDocXml
        if (!xml || typeof xml.open !== 'function') {
            return { supported: false, message: 'XML 模块未加载' }
        }
        const started = Date.now()
        try {
            const session = xml.open()
            const paragraphs = xml.paragraphs(session, true)
            let numbered = 0
            let inTables = 0
            for (let i = 0; i < paragraphs.length; i++) {
                if (xml.hasNumbering(paragraphs[i])) numbered++
                if (xml.isInTable(paragraphs[i])) inTables++
            }
            const result = {
                supported: true,
                rawChars: String(session.raw || '').length,
                textChars: String(session.textBefore || '').length,
                paragraphs: paragraphs.length,
                numbered: numbered,
                tableParagraphs: inTables,
                risky: xml.hasRiskyMarkup(session),
                fastPathFullFormat: !xml.hasRiskyMarkup(session, {
                    allowRevisions: true,
                    allowComments: true,
                    allowFields: true,
                    allowDrawings: true
                }),
                fastPathClean: !xml.hasRiskyMarkup(session, { allowComments: true, allowDrawings: true }),
                complexFields: xml.complexFieldTypes ? xml.complexFieldTypes(session) : [],
                packageMode: session.packageMode,
                parseMode: session.parseMode,
                documentOnly: session.documentOnly,
                ms: Date.now() - started
            }
            if (api.perfLog) api.perfLog('诊断', result.ms, JSON.stringify(result))
            return result
        } catch (e) {
            const result = { supported: false, message: (e && e.message) || String(e), ms: Date.now() - started }
            if (api.perfLog) api.perfLog('诊断失败', result.ms, result.message)
            return result
        }
    }

    global.GwRules = {
        DEFAULT_RULES: DEFAULT_RULES,
        getRules: getRules,
        getRawRule: getRawRule,
        saveRules: saveRules,
        isFormatRunning: function () { return formatRunning },
        getBlankSpacerRule: getBlankSpacerRule,
        checkMissingFonts: checkMissingFonts,
        resolveFont: resolveFont,
        applyRule: applyRule,
        applyBuiltin: applyBuiltin,
        createDocumentStyles: createDocumentStyles,
        openFullFormat: openFullFormat,
        fullFormatAsync: fullFormatAsync,
        readNumberingListStrings: readNumberingListStrings,
        openEditor: openEditor,
        diagnoseXml: diagnoseXml,
        getParagraphInfo: getParagraphInfo,
        isHeadingMatch: isHeadingMatch,
        isTitleCandidate: isTitleCandidate,
        isCaptionCandidate: isCaptionCandidate,
        isTitleDateNote: isTitleDateNote,
        createSignatureTracker: createSignatureTracker,
        isSignatureDateLine: isSignatureDateLine,
        isSignatureNameCandidate: isSignatureNameCandidate,
        withSignatureNameLayout: withSignatureNameLayout,
        createAttachmentTracker: createAttachmentTracker,
        detectRule: detectRule,
        isWholeDocument: isWholeDocument
    }
})(window)
