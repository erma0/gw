(function (global) {
    // 结构化标题识别器：纯逻辑，不操作 WPS。
    // 输入统一的 ParagraphModel[]（见 js/paragraph.js）与当前规则，输出 RecognitionResult：
    // { start, leadingHeaderLines, titleLines, subTitleLines, addresseeLines, headingBlockEnd, barriers, hasMainTitle, overrides }
    // XML 与 COM 两条排版循环消费同一份识别结果，各自应用格式。
    const TITLE_MAX_LENGTH = 60
    const TITLE_MAX_LINES = 5
    const HEADING_PATTERNS = [
        /^[一二三四五六七八九十百零〇两]+、/,
        /^[（(][一二三四五六七八九十百零〇两]+[）)]/,
        /^\d+(?:[．](?!\d)|、|\.(?!\d))/,
        /^[（(]\d+[）)]/
    ]
    const CN_ORDINAL = /^[（(]?[一二三四五六七八九十百零〇两]+[）)、]/
    const ATTACHMENT_NOTE = /^附件\s*[：:]/
    const ATTACHMENT_LABEL = /^附件(?:\s*[0-9０-９]{1,2})?$/
    const DATE_LINE = /^\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日$|^[〇零一二三四五六七八九]{4}\s*年\s*[一二三四五六七八九十]{1,3}\s*月\s*[一二三四五六七八九十]{1,3}\s*日$/
    const DATE_NOTE = /[（(][^（）()]*\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日[^（）()]*[）)]|[（(][^（）()]*[〇零一二三四五六七八九]{4}\s*年\s*[一二三四五六七八九十]{1,3}\s*月\s*[一二三四五六七八九十]{1,3}\s*日[^（）()]*[）)]/
    const END_PUNCT = /[。；;，,、：:！!？?]$/
    const SENTENCE_END = /[。！？!?]/
    const ADDRESSEE = /^[^。！？；;：:]{1,30}[：:]$/
    // 主送机关：标题下空一行、左顶格、回行顶格，最后一个机关名称后标全角冒号。
    // 形如「各单位：」「各市、县人民政府，市直各部门：」，整段没有句号，冒号前是称谓不是句子。
    const ADDRESSEE_MAX_LENGTH = 120
    const ADDRESSEE_SUFFIX = /(?:单位|部门|机关|支部|党总支|党工委|协会|学会|工会|团委|车间|班组|科室|处室|企业|机构|街道|社区|开发区|管委会|工作组|委员会|分公司|分行|银行|工厂|报社)$/
    const ADDRESSEE_REGION = /^(?:各级?|有关|相关|所有|全市各|全省各)?(?:省|自治区|直辖市|市|州|地|区|县|旗|乡|镇|村|乡镇|区县|市县|地区|盟|街道办事处)$/
    const ADDRESSEE_STOP = /^(?:现将|现就|现对|现把|现予|特此|根据|按照|依据|为了|为深|为进|为做|为切|经研究|经决定|兹|今)|如下|下述|以下/
    const ADDRESSEE_SALUTE = /^(?:同志们|各位|尊敬的|亲爱的|全体同志|全体同事)/
    const DOC_NUMBER = /^[\u4e00-\u9fa5A-Za-z0-9×X〔〕\[\]［］()（）【】\s]{0,16}[〔\[［(（【]\s*[0-9０-９X×]{2,4}\s*[〕\]］)）】]\s*第?\s*[0-9０-９X×]{0,4}\s*号$/
    const STOP_LINE = /^(?:各|全|本|我|该|有关|相关|各级|全体|所有)(?:单位|部门|区县|市县|乡镇|街道|地区|方面|级|位|单位|同志|人员)|^(?:同志们|各位领导|各位来宾|各位同志)[：:]?$|^现将|^当前|^为了|^根据|^按照|^经研究/
    // 序号式三级标题（一是/二是…）的虚词表：第三字是虚词时不当标题
    const SEQ_STOP_CHARS = '要对从把将用是的不很我该本全各通按在为有没可须应与及或并等'
    const PARTIAL_MAX_SENTENCE = 26
    const POSITION_SUFFIX = /(?:副局长|局长|副部长|部长|副主任|主任|副书记|书记|副厅长|厅长|副处长|处长|副科长|科长|副校长|校长|副院长|院长|副经理|经理|副主席|主席|副秘书长|秘书长|总工程师|总会计师|巡视员|调研员|主任科员|同志)$/
    const POSITION_LABEL = /^(?:汇报人|报告人|主讲人|发言人|讲解人|作者|单位|姓名|职务|部门|编者|整理人)[：:]/
    const GENERIC_PREFIX = /^(?:各|全|本|我|该|有关|相关|各级|全体|所有)/
    const ORG_MULTI_SUFFIX = /(?:人民政府|政府|党委|党组|委员会|办公室|管理局|总局|总署|中心|公司|集团|学校|大学|学院|医院|法院|检察院|研究所|指挥部|领导小组|联合社|合作社|工作室)$/
    const ORG_SINGLE_SUFFIX = /(?:局|厅|部|委|办|室|处|科|所|站|队|院|馆|园|校)$/
    const ORG_HAS_VERB = /[的了要请将对从在是把为有没不以]/
    // 合法文种词表：用于标题结尾与续行判断的加分项，不是唯一硬条件
    const DOC_TYPES = [
        '决议', '决定', '命令', '令', '公报', '公告', '通告', '意见', '通知', '通报', '报告', '请示', '批复',
        '议案', '函', '纪要', '简报', '倡议书', '贺信', '建议', '答复', '承诺书', '告知书', '白皮书',
        '主持词', '致辞', '慰问信', '感谢信', '公开信', '情况说明', '问答', '方案', '办法', '规定', '细则',
        '规则', '规划', '计划', '要点', '总结'
    ]

    function isTitleDateNote(text) {
        const value = String(text == null ? '' : text).trim()
        if (!value || value.length > 80) return false
        if (value.charAt(0) !== '（' && value.charAt(0) !== '(') return false
        if (!/[）)]$/.test(value)) return false
        return DATE_NOTE.test(value)
    }

    function isHeadingText(text) {
        for (let i = 0; i < HEADING_PATTERNS.length; i++) {
            if (HEADING_PATTERNS[i].test(text)) return true
        }
        return CN_ORDINAL.test(text)
    }

    function endsWithDocType(text, options) {
        const value = String(text == null ? '' : text).replace(/[\s。：:]+$/, '')
        for (let i = 0; i < DOC_TYPES.length; i++) {
            if (value.length > DOC_TYPES[i].length && value.slice(-DOC_TYPES[i].length) === DOC_TYPES[i]) return true
        }
        return endsWithCustomWord(value, options, 'docType')
    }

    function escapeRegExp(text) {
        return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    }

    function orgOf(options) {
        const opts = options || {}
        if (opts.org) return opts.org
        try {
            return (global.GwSettings && global.GwSettings.get && global.GwSettings.get().org) || {}
        } catch (e) {
            return {}
        }
    }

    // 读取配置的单位词表（只追加，不替换内置词表）
    function customWordList(options, key) {
        const org = orgOf(options)
        if (global.GwOrg && typeof global.GwOrg.words === 'function') {
            const words = global.GwOrg.words(org)
            return (words && words[key]) || []
        }
        const raw = org && org.words && typeof org.words[key] === 'string' ? org.words[key] : ''
        return raw.split(/[\n\r,，、;；]+/).map(function (item) { return item.trim() }).filter(Boolean)
    }

    function endsWithCustomWord(text, options, key) {
        const value = String(text == null ? '' : text)
        const list = customWordList(options, key)
        for (let i = 0; i < list.length; i++) {
            const word = list[i]
            if (word.length >= 1 && value.length > word.length && value.slice(-word.length) === word) return true
        }
        return false
    }

    function orgMatchesUnit(text, org) {
        const value = String(text == null ? '' : text).trim()
        if (!value) return false
        if (global.GwOrg && typeof global.GwOrg.matchesUnit === 'function') {
            return global.GwOrg.matchesUnit(value, org || {})
        }
        const source = org || {}
        if (source.name && value === source.name) return true
        if (source.shortName && value === source.shortName) return true
        const joint = Array.isArray(source.joint) ? source.joint : []
        for (let i = 0; i < joint.length; i++) {
            if (String(joint[i] || '').trim() === value) return true
        }
        return false
    }

    function isDocNumberLine(text, options) {
        const value = String(text == null ? '' : text).trim()
        if (!value || value.length > 40) return false
        if (DOC_NUMBER.test(value)) return true
        const org = options && options.org
        if (global.GwOrg && typeof global.GwOrg.numberPattern === 'function') {
            const pattern = global.GwOrg.numberPattern(org || {})
            if (pattern && pattern.test(value)) return true
        }
        return false
    }

    function isDateLine(text) {
        return DATE_LINE.test(String(text == null ? '' : text).trim())
    }

    function isRecipient(part, options) {
        const name = part.trim()
        if (!name || ADDRESSEE_SALUTE.test(name) || isHeadingText(name)) return false
        if (orgMatchesUnit(name, orgOf(options))) return true
        if (ADDRESSEE_STOP.test(name) || /^(?:请|要求|建议|通知|报送|转发)|(?:应当|务必|负责|如下|落实|要求|请各)/.test(name)) return false
        if (ADDRESSEE_REGION.test(name)) return true
        if (ORG_MULTI_SUFFIX.test(name) || ADDRESSEE_SUFFIX.test(name) || endsWithCustomWord(name, options, 'orgSuffix')) return true
        // 单字机关后缀只接在具体名称或集合称谓之后，避免“全部”“干部”等泛词。
        return (ORG_SINGLE_SUFFIX.test(name) || /[厂社]$/.test(name)) &&
            (name.length >= 3 || /^(?:各|省|市|区|县)/.test(name))
    }

    function isAddresseeText(text, options) {
        const value = String(text == null ? '' : text).trim()
        if (!value || value.length > ADDRESSEE_MAX_LENGTH) return false
        if (!/[：:]$/.test(value)) return false
        const body = value.slice(0, -1).trim()
        if (body.length < 2) return false
        if (SENTENCE_END.test(body)) return false
        if (/[：:；;\r\n]/.test(body)) return false
        if (isTitleDateNote(value)) return false
        if (isHeadingText(body)) return false
        if (ATTACHMENT_NOTE.test(value) || ATTACHMENT_LABEL.test(value)) return false
        // “各市（州）、县（市、区）人民政府”中括号内的顿号不分隔主送对象。
        const recipients = body.replace(/[（(][省市县区乡镇州旗盟村、，,\s]+[）)]/g, '')
        return recipients.split(/[、，,]/).every(function (part) { return isRecipient(part, options) })
    }

    function endsHeadingScan(model) {
        return !model || model.headingBarrier || model.inTable || model.image || model.inTextBox ||
            model.field || model.revision || model.pageBreak || model.pageBreakBefore ||
            !!String(model.listString || '').trim()
    }

    function isOrgNameText(text, options) {
        const value = String(text == null ? '' : text).trim()
        if (!value || value.length > 30) return false
        if (isHeadingText(value) || END_PUNCT.test(value) || SENTENCE_END.test(value)) return false
        if (isTitleDateNote(value)) return false
        if (orgMatchesUnit(value, orgOf(options))) return true
        if (GENERIC_PREFIX.test(value)) return false
        if (ORG_HAS_VERB.test(value)) return false
        if (ORG_MULTI_SUFFIX.test(value) && value.length >= 4) return true
        if (ORG_SINGLE_SUFFIX.test(value) && value.length >= 4) return true
        if (endsWithCustomWord(value, options, 'orgSuffix') && value.length >= 3) return true
        return false
    }

    function isPositionLine(text, options) {
        const value = String(text == null ? '' : text).trim()
        if (value.length < 3 || value.length > 24) return false
        if (END_PUNCT.test(value) || SENTENCE_END.test(value)) return false
        if (GENERIC_PREFIX.test(value)) return false
        if (/^同志们/.test(value)) return false
        const custom = endsWithCustomWord(value, options, 'position')
        if (!POSITION_SUFFIX.test(value) && !custom) return false
        // 职务前面要有姓名或单位内容，排除 “局长” 这类孤立词
        const prefix = custom && !POSITION_SUFFIX.test(value)
            ? value.replace(new RegExp(escapeRegExp(lastCustomWord(value, options, 'position')) + '$'), '')
            : value.replace(POSITION_SUFFIX, '')
        return prefix.length >= 2 && /^[\u4e00-\u9fa5A-Za-z·（）()]+$/.test(prefix)
    }

    function lastCustomWord(text, options, key) {
        const value = String(text == null ? '' : text)
        const list = customWordList(options, key)
        let found = ''
        for (let i = 0; i < list.length; i++) {
            const word = list[i]
            if (word && value.length > word.length && value.slice(-word.length) === word && word.length > found.length) {
                found = word
            }
        }
        return found
    }

    function customWordMatch(text, options) {
        const tokens = customWordList(options, 'subTitle')
        for (let i = 0; i < tokens.length; i++) {
            const token = tokens[i]
            if (token.length >= 2 && token.charAt(0) === '/' && token.charAt(token.length - 1) === '/') {
                try {
                    if (new RegExp(token.slice(1, -1)).test(text)) return true
                } catch (e) { }
                continue
            }
            if (text.indexOf(token) >= 0 && text.length <= 40) return true
        }
        return false
    }

    function isLeadingHeaderLine(text, options) {
        const value = String(text == null ? '' : text).trim()
        if (!value) return false
        if (isDocNumberLine(value, options)) return true
        if (isDateLine(value)) return true
        if (/^签发人[：:]/.test(value)) return true
        if (isHeadingText(value) || ADDRESSEE.test(value)) return false
        if (isTitleDateNote(value)) return true
        // 机关抬头行必须是整行单位名，且不能像标题
        if (/^关于/.test(value)) return false
        return isOrgNameText(value, options)
    }

    function isTitleCandidate(text, options) {
        const value = String(text == null ? '' : text).trim()
        if (!value || value.length > TITLE_MAX_LENGTH || value.length < 2) return false
        if (CN_ORDINAL.test(value) || isHeadingText(value)) return false
        if (/^[一二三四五六七八九十]是/.test(value)) return false
        if (END_PUNCT.test(value) || SENTENCE_END.test(value)) return false
        if (isSubTitleCandidate(value, options)) return false
        // 正文引导词、机关加谓语不能单凭短且无标点成为标题。保留“当前形势分析报告”等完整文种。
        if (!endsWithDocType(value, options) && (STOP_LINE.test(value) ||
            /^.{1,24}(?:局|委|厅|办|处|部|科|室|政府|中心|单位|部门|学校|公司)(?:要|应当|应|必须|须|将|请|负责|需)/.test(value))) return false
        if (isTitleDateNote(value)) return false
        if (isDateLine(value) || ADDRESSEE.test(value)) return false
        if (ATTACHMENT_NOTE.test(value) || ATTACHMENT_LABEL.test(value)) return false
        if (isDocNumberLine(value, options)) return false
        return true
    }

    function isTitleContinuation(text, currentTitle, options) {
        const value = String(text == null ? '' : text).trim()
        if (!isTitleCandidate(value, options) || STOP_LINE.test(value)) return false
        if (isLeadingHeaderLine(value, options)) return false
        // 当前标题已收尾到文种词时不再续行
        if (currentTitle && endsWithDocType(currentTitle, options)) return false
        return true
    }

    function isSeqStart(text) {
        if (!/^一是/.test(text)) return false
        if (text.length < 4) return false
        const third = text.charAt(2)
        if (!/^[\u4e00-\u9fa5]$/.test(third)) return false
        if (SEQ_STOP_CHARS.indexOf(third) >= 0) return false
        // 同一段里并列“一是……二是……”是排比正文，不当标题
        if (/[，,；;]\s*[二三四五六七八九十]是/.test(text)) return false
        return true
    }

    function isSeqNext(text) {
        if (!/^[二三四五六七八九十]是/.test(text)) return false
        if (text.length < 4) return false
        const third = text.charAt(2)
        return /^[\u4e00-\u9fa5]$/.test(third) && SEQ_STOP_CHARS.indexOf(third) < 0
    }

    function firstSentenceRange(text) {
        const index = text.search(/[。！？；;]/)
        return { start: 0, end: index >= 0 ? index + 1 : text.length }
    }

    // 段首式标题：带编号的标题前缀 + 句号（26 字以内）+ 后面还有正文
    function partialHeadingInfo(text, listString, options) {
        const opts = options || {}
        const rules = opts.rules || []
        // 自动编号只参与识别，原文字符范围不包含 WPS 的 ListString。
        const full = listString + text
        const level = HEADING_PATTERNS.findIndex(function (pattern) { return pattern.test(full) }) + 1
        if (!level) return null
        const levelRule = rules.find(function (rule) {
            return rule && rule.enabled !== false && rule.id === 'title' + level
        })
        if (!levelRule) return null
        const index = text.search(SENTENCE_END)
        if (index < 0 || text[index] !== '。' || index + listString.length >= PARTIAL_MAX_SENTENCE) return null
        const rest = text.slice(index + 1).trim()
        if (!rest) return null
        const prefix = (listString + text.slice(0, index)).replace(HEADING_PATTERNS[level - 1], '').trim()
        // 首句里已有逗号分句，多是普通正文而不是段首式标题
        if (!prefix || /[，,；;]/.test(prefix)) return null
        return { level: level, start: 0, end: index + 1, fontRole: levelRule.fontRole || 'title' + level }
    }

    // 正文扫描：序号式三级标题（一是/二是链）与段首式标题，输出局部字体覆盖项
    function scanBody(list, result, opts) {
        const rules = opts.rules || []
        const partialRule = rules.find(function (rule) {
            return rule && rule.enabled !== false && rule.id === 'headingPartial'
        })
        const seqRule = rules.find(function (rule) {
            return rule && rule.enabled !== false && rule.id === 'title3Seq'
        })
        if (!partialRule && !seqRule) return
        const blocked = new Set((result.titleLines || []).concat(result.subTitleLines || []).concat(result.addresseeLines || []))
        let seqActive = false
        for (let i = 0; i < list.length; i++) {
            const model = list[i]
            if (!model) continue
            if (model.image || model.inTextBox) {
                seqActive = false
                continue
            }
            if (model.inTable) {
                if (opts.includeTables !== true) {
                    seqActive = false
                    continue
                }
            }
            if (model.field || model.revision) {
                seqActive = false
                continue
            }
            if (blocked.has(i)) continue
            const text = String(model.text || '').trim()
            if (!text) continue
            if (ATTACHMENT_NOTE.test(text) || ATTACHMENT_LABEL.test(text) || ADDRESSEE.test(text)) {
                seqActive = false
                continue
            }
            if (seqRule) {
                if (/^一是/.test(text)) {
                    if (isSeqStart(text)) {
                        const range = firstSentenceRange(text)
                        result.overrides[i] = {
                            ruleId: 'title3Seq', kind: 'partial',
                            range: range, fontRole: seqRule.fontRole || 'title3', bold: true
                        }
                        seqActive = true
                        continue
                    }
                    seqActive = false
                } else if (seqActive && isSeqNext(text)) {
                    const range = firstSentenceRange(text)
                    result.overrides[i] = {
                        ruleId: 'title3Seq', kind: 'partial',
                        range: range, fontRole: seqRule.fontRole || 'title3', bold: true
                    }
                    continue
                } else if (seqActive && !isHeadingText(text)) {
                    seqActive = false
                }
            }
            if (partialRule) {
                const info = partialHeadingInfo(text, String(model.listString || '').trim(), opts)
                if (info) {
                    result.overrides[i] = {
                        ruleId: 'headingPartial', kind: 'partial',
                        range: { start: info.start, end: info.end },
                        fontRole: info.fontRole, bold: false, level: info.level
                    }
                }
            }
        }
    }

    function isSubTitleCandidate(text, options) {
        const opts = options || {}
        const value = String(text == null ? '' : text).trim()
        if (!value || value.length > TITLE_MAX_LENGTH || value.length < 2) return false
        if (isTitleDateNote(value)) return false
        if (isHeadingText(value) || ADDRESSEE.test(value)) return false
        if (ATTACHMENT_NOTE.test(value) || ATTACHMENT_LABEL.test(value)) return false
        if (isDateLine(value) || isDocNumberLine(value, opts)) return false
        if (opts.words) {
            for (let i = 0; i < opts.words.length; i++) {
                if (opts.words[i] && value.indexOf(opts.words[i]) >= 0 && value.length <= 40) return true
            }
        }
        if (customWordMatch(value, opts)) return true
        if (/^(?:——|--)/.test(value)) {
            return value.length >= 3 && !/[：:。；;]$/.test(value)
        }
        if (/^[（(][\s\S]*[）)]$/.test(value)) {
            const inner = value.slice(1, -1).trim()
            if (inner.length < 2 || inner.length > 25) return false
            if (/[（()）]/.test(inner)) return false
            if (/^[一二三四五六七八九十百零〇两0-9０-９]+$/.test(inner)) return false
            return true
        }
        if (POSITION_LABEL.test(value)) return true
        if (orgMatchesUnit(value, orgOf(opts))) return true
        if (isPositionLine(value, opts)) return true
        if (isOrgNameText(value, opts)) return true
        return false
    }

    function isEmpty(model) {
        return !String(model.text || '').trim() && !model.image && !model.field && !model.revision
    }

    function isBarrierModel(model, options) {
        if (!model) return true
        if (model.inTable || model.image || model.inTextBox || model.field || model.revision) return true
        const text = String(model.text || '').trim()
        if (!text) return false
        if (ATTACHMENT_NOTE.test(text) || ATTACHMENT_LABEL.test(text)) return true
        if (ADDRESSEE.test(text) && !isTitleDateNote(text)) return true
        if (isHeadingText(text) || CN_ORDINAL.test(model.listString || '')) return true
        return false
    }

    function bodyLike(text) {
        const value = String(text || '').trim()
        if (!value) return false
        if (value.length > TITLE_MAX_LENGTH) return true
        return SENTENCE_END.test(value)
    }

    function normalizeModels(models) {
        return (models || []).map(function (model, index) {
            return Object.assign({
                ref: (model && model.ref) || String(index),
                index: index,
                text: ''
            }, model || {})
        })
    }

    function findRule(rules, predicate) {
        for (let i = 0; i < (rules || []).length; i++) {
            if (rules[i] && rules[i].enabled !== false && predicate(rules[i])) return rules[i]
        }
        return null
    }

    function recognize(models, options) {
        const opts = options || {}
        const list = normalizeModels(models)
        const rules = opts.rules || []
        const titleRule = findRule(rules, function (rule) {
            return rule.id === 'title' || rule.matchType === 'firstParagraph'
        })
        const subRule = findRule(rules, function (rule) { return rule.id === 'subTitle' })
        const result = {
            start: 0,
            leadingHeaderLines: [],
            titleLines: [],
            subTitleLines: [],
            addresseeLines: [],
            headingBlockEnd: null,
            barriers: [],
            hasMainTitle: false,
            overrides: {}
        }

        let i = 0
        while (i < list.length && isEmpty(list[i])) i++
        result.start = i
        function finish() {
            scanBody(list, result, opts)
            return result
        }
        if (opts.bodyOnly === true) return finish()
        if (i >= list.length) return finish()

        let titleStart = -1
        const leading = result.leadingHeaderLines
        const forced = Number(opts.forcedTitleIndex)
        if (!isNaN(forced) && forced >= 0 && forced < list.length) {
            titleStart = forced
            // 显式汇编边界之前的段不参与自动识别
            for (let k = 0; k < forced; k++) {
                if (!isEmpty(list[k])) leading.push(k)
            }
        } else {
            if (!titleRule) return finish()
            let scan = i
            let guard = 0
            while (scan < list.length && guard < 8) {
                const model = list[scan]
                if (isEmpty(model)) { scan++; continue }
                if (isBarrierModel(model, opts)) {
                    result.barriers.push(scan)
                    return finish()
                }
                const text = String(model.text || '').trim()
                if (model.pageBreak || model.pageBreakBefore) { scan++; continue }
                // 篇首稿别等独立说明保留原样，反向不把它认作后面主标题的副标题。
                if (isLeadingHeaderLine(text, opts) || isSubTitleCandidate(text, opts)) {
                    leading.push(scan)
                    scan++
                    guard++
                    continue
                }
                if (isTitleCandidate(text, opts)) {
                    titleStart = scan
                    break
                }
                result.barriers.push(scan)
                return finish()
            }
            if (titleStart < 0) return finish()
        }

        const titleLines = [titleStart]
        let titleText = String(list[titleStart].text || '').trim()
        let totalLength = titleText.length
        let cursor = titleStart
        while (titleLines.length < TITLE_MAX_LINES && cursor + 1 < list.length) {
            const next = list[cursor + 1]
            if (list[cursor].pageBreak || list[cursor].headingBarrier || isEmpty(next) || endsHeadingScan(next)) break
            if (isBarrierModel(next, opts)) break
            const nextText = String(next.text || '').trim()
            if (totalLength + nextText.length > TITLE_MAX_LENGTH) break
            if (!isTitleContinuation(nextText, titleText, opts)) break
            titleLines.push(cursor + 1)
            titleText += nextText
            totalLength += nextText.length
            cursor++
        }

        const subLines = []
        const addresseeLines = []
        let scan = cursor + 1
        // 主标题和副标题之后都允许普通空行。先检查结构，避免跨表格、分页或汇编跳过区。
        function skipBlanks(index) {
            const limit = index + 3
            while (index < limit && !endsHeadingScan(list[index]) && isEmpty(list[index])) index++
            return index
        }
        if (list[cursor].pageBreak || list[cursor].headingBarrier) scan = list.length
        let afterSubBlank = false
        scan = skipBlanks(scan)
        while (scan < list.length) {
            const model = list[scan]
            if (endsHeadingScan(model)) { result.barriers.push(scan); break }
            if (isEmpty(model)) break
            if (isAddresseeText(model.text, opts)) { addresseeLines.push(scan); break }
            if (!subRule || afterSubBlank) break
            if (isBarrierModel(model, opts)) { result.barriers.push(scan); break }
            const text = String(model.text || '').trim()
            if (isTitleDateNote(text)) { result.barriers.push(scan); break }
            if (subLines.length < 2 && isSubTitleCandidate(text, opts)) {
                subLines.push(scan)
                const next = scan + 1
                scan = skipBlanks(next)
                afterSubBlank = scan > next
                continue
            }
            if (!subLines.length && bodyLike(text)) result.barriers.push(scan)
            break
        }

        result.hasMainTitle = true
        result.titleLines = titleLines
        result.subTitleLines = subLines
        result.addresseeLines = addresseeLines
        result.headingBlockEnd = subLines.length ? subLines[subLines.length - 1] : titleLines[titleLines.length - 1]
        titleLines.forEach(function (index, position) {
            result.overrides[index] = {
                ruleId: 'title',
                outlineLevel: position === 0 ? 1 : 10
            }
        })
        subLines.forEach(function (index) {
            result.overrides[index] = {
                ruleId: 'subTitle',
                outlineLevel: 10
            }
        })
        return finish()
    }

    global.GwRecognizer = {
        TITLE_MAX_LENGTH: TITLE_MAX_LENGTH,
        TITLE_MAX_LINES: TITLE_MAX_LINES,
        DOC_TYPES: DOC_TYPES,
        recognize: recognize,
        isTitleDateNote: isTitleDateNote,
        isTitleCandidate: isTitleCandidate,
        isTitleContinuation: isTitleContinuation,
        isSubTitleCandidate: isSubTitleCandidate,
        isAddresseeText: isAddresseeText,
        isLeadingHeaderLine: isLeadingHeaderLine,
        isDocNumberLine: isDocNumberLine,
        isDateLine: isDateLine,
        isOrgNameText: isOrgNameText,
        isPositionLine: isPositionLine,
        endsWithDocType: endsWithDocType,
        escapeRegExp: escapeRegExp,
        isBarrierModel: isBarrierModel
    }
})(window)
