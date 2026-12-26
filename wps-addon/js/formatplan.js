(function (global) {
    // 共享格式计划：把识别结果翻译成段落级计划（规则、字体角色、段落格式、跳过原因与安全插入位置）。
    // XML 与 COM 两条应用循环都从这里取计划，不在各自循环里重新判断标题。
    function findRule(list, id) {
        for (let i = 0; i < (list || []).length; i++) {
            const rule = list[i]
            if (!rule || rule.enabled === false) continue
            if (rule.id === id) return rule
        }
        return null
    }

    function findTitleRule(list) {
        return findRule(list, 'title') || (list || []).find(function (rule) {
            return rule && rule.enabled !== false && rule.matchType === 'firstParagraph'
        }) || null
    }

    function build(options) {
        const opts = options || {}
        const recognition = opts.recognition || null
        const rules = opts.rules || []
        const allRules = opts.allRules || rules
        const models = opts.models || []
        const result = {
            byIndex: Object.create(null),
            skippedIndexes: Object.create(null),
            blankAfter: null,
            headingBlockEnd: null
        }
        const overrides = (recognition && recognition.overrides) || {}
        const hasOverrides = Object.keys(overrides).length > 0
        if (!recognition || (!recognition.hasMainTitle && !hasOverrides &&
            !(recognition.leadingHeaderLines || []).length)) return result

        const titleRule = opts.titleRule || findTitleRule(rules) || findTitleRule(allRules)
        const subRule = findRule(rules, 'subTitle') || findRule(allRules, 'subTitle')
        const addresseeRule = findRule(rules, 'addressee') || findRule(allRules, 'addressee')

        const titleIndexes = recognition.titleLines || []
        titleIndexes.forEach(function (index, position) {
            const base = recognition.overrides && recognition.overrides[index]
            const rule = titleRule
            if (!rule) return
            const outlineLevel = base && typeof base.outlineLevel === 'number'
                ? base.outlineLevel : (position === 0 ? 1 : 10)
            const paragraph = Object.assign({}, rule.paragraph || {}, { outlineLevel: outlineLevel })
            const model = models[index]
            result.byIndex[index] = {
                paragraphId: model && model.ref ? model.ref : String(index),
                ruleId: rule.id || 'title',
                rule: Object.assign({}, rule, { paragraph: paragraph }),
                font: { role: rule.fontRole || 'title' },
                paragraph: paragraph,
                outlineLevel: outlineLevel,
                rangeFonts: [],
                insertBefore: null,
                skipReason: ''
            }
        })

        ;(recognition.subTitleLines || []).forEach(function (index) {
            const rule = subRule
            if (!rule) return
            const paragraph = Object.assign({}, rule.paragraph || {}, { outlineLevel: 10 })
            const model = models[index]
            result.byIndex[index] = {
                paragraphId: model && model.ref ? model.ref : String(index),
                ruleId: rule.id,
                rule: Object.assign({}, rule, { paragraph: paragraph }),
                font: { role: rule.fontRole || 'subTitle' },
                paragraph: paragraph,
                outlineLevel: 10,
                rangeFonts: [],
                insertBefore: null,
                skipReason: ''
            }
        })

        ;(recognition.addresseeLines || []).forEach(function (index) {
            const rule = addresseeRule
            if (!rule) return
            const paragraph = Object.assign({}, rule.paragraph || {}, { outlineLevel: 10 })
            const model = models[index]
            result.byIndex[index] = {
                paragraphId: model && model.ref ? model.ref : String(index),
                ruleId: rule.id,
                rule: Object.assign({}, rule, { paragraph: paragraph }),
                font: { role: rule.fontRole || 'body' },
                paragraph: paragraph,
                outlineLevel: 10,
                rangeFonts: [],
                insertBefore: null,
                skipReason: ''
            }
        })

        ;(recognition.leadingHeaderLines || []).forEach(function (index) {
            const model = models[index]
            result.skippedIndexes[index] = 'leading-header'
            result.byIndex[index] = {
                paragraphId: model && model.ref ? model.ref : String(index),
                ruleId: '',
                rule: null,
                font: null,
                paragraph: {},
                outlineLevel: 0,
                rangeFonts: [],
                insertBefore: null,
                skipReason: 'leading-header'
            }
        })

        if (typeof recognition.headingBlockEnd === 'number') {
            result.headingBlockEnd = recognition.headingBlockEnd
            result.blankAfter = recognition.headingBlockEnd
        }

        // 局部字体覆盖（一是/二是序号式标题、段首式标题）：段落本体按正文，前缀套标题字体
        Object.keys(overrides).forEach(function (key) {
            const index = Number(key)
            const entry = overrides[key]
            if (!entry || entry.kind !== 'partial' || result.byIndex[index]) return
            const bodyRule = findRule(rules, 'body')
            if (!bodyRule || !entry.range) return
            const paragraph = Object.assign({}, bodyRule.paragraph || {}, { outlineLevel: 10 })
            const fontRole = entry.fontRole || (entry.ruleId === 'title3Seq' ? 'title3' : 'title1')
            const fontRule = fontRole === 'custom'
                ? findRule(rules, entry.level ? 'title' + entry.level : entry.ruleId) : null
            const model = models[index]
            result.byIndex[index] = {
                paragraphId: model && model.ref ? model.ref : String(index),
                ruleId: entry.ruleId || 'headingPartial',
                baseRuleId: bodyRule.id || 'body',
                rule: Object.assign({}, bodyRule, { paragraph: paragraph }),
                font: { role: bodyRule.fontRole || 'body' },
                paragraph: paragraph,
                outlineLevel: 10,
                rangeFonts: [{
                    start: entry.range.start,
                    end: entry.range.end,
                    fontRole: fontRole,
                    font: fontRule && fontRule.font,
                    bold: entry.bold === true,
                    ruleId: entry.ruleId || 'headingPartial'
                }],
                insertBefore: null,
                skipReason: ''
            }
        })
        return result
    }

    // 过滤计划中落在跳过区/目录区/表格之外的条目，供两条后端循环共用
    function isSkipped(plan, index) {
        if (!plan || !plan.skippedIndexes) return false
        return !!plan.skippedIndexes[index]
    }

    global.GwFormatPlan = {
        build: build,
        isSkipped: isSkipped,
        findRule: findRule,
        findTitleRule: findTitleRule
    }
})(window)
