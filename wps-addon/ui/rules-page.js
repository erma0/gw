(function () {
    const $ = function (id) { return document.getElementById(id) }
    let rules = JSON.parse(JSON.stringify(GwRules.getRules()))
    const originalSettings = GwSettings.get()
    let revision = GwSettings.revision ? GwSettings.revision() : ''
    const fontDraft = JSON.parse(JSON.stringify(originalSettings.fonts))
    let selected = 0
    document.getElementById('fontSize').innerHTML = GwFontSize.options(16)
    let dirty = false
    let search = ''

    function current() {
        return rules[selected]
    }

    function escapeHtml(value) {
        return String(value == null ? '' : value)
            .replace(/&/g, '&amp;')
            .replace(/"/g, '&quot;')
            .replace(/</g, '&lt;')
    }

    function fontOf(rule) {
        if (rule.fontRole && rule.fontRole !== 'custom') {
            return fontDraft[rule.fontRole] || { name: '仿宋', size: 16, bold: false, italic: false }
        }
        return rule.font || { name: '仿宋', size: 16, bold: false, italic: false }
    }

    function renderList() {
        $('ruleCount').textContent = rules.length
        const keyword = search.trim().toLowerCase()
        const items = rules.map(function (rule, index) {
            return { rule: rule, index: index }
        }).filter(function (item) {
            return !keyword || (item.rule.name || '').toLowerCase().indexOf(keyword) >= 0
        })

        $('ruleEmpty').hidden = items.length > 0
        $('ruleList').innerHTML = items.map(function (item) {
            const rule = item.rule
            const classes = ['rule-item']
            if (item.index === selected) classes.push('active')
            if (rule.enabled === false) classes.push('disabled')
            return '<div class="' + classes.join(' ') + '" data-index="' + item.index + '">' +
                '<input type="checkbox" class="rule-enabled"' + (rule.enabled !== false ? ' checked' : '') + '>' +
                '<span class="name">' + escapeHtml(rule.name) + '</span>' +
                '<span class="badge">' + (rule.builtin ? '内置' : '自定义') + '</span>' +
                '</div>'
        }).join('')

        $('ruleList').querySelectorAll('.rule-item').forEach(function (item) {
            item.addEventListener('click', function (event) {
                if (event.target.classList.contains('rule-enabled')) return
                readForm(false)
                selected = Number(item.getAttribute('data-index'))
                renderList()
                fillForm()
            })
        })
        $('ruleList').querySelectorAll('.rule-enabled').forEach(function (checkbox) {
            checkbox.addEventListener('change', function () {
                const index = Number(checkbox.closest('.rule-item').getAttribute('data-index'))
                rules[index].enabled = checkbox.checked
                if (index === selected) $('ruleEnabled').checked = checkbox.checked
                dirty = true
                setStatus('', false)
                renderList()
            })
        })
    }

    function fillForm() {
        const rule = current()
        if (!rule) return
        const font = fontOf(rule)
        const paragraph = rule.paragraph || {}

        $('ruleName').value = rule.name || ''
        $('ruleEnabled').checked = rule.enabled !== false
        const type = $('matchType')
        const internal = type.querySelector('[data-internal]')
        if (internal) internal.remove()
        type.disabled = rule.matchType === 'recognizer' || rule.matchType === 'context'
        if (type.disabled) {
            const option = document.createElement('option')
            option.dataset.internal = 'true'
            option.value = rule.matchType
            option.textContent = rule.matchType === 'context' ? '内置上下文识别' : '内置标题识别'
            type.appendChild(option)
        }
        type.value = rule.matchType || 'regex'
        $('pattern').value = rule.pattern || ''
        $('fontRole').value = rule.fontRole || 'custom'
        $('fontName').value = font.name || ''
        $('fontSize').value = String(font.size || 16)
        $('fontBold').checked = !!font.bold
        $('fontItalic').checked = !!font.italic
        $('alignment').value = String(paragraph.alignment === undefined ? 0 : paragraph.alignment)
        $('firstLineIndent').value = paragraph.firstLineIndent === undefined ? 0 : paragraph.firstLineIndent
        $('rightIndent').value = paragraph.rightIndent === undefined ? '' : paragraph.rightIndent
        $('spaceBefore').value = paragraph.spaceBefore === undefined ? 0 : paragraph.spaceBefore
        $('spaceAfter').value = paragraph.spaceAfter === undefined ? 0 : paragraph.spaceAfter
        $('outlineLevel').value = String(paragraph.outlineLevel === undefined ? 10 : paragraph.outlineLevel)
        $('lineSpacingRule').value = paragraph.lineSpacingRule === undefined ? '' : String(paragraph.lineSpacingRule)
        $('lineSpacing').value = paragraph.lineSpacing === undefined ? '' : paragraph.lineSpacing
        $('ruleAutoNumber').checked = rule.autoNumber === undefined
            ? !!originalSettings.rulesAutoNumber
            : rule.autoNumber !== false

        updateControlState()
        $('deleteRule').disabled = !!rule.builtin
        $('moveUp').disabled = selected === 0
        $('moveDown').disabled = selected === rules.length - 1
    }

    function updateControlState() {
        const isRegex = $('matchType').value === 'regex'
        $('pattern').disabled = !isRegex
        $('lineSpacing').disabled = $('lineSpacingRule').value === ''
    }

    function refreshCurrentItem() {
        const rule = current()
        if (!rule) return
        const row = $('ruleList').querySelector('.rule-item[data-index="' + selected + '"]')
        if (!row) return
        const name = row.querySelector('.name')
        if (name) name.textContent = rule.name || ''
        const enabled = row.querySelector('.rule-enabled')
        if (enabled) enabled.checked = rule.enabled !== false
    }

    function setStatus(message, isError) {
        const status = $('status')
        status.textContent = message || ''
        status.className = isError ? 'status error-text' : 'status'
    }

    function readForm(showErrors) {
        const rule = current()
        if (!rule) return null
        if (!showErrors) setStatus('', false)

        function fail(message) {
            if (showErrors) setStatus(message, true)
            return null
        }

        const name = $('ruleName').value.trim()
        const pattern = $('pattern').value
        const fontSize = GwFontSize.ptOf($('fontSize').value)
        const firstLineIndent = Number($('firstLineIndent').value)
        const rightIndentText = $('rightIndent').value.trim()
        const rightIndent = rightIndentText === '' ? null : Number(rightIndentText)
        const spaceBefore = Number($('spaceBefore').value)
        const spaceAfter = Number($('spaceAfter').value)
        const lineSpacing = $('lineSpacing').value === '' ? null : Number($('lineSpacing').value)
        const lineSpacingRule = $('lineSpacingRule').value === '' ? null : Number($('lineSpacingRule').value)

        if (!name) return fail('规则名称不能为空')
        if (!Number.isFinite(fontSize) || fontSize < 1 || fontSize > 200) {
            return fail('字号必须是 1-200 的数字')
        }
        if (!Number.isFinite(firstLineIndent) || firstLineIndent < 0 || firstLineIndent > 20) {
            return fail('首行缩进必须是 0-20 字符')
        }
        if (rightIndent !== null && (!Number.isFinite(rightIndent) || rightIndent < 0 || rightIndent > 20)) {
            return fail('右缩进必须是 0-20 字符，留空表示不设置')
        }
        if (!Number.isFinite(spaceBefore) || spaceBefore < 0 || spaceBefore > 200) {
            return fail('段前必须是 0-200 磅')
        }
        if (!Number.isFinite(spaceAfter) || spaceAfter < 0 || spaceAfter > 200) {
            return fail('段后必须是 0-200 磅')
        }
        if (lineSpacing !== null && (!Number.isFinite(lineSpacing) || lineSpacing < 1 || lineSpacing > 200)) {
            return fail('行距必须是 1-200 磅')
        }
        if (lineSpacingRule === 4 && lineSpacing === null) {
            return fail('行距规则选固定值时必须填写行距值')
        }
        if ($('matchType').value === 'regex' && pattern) {
            try {
                new RegExp(pattern)
            } catch (e) {
                return fail('正则表达式无效：\n' + e.message)
            }
        }

        rule.name = name
        rule.enabled = $('ruleEnabled').checked
        if (!$('matchType').disabled) rule.matchType = $('matchType').value
        rule.pattern = pattern
        rule.fontRole = $('fontRole').value

        const font = {
            name: $('fontName').value.trim() || '仿宋',
            size: fontSize,
            bold: $('fontBold').checked,
            italic: $('fontItalic').checked
        }
        if (rule.fontRole === 'custom') {
            rule.font = font
        } else {
            fontDraft[rule.fontRole] = font
        }

        rule.paragraph = {
            alignment: Number($('alignment').value),
            firstLineIndent: firstLineIndent,
            spaceBefore: spaceBefore,
            spaceAfter: spaceAfter,
            outlineLevel: Number($('outlineLevel').value)
        }
        if (rightIndent !== null) rule.paragraph.rightIndent = rightIndent
        if (lineSpacingRule !== null) {
            rule.paragraph.lineSpacingRule = lineSpacingRule
            if (lineSpacing !== null) rule.paragraph.lineSpacing = lineSpacing
        }
        rule.autoNumber = $('ruleAutoNumber').checked

        setStatus('', false)
        refreshCurrentItem()
        return rule
    }

    function save() {
        if (!readForm(true)) return
        try {
            GwRules.saveRules(rules, {
                fonts: JSON.parse(JSON.stringify(fontDraft)),
                rulesAutoNumber: $('autoNumber').checked
            }, { activeTemplateId: originalSettings.activeTemplateId, revision: revision })
            revision = GwSettings.revision ? GwSettings.revision() : revision
            dirty = false
            setStatus('已保存', false)
        } catch (e) {
            if (e && (e.code === 'template-changed' || e.code === 'revision-changed')) {
                setStatus(e.message, true)
                return
            }
            GwApi.showError(e, '保存规则失败')
        }
    }

    function addRule() {
        if (!readForm(true)) return
        const bodyFont = fontDraft.body || { name: '仿宋', size: 16 }
        rules.push({
            id: 'custom_' + Date.now(),
            name: '自定义规则',
            builtin: false,
            enabled: true,
            matchType: 'regex',
            pattern: '',
            fontRole: 'custom',
            font: { name: bodyFont.name, size: bodyFont.size, bold: false, italic: false },
            paragraph: { alignment: 3, firstLineIndent: 2, outlineLevel: 10, spaceBefore: 0, spaceAfter: 0 }
        })
        selected = rules.length - 1
        dirty = true
        search = ''
        $('ruleSearch').value = ''
        renderList()
        fillForm()
        $('ruleName').focus()
    }

    function removeRule() {
        const rule = current()
        if (!rule || rule.builtin) return
        if (!confirm('删除规则“' + rule.name + '”？')) return
        rules.splice(selected, 1)
        selected = Math.max(0, selected - 1)
        dirty = true
        renderList()
        fillForm()
    }

    function move(offset) {
        if (!readForm(true)) return
        const target = selected + offset
        if (target < 0 || target >= rules.length) return
        const temp = rules[selected]
        rules[selected] = rules[target]
        rules[target] = temp
        selected = target
        dirty = true
        renderList()
        fillForm()
    }

    function reset() {
        if (!confirm('恢复默认排版规则？\n点击“保存”后才会真正生效。')) return
        rules = JSON.parse(JSON.stringify(GwRules.DEFAULT_RULES))
        selected = 0
        dirty = true
        renderList()
        fillForm()
    }

    document.querySelectorAll('#ruleName,#ruleEnabled,#ruleAutoNumber,#pattern,#fontName,#fontSize,#fontBold,#fontItalic,#alignment,#firstLineIndent,#rightIndent,#spaceBefore,#spaceAfter,#outlineLevel,#lineSpacing,#lineSpacingRule').forEach(function (element) {
        element.addEventListener('input', function () { dirty = true; readForm(); updateControlState() })
        element.addEventListener('change', function () { dirty = true; readForm(); updateControlState() })
    })

    $('matchType').addEventListener('change', function () {
        dirty = true
        readForm(false)
        updateControlState()
    })

    $('fontRole').addEventListener('change', function () {
        const rule = current()
        if (!rule) return
        dirty = true

        const previousRole = rule.fontRole
        const editedFont = {
            name: $('fontName').value.trim() || '仿宋',
            size: GwFontSize.ptOf($('fontSize').value) || 16,
            bold: $('fontBold').checked,
            italic: $('fontItalic').checked
        }
        if (previousRole === 'custom') rule.font = editedFont
        else fontDraft[previousRole] = editedFont

        const nextRole = $('fontRole').value
        rule.fontRole = nextRole
        const nextFont = nextRole === 'custom'
            ? (rule.font || editedFont)
            : (fontDraft[nextRole] || editedFont)
        $('fontName').value = nextFont.name || '仿宋'
        $('fontSize').value = String(nextFont.size || 16)
        $('fontBold').checked = !!nextFont.bold
        $('fontItalic').checked = !!nextFont.italic

        if (!readForm(true)) {
            fillForm()
            return
        }
        renderList()
        fillForm()
    })

    $('addRule').addEventListener('click', addRule)
    $('ruleSearch').addEventListener('input', function () {
        search = $('ruleSearch').value
        renderList()
    })
    $('deleteRule').addEventListener('click', removeRule)
    $('moveUp').addEventListener('click', function () { move(-1) })
    $('moveDown').addEventListener('click', function () { move(1) })
    $('resetRules').addEventListener('click', reset)
    $('save').addEventListener('click', save)
    $('close').addEventListener('click', closeDialog)

    function closeDialog() {
        if (dirty && !confirm('有未保存的修改，确定关闭？')) return
        window.close()
    }

    $('autoNumber').addEventListener('change', function () { dirty = true })
    document.addEventListener('input', function (event) {
        if (event.target.closest('.rule-detail')) setStatus('', false)
    })
    document.addEventListener('change', function (event) {
        if (event.target.closest('.rule-detail')) setStatus('', false)
    })
    if (window.GwDialog) window.GwDialog.bind({ save: save, cancel: closeDialog })

    $('autoNumber').checked = !!GwSettings.get().rulesAutoNumber
    if (window.GwFontCombo) window.GwFontCombo.attach($('fontName'))
    renderList()
    fillForm()
})(window)
