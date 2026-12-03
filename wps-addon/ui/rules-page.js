(function () {
    const $ = function (id) { return document.getElementById(id) }
    let rules = JSON.parse(JSON.stringify(GwRules.getRules()))
    let selected = 0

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
        return GwRules.resolveFont(rule) || { name: '仿宋', size: 16, bold: false, italic: false }
    }

    function loadFontList() {
        try {
            const fontNames = window.Application.FontNames
            const names = []
            for (let i = 1; i <= fontNames.Count; i++) names.push(fontNames.Item(i))
            names.sort(function (a, b) { return a.localeCompare(b, 'zh-CN') })
            $('fontList').innerHTML = names.map(function (name) {
                return '<option value="' + escapeHtml(name) + '"></option>'
            }).join('')
        } catch (e) {
            console.warn('读取字体列表失败', e)
        }
    }

    function renderList() {
        $('ruleList').innerHTML = rules.map(function (rule, index) {
            return '<div class="rule-item' + (index === selected ? ' active' : '') + '" data-index="' + index + '">' +
                '<input type="checkbox" class="rule-enabled"' + (rule.enabled !== false ? ' checked' : '') + '>' +
                '<span class="name">' + escapeHtml(rule.name) + '</span>' +
                '<span class="badge">' + (rule.builtin ? '内置' : '自定义') + '</span>' +
                '</div>'
        }).join('')

        $('ruleList').querySelectorAll('.rule-item').forEach(function (item) {
            item.addEventListener('click', function (event) {
                if (event.target.classList.contains('rule-enabled')) return
                selected = Number(item.getAttribute('data-index'))
                renderList()
                fillForm()
            })
        })
        $('ruleList').querySelectorAll('.rule-enabled').forEach(function (checkbox) {
            checkbox.addEventListener('change', function () {
                const index = Number(checkbox.closest('.rule-item').getAttribute('data-index'))
                rules[index].enabled = checkbox.checked
                $('status').textContent = ''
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
        $('matchType').value = rule.matchType || 'regex'
        $('pattern').value = rule.pattern || ''
        $('fontRole').value = rule.fontRole || 'custom'
        $('fontName').value = font.name || ''
        $('fontSize').value = font.size || 16
        $('fontBold').checked = !!font.bold
        $('fontItalic').checked = !!font.italic
        $('alignment').value = String(paragraph.alignment === undefined ? 0 : paragraph.alignment)
        $('firstLineIndent').value = paragraph.firstLineIndent === undefined ? 0 : paragraph.firstLineIndent
        $('outlineLevel').value = String(paragraph.outlineLevel === undefined ? 10 : paragraph.outlineLevel)
        $('lineSpacingRule').value = paragraph.lineSpacingRule === undefined ? '' : String(paragraph.lineSpacingRule)
        $('lineSpacing').value = paragraph.lineSpacing === undefined ? '' : paragraph.lineSpacing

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

    function readForm() {
        const rule = current()
        if (!rule) return

        rule.name = $('ruleName').value.trim() || '未命名规则'
        rule.enabled = $('ruleEnabled').checked
        rule.matchType = $('matchType').value
        rule.pattern = $('pattern').value
        rule.fontRole = $('fontRole').value

        const font = {
            name: $('fontName').value.trim() || '仿宋',
            size: Number($('fontSize').value) || 16,
            bold: $('fontBold').checked,
            italic: $('fontItalic').checked
        }
        if (rule.fontRole === 'custom') {
            rule.font = font
        } else {
            GwSettings.get().fonts[rule.fontRole] = font
        }

        rule.paragraph = {
            alignment: Number($('alignment').value),
            firstLineIndent: Number($('firstLineIndent').value) || 0,
            outlineLevel: Number($('outlineLevel').value)
        }
        if ($('lineSpacingRule').value !== '') {
            rule.paragraph.lineSpacingRule = Number($('lineSpacingRule').value)
            if ($('lineSpacing').value !== '') {
                rule.paragraph.lineSpacing = Number($('lineSpacing').value)
            }
        }

        $('status').textContent = ''
        renderList()
    }

    function save() {
        readForm()
        GwSettings.get().rulesAutoNumber = $('autoNumber').checked
        GwRules.saveRules(rules)
        GwSettings.save(GwSettings.get())
        $('status').textContent = '已保存'
    }

    function addRule() {
        readForm()
        const bodyFont = GwSettings.get().fonts.body || { name: '仿宋', size: 16 }
        rules.push({
            id: 'custom_' + Date.now(),
            name: '自定义规则',
            builtin: false,
            enabled: true,
            matchType: 'regex',
            pattern: '',
            fontRole: 'custom',
            font: { name: bodyFont.name, size: bodyFont.size, bold: false, italic: false },
            paragraph: { alignment: 0, firstLineIndent: 2, outlineLevel: 10 }
        })
        selected = rules.length - 1
        renderList()
        fillForm()
    }

    function removeRule() {
        const rule = current()
        if (!rule || rule.builtin) return
        if (!confirm('删除规则“' + rule.name + '”？')) return
        rules.splice(selected, 1)
        selected = Math.max(0, selected - 1)
        renderList()
        fillForm()
    }

    function move(offset) {
        readForm()
        const target = selected + offset
        if (target < 0 || target >= rules.length) return
        const temp = rules[selected]
        rules[selected] = rules[target]
        rules[target] = temp
        selected = target
        renderList()
        fillForm()
    }

    function reset() {
        if (!confirm('恢复默认排版规则？')) return
        rules = JSON.parse(JSON.stringify(GwRules.resetRules()))
        selected = 0
        renderList()
        fillForm()
    }

    document.querySelectorAll('#ruleName,#pattern,#fontName,#fontSize,#fontBold,#fontItalic,#alignment,#firstLineIndent,#outlineLevel,#lineSpacing,#lineSpacingRule').forEach(function (element) {
        element.addEventListener('input', function () { readForm(); updateControlState() })
        element.addEventListener('change', function () { readForm(); updateControlState() })
    })

    $('matchType').addEventListener('change', function () {
        readForm()
        updateControlState()
    })

    $('fontRole').addEventListener('change', function () {
        const rule = current()
        if (!rule) return
        const previousRole = rule.fontRole
        if (previousRole === 'custom') {
            rule.font = {
                name: $('fontName').value.trim() || '仿宋',
                size: Number($('fontSize').value) || 16,
                bold: $('fontBold').checked,
                italic: $('fontItalic').checked
            }
        }
        rule.fontRole = $('fontRole').value
        renderList()
        fillForm()
    })

    $('addRule').addEventListener('click', addRule)
    $('deleteRule').addEventListener('click', removeRule)
    $('moveUp').addEventListener('click', function () { move(-1) })
    $('moveDown').addEventListener('click', function () { move(1) })
    $('resetRules').addEventListener('click', reset)
    $('save').addEventListener('click', save)
    $('close').addEventListener('click', function () { window.close() })

    $('autoNumber').checked = !!GwSettings.get().rulesAutoNumber
    loadFontList()
    renderList()
    fillForm()
})(window)
