(function () {
    const $ = function (id) { return document.getElementById(id) }
    const settings = GwSettings.get()
    let revision = GwSettings.revision ? GwSettings.revision() : ''
    const list = $('rules')
    let dirty = false

    function setError(message) {
        const box = $('error')
        box.textContent = message || ''
        box.hidden = !message
    }

    function setStatus(message) {
        $('status').textContent = message || ''
    }

    function markDirty() {
        dirty = true
        setError('')
        setStatus('')
    }

    // 设置里仍按 “* 查找 => 替换” 存字符串，弹窗里拆成两个输入框
    function parseLine(line) {
        const text = String(line || '').replace(/^\s+/, '')
        const index = text.indexOf('=>')
        if (index <= 0) return null
        let find = text.substring(0, index).trim()
        const wildcard = find.charAt(0) === '*'
        if (wildcard) find = find.substring(1).trim()
        if (!find) return null
        // 分隔符后只吃掉一个空格，其余空格属于替换内容
        const raw = text.substring(index + 2)
        return { wildcard: wildcard, find: find, replace: raw.charAt(0) === ' ' ? raw.substring(1) : raw }
    }

    function addRow(rule, focus) {
        const row = document.createElement('div')
        row.className = 'rule-row'

        const wild = document.createElement('label')
        wild.className = 'check wild'
        wild.title = '勾选后按 Word 通配符查找，括号可用 \\1 引用'
        const checkbox = document.createElement('input')
        checkbox.type = 'checkbox'
        checkbox.checked = !!(rule && rule.wildcard)
        const star = document.createElement('span')
        star.textContent = '*'
        wild.appendChild(checkbox)
        wild.appendChild(star)

        const find = document.createElement('input')
        find.type = 'text'
        find.className = 'rule-find'
        find.placeholder = '查找内容'
        find.value = rule ? rule.find : ''

        const arrow = document.createElement('span')
        arrow.className = 'rule-arrow'
        arrow.textContent = '→'

        const replace = document.createElement('input')
        replace.type = 'text'
        replace.className = 'rule-replace'
        replace.placeholder = '替换为'
        replace.value = rule ? rule.replace : ''

        const remove = document.createElement('button')
        remove.type = 'button'
        remove.className = 'ghost rule-del'
        remove.title = '删除这一行'
        remove.textContent = '×'
        remove.addEventListener('click', function () {
            row.parentNode.removeChild(row)
            markDirty()
        })

        row.appendChild(wild)
        row.appendChild(find)
        row.appendChild(arrow)
        row.appendChild(replace)
        row.appendChild(remove)
        list.appendChild(row)
        if (focus) find.focus()
    }

    function rows() {
        return Array.prototype.map.call(list.querySelectorAll('.rule-row'), function (row) {
            return {
                wildcard: row.querySelector('input[type="checkbox"]').checked,
                find: row.querySelector('.rule-find').value.trim(),
                replace: row.querySelector('.rule-replace').value
            }
        })
    }

    function ruleLines(items) {
        return items.filter(function (item) {
            return item.find
        }).map(function (item) {
            return (item.wildcard ? '* ' : '') + item.find + ' => ' + String(item.replace)
        })
    }

    function close() {
        if (dirty && !confirm('有未保存的修改，确定关闭？')) return
        window.close()
    }

    function run() {
        const items = rows()
        for (let i = 0; i < items.length; i++) {
            if (items[i].find || !items[i].replace.trim()) continue
            setError('第 ' + (i + 1) + ' 行缺少查找内容')
            return
        }
        const lines = ruleLines(items)
        if (!lines.length) {
            setError('请先添加替换规则')
            return
        }
        setError('')
        // 只写替换规则，避免旧快照覆盖其他窗口的修改
        try {
            GwSettings.patch({
                replaceRules: lines,
                replaceRulesMigrated: true
            }, { revision: revision })
            revision = GwSettings.revision ? GwSettings.revision() : revision
        } catch (e) {
            if (e && e.code === 'revision-changed') {
                setError(e.message)
                return
            }
            throw e
        }
        dirty = false

        let result = null
        try {
            result = window.GwClean.autoReplace() || { total: 0, hits: 0 }
        } catch (e) {
            setStatus('')
            setError('替换失败：' + ((e && e.message) || e))
            return
        }
        setStatus('已执行 ' + result.total + ' 条规则，命中 ' + result.hits + ' 条规则' +
            (result.selectionOnly ? '（选区）' : '（全文）'))
    }

    function restoreBuiltin() {
        if (!confirm('将恢复为内置规则，当前规则会被覆盖。\n继续？')) return
        const builtin = GwSettings.BUILTIN_REPLACE_RULES || []
        list.innerHTML = ''
        builtin.forEach(function (line) {
            const rule = parseLine(line)
            if (rule) addRow(rule, false)
        })
        if (!list.children.length) addRow(null, false)
        markDirty()
    }

    const saved = settings.replaceRules || []
    saved.forEach(function (line) {
        const rule = parseLine(line)
        if (rule) addRow(rule, false)
    })
    if (!list.children.length) addRow(null, false)

    document.addEventListener('input', markDirty)
    document.addEventListener('change', markDirty)
    $('addRule').addEventListener('click', function () {
        addRow(null, true)
        markDirty()
    })
    $('resetRules').addEventListener('click', restoreBuiltin)
    $('run').addEventListener('click', run)
    $('close').addEventListener('click', close)
    if (window.GwDialog) window.GwDialog.bind({ save: run, cancel: close })
})(window)
