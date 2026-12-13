(function () {
    const PRESETS = {
        blank: ['removeParagraphLeadingSpaces', 'removeEmptyLines', 'removeBlankPages'],
        layout: ['removeEmptyLines', 'removePageBreaks', 'reflowParagraphs', 'convertLineBreaksToParagraphs'],
        final: ['removeHyperlinks', 'removeTableEmptyRows', 'removeHeaderWatermark']
    }

    // 包含关系或互斥关系，写在 clean-guide.html 的 data-excludes 上
    const CONFLICT_NOTES = {
        'removeAllSpaces>removeParagraphLeadingSpaces': '「删除所有空格」已包含「删除段首空格」',
        'punctuationToChinese>punctuationToEnglish': '「标点转中文」与「标点转英文」互斥',
        'punctuationToEnglish>punctuationToChinese': '「标点转英文」与「标点转中文」互斥'
    }

    function $(id) {
        return document.getElementById(id)
    }

    function boxes() {
        return Array.prototype.slice.call(document.querySelectorAll('input[data-action]'))
    }

    function actionOf(box) {
        return box.getAttribute('data-action')
    }

    function labelOf(action) {
        const list = boxes()
        for (let i = 0; i < list.length; i++) {
            if (actionOf(list[i]) !== action) continue
            const label = list[i].closest('label')
            return label ? label.textContent.trim() : action
        }
        return action
    }

    function buildRules() {
        const rules = []
        boxes().forEach(function (box) {
            const source = actionOf(box)
            const targets = (box.getAttribute('data-excludes') || '').split(/\s+/)
            targets.forEach(function (target) {
                if (target) rules.push({ source: source, target: target })
            })
        })
        return rules
    }

    const RULES = buildRules()

    function selectedActions() {
        return boxes().filter(function (box) {
            return box.checked
        }).map(function (box) {
            return actionOf(box)
        })
    }

    function updateCount() {
        $('selectedCount').textContent = '已选 ' + selectedActions().length + ' 项'
    }

    function setError(message) {
        const error = $('error')
        error.textContent = message || ''
        error.hidden = !message
    }

    function setNotice(message) {
        const notice = $('notice')
        notice.textContent = message || ''
        notice.hidden = !message
    }

    function setStatus(text, failed) {
        const status = $('status')
        status.textContent = text
        status.className = failed ? 'status error-text' : 'status'
    }

    function blockBox(box, source) {
        const label = box.closest('label')
        box.disabled = true
        if (!label) return
        if (!label.hasAttribute('data-title')) {
            label.setAttribute('data-title', label.getAttribute('title') || '')
        }
        const base = label.getAttribute('data-title')
        const note = CONFLICT_NOTES[source + '>' + actionOf(box)] ||
            '与「' + labelOf(source) + '」不能同时执行'
        label.classList.add('is-disabled')
        label.setAttribute('title', (base ? base + '\n' : '') + note)
    }

    function unblockBox(box) {
        const label = box.closest('label')
        box.disabled = false
        if (!label) return
        label.classList.remove('is-disabled')
        if (label.hasAttribute('data-title')) {
            label.setAttribute('title', label.getAttribute('data-title'))
        }
    }

    // source 为刚勾选的项目：保留它，自动取消并禁用与之冲突的项目
    function syncConflicts(source) {
        const checked = {}
        boxes().forEach(function (box) {
            if (box.checked) checked[actionOf(box)] = true
        })

        const notes = []
        const disabledNotes = []
        if (source && checked[source]) {
            RULES.forEach(function (rule) {
                if (rule.source !== source || !checked[rule.target]) return
                boxes().forEach(function (box) {
                    if (actionOf(box) === rule.target) box.checked = false
                })
                delete checked[rule.target]
                notes.push(CONFLICT_NOTES[source + '>' + rule.target] ||
                    '「' + labelOf(source) + '」与「' + labelOf(rule.target) + '」不能同时选择')
            })
        }

        boxes().forEach(function (box) {
            const action = actionOf(box)
            const blockers = RULES.filter(function (rule) {
                return rule.target === action && checked[rule.source]
            })
            if (!blockers.length) {
                unblockBox(box)
                return
            }
            const note = CONFLICT_NOTES[blockers[0].source + '>' + action] ||
                '「' + labelOf(blockers[0].source) + '」与「' + labelOf(action) + '」不能同时执行'
            if (box.checked) {
                box.checked = false
                delete checked[action]
                if (source && notes.indexOf(note) < 0) notes.push(note)
            } else if (source && blockers.some(function (rule) { return rule.source === source }) &&
                notes.indexOf(note) < 0 && disabledNotes.indexOf(note) < 0) {
                disabledNotes.push(note)
            }
            blockBox(box, blockers[0].source)
        })

        if (notes.length) setNotice(notes.join('；') + '，已自动取消。')
        else if (disabledNotes.length) setNotice(disabledNotes.join('；') + '，已禁用。')
        else if (source) setNotice('')
        updateCount()
    }

    function applyPreset(name) {
        const preset = PRESETS[name] || []
        boxes().forEach(function (box) {
            box.checked = preset.indexOf(actionOf(box)) >= 0
        })
        syncConflicts('')
        setError('')
        setNotice('')
        updateCount()
    }

    function run() {
        syncConflicts('')
        const actions = selectedActions()
        if (!actions.length) {
            setError('请至少选择一项')
            return
        }
        setError('')
        if (!confirm('将依次执行 ' + actions.length + ' 项清理操作，是否继续？')) return

        setStatus('正在执行…', false)
        let result
        try {
            result = window.GwClean.runBatch(actions)
        } catch (e) {
            const message = e && e.message ? e.message : String(e)
            setStatus('执行失败', true)
            setError('批量清理已中断：' + message + '\n请检查文档后重试。')
            return
        }
        const seconds = ((result.totalMs || 0) / 1000).toFixed(1)
        const text = (result.failed
            ? '完成 ' + result.done + ' 项，' + result.failed + ' 项失败'
            : '已完成 ' + result.done + ' 项') + '，耗时 ' + seconds + ' 秒'
        setStatus(text, !!result.failed)
        if (result.errors && result.errors.length) {
            setError(text + '\n' + result.errors.map(function (item) {
                return '• ' + item.name + '：' + item.message
            }).join('\n'))
        }
    }

    $('run').addEventListener('click', run)
    $('close').addEventListener('click', function () { window.close() })
    $('selectAll').addEventListener('click', function () {
        boxes().forEach(function (box) { box.checked = false })
        syncConflicts('')
        boxes().forEach(function (box) {
            if (box.disabled) return
            box.checked = true
            syncConflicts('')
        })
        const skipped = boxes().filter(function (box) { return box.disabled }).length
        setError('')
        setNotice(skipped ? '已选全部可用项，' + skipped + ' 项因互斥或包含被跳过。' : '')
        updateCount()
    })
    $('clearAll').addEventListener('click', function () {
        boxes().forEach(function (box) { box.checked = false })
        syncConflicts('')
        setError('')
        setNotice('')
        updateCount()
    })
    document.querySelectorAll('[data-preset]').forEach(function (button) {
        button.addEventListener('click', function () {
            applyPreset(button.getAttribute('data-preset'))
        })
    })
    document.addEventListener('change', function (event) {
        if (!event.target || !event.target.matches('input[data-action]')) return
        setError('')
        if (event.target.checked) syncConflicts(actionOf(event.target))
        else {
            syncConflicts('')
            setNotice('')
        }
        updateCount()
    })
    document.addEventListener('keydown', function (event) {
        if (event.key !== 'Escape') return
        event.preventDefault()
        window.close()
    })

    updateCount()
})()
