(function () {
    const $ = function (id) { return document.getElementById(id) }
    let editingId = ''
    let draftName = ''
    let message = ''

    function escapeHtml(value) {
        return String(value == null ? '' : value)
            .replace(/&/g, '&amp;')
            .replace(/"/g, '&quot;')
            .replace(/</g, '&lt;')
    }

    function templateName(id) {
        const found = GwSettings.getTemplates().find(function (item) { return item.id === id })
        return found ? found.name : ''
    }

    function render() {
        const templates = GwSettings.getTemplates()
        const activeId = GwSettings.getActiveTemplateId()
        const single = templates.length <= 1

        $('templateList').innerHTML = templates.map(function (item) {
            const classes = ['tpl-item']
            if (item.id === activeId) classes.push('active')
            let inner = ''
            if (item.id === editingId) {
                inner = '<input class="tpl-rename" type="text" maxlength="20" value="' +
                    escapeHtml(draftName) + '" aria-label="模板名称">' +
                    '<div class="tpl-actions">' +
                    '<button class="ghost small" data-act="confirm">确定</button>' +
                    '<button class="ghost small" data-act="cancel">取消</button>' +
                    '</div>'
            } else {
                inner = '<span class="tpl-name">' + escapeHtml(item.name) + '</span>' +
                    (item.id === activeId ? '<span class="tpl-badge">当前</span>' : '') +
                    '<div class="tpl-actions">' +
                    (item.id === activeId ? '' : '<button class="ghost small" data-act="use">切换</button>') +
                    '<button class="ghost small" data-act="rename">重命名</button>' +
                    (single ? '' : '<button class="danger small" data-act="delete">删除</button>') +
                    '</div>'
            }
            return '<div class="' + classes.join(' ') + '" data-id="' + escapeHtml(item.id) + '">' + inner + '</div>'
        }).join('')

        $('status').textContent = message
        if (!editingId) return
        const input = $('templateList').querySelector('.tpl-rename')
        if (input) {
            input.focus()
            input.select()
        }
    }

    function useTemplate(id) {
        editingId = ''
        draftName = ''
        message = GwSettings.switchTemplate(id)
            ? '已切换到「' + templateName(id) + '」'
            : '切换失败'
        render()
    }

    function renameTemplate(id) {
        const row = $('templateList').querySelector('.tpl-item[data-id="' + id + '"]')
        const input = row ? row.querySelector('.tpl-rename') : null
        if (!input) return
        draftName = input.value
        if (!draftName.trim()) {
            message = '模板名称不能为空'
            render()
            return
        }
        if (!GwSettings.renameTemplate(id, draftName)) {
            message = '模板名称已存在，请换一个'
            render()
            return
        }
        editingId = ''
        draftName = ''
        message = '已重命名为「' + templateName(id) + '」'
        render()
    }

    function deleteTemplate(id) {
        const name = templateName(id)
        if (!confirm('删除模板「' + name + '」？\n该模板的页面设置、字体和排版规则会一并删除。')) return
        if (!GwSettings.removeTemplate(id)) {
            message = '至少要保留一套模板'
            render()
            return
        }
        editingId = ''
        message = '已删除「' + name + '」，当前模板：' + GwSettings.getActiveTemplateName()
        render()
    }

    function addTemplate() {
        const created = GwSettings.createTemplate('新模板')
        if (!created) {
            message = '新建失败'
            render()
            return
        }
        editingId = created.id
        draftName = created.name
        message = '已新建并切换到「' + created.name + '」，改名后用页面设置、字体设置或排版规则调整'
        render()
    }

    $('templateList').addEventListener('click', function (event) {
        const button = event.target.closest('button')
        if (!button) return
        const row = button.closest('.tpl-item')
        if (!row) return
        const id = row.getAttribute('data-id')
        const act = button.getAttribute('data-act')
        if (act === 'use') useTemplate(id)
        else if (act === 'rename') {
            editingId = id
            draftName = templateName(id)
            message = ''
            render()
        } else if (act === 'cancel') {
            editingId = ''
            draftName = ''
            message = ''
            render()
        } else if (act === 'confirm') renameTemplate(id)
        else if (act === 'delete') deleteTemplate(id)
    })

    $('templateList').addEventListener('keydown', function (event) {
        if (event.key !== 'Enter') return
        const row = event.target.closest('.tpl-item')
        if (!row) return
        event.preventDefault()
        renameTemplate(row.getAttribute('data-id'))
    })

    $('create').addEventListener('click', addTemplate)
    $('close').addEventListener('click', function () { window.close() })
    if (window.GwDialog) window.GwDialog.bind({ cancel: function () { window.close() } })

    render()
})(window)
