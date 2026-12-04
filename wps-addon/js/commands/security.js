(function (global) {
    const api = global.GwApi
    const PROTECT_READING = 3
    const NO_PROTECTION = -1

    const DIALOGS = {
        protect: {
            title: '限制编辑',
            hint: '限制编辑后文档只能阅读。密码可留空，留空后取消限制时无需验证。',
            confirm: false
        },
        unprotect: {
            title: '取消限制',
            hint: '请输入文档保护密码；未设置密码可直接确定。',
            confirm: false
        },
        open: {
            title: '设置打开密码',
            hint: '设置打开文档所需密码，留空表示清除。密码至少 4 位。',
            confirm: true
        },
        write: {
            title: '设置修改密码',
            hint: '设置修改文档所需密码，留空表示清除。密码至少 4 位。',
            confirm: true
        }
    }

    function isProtected(doc) {
        return doc.ProtectionType !== NO_PROTECTION
    }

    function checkPath(mode) {
        const doc = api.getDocument()
        if (doc.Path) return doc
        throw new Error('请先保存文档，再设置' + (mode === 'open' ? '打开' : '修改') + '密码')
    }

    function apply(mode, password) {
        const doc = api.getDocument()
        const value = String(password == null ? '' : password)
        let message = ''

        if (mode === 'protect') {
            if (isProtected(doc)) throw new Error('文档已处于保护状态')
            if (value) doc.Protect(PROTECT_READING, false, value)
            else doc.Protect(PROTECT_READING, false)
            message = value ? '文档已限制编辑并设置密码' : '文档已限制编辑'
        } else if (mode === 'unprotect') {
            if (!isProtected(doc)) throw new Error('文档未受保护')
            doc.Unprotect(value)
            message = '已取消文档保护'
        } else if (mode === 'open' || mode === 'write') {
            checkPath(mode)
            if (value && value.length < 4) throw new Error('密码长度至少 4 位')
            if (mode === 'open') doc.Password = value
            else doc.WritePassword = value
            message = (value ? '已设置' : '已清除') + (mode === 'open' ? '打开' : '修改') + '密码，保存文档后生效'
        } else {
            throw new Error('未知操作：' + mode)
        }

        api.getApp().StatusBar = message
        return message
    }

    function openDialog(mode) {
        const info = DIALOGS[mode]
        if (!info) return
        const dpr = global.devicePixelRatio || 1
        api.getApp().ShowDialog(
            api.getUrlPath() + '/ui/password.html?mode=' + mode,
            info.title,
            Math.round(460 * dpr),
            Math.round((info.confirm ? 300 : 240) * dpr),
            true
        )
    }

    function getDialogInfo(mode) {
        return DIALOGS[mode] || null
    }

    function clearOpenPassword() {
        const doc = api.getDocument()
        if (!confirm('确定清除本文档的打开密码？\n保存文档后生效。')) return
        try {
            doc.Password = ''
        } catch (e) {
            api.showError(e, '清除打开密码失败')
            return
        }
        api.getApp().StatusBar = '已清除打开密码，保存文档后生效'
    }

    function clearWritePassword() {
        const doc = api.getDocument()
        if (!confirm('确定清除本文档的修改密码？\n保存文档后生效。')) return
        try {
            doc.WritePassword = ''
        } catch (e) {
            api.showError(e, '清除修改密码失败')
            return
        }
        api.getApp().StatusBar = '已清除修改密码，保存文档后生效'
    }

    global.GwSecurity = {
        apply: apply,
        openDialog: openDialog,
        getDialogInfo: getDialogInfo,
        clearOpenPassword: clearOpenPassword,
        clearWritePassword: clearWritePassword
    }
})(window)
