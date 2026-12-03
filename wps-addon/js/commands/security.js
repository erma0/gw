(function (global) {
    const api = global.GwApi
    const PROTECT_READING = 3
    const NO_PROTECTION = -1

    function isProtected(doc) {
        return doc.ProtectionType !== NO_PROTECTION
    }

    function protectDocument() {
        const doc = api.getDocument()
        if (isProtected(doc)) {
            alert('文档已处于保护状态')
            return
        }

        const password = prompt('限制编辑后文档只能阅读。\n可留空不设置密码，输入密码则取消限制时需要验证：', '')
        if (password === null) return

        try {
            if (password) doc.Protect(PROTECT_READING, false, password)
            else doc.Protect(PROTECT_READING, false)
        } catch (e) {
            api.showError(e, '限制编辑失败')
            return
        }
        api.getApp().StatusBar = password ? '文档已限制编辑并设置密码' : '文档已限制编辑'
    }

    function unprotectDocument() {
        const doc = api.getDocument()
        if (!isProtected(doc)) {
            alert('文档未受保护')
            return
        }

        const password = prompt('请输入文档保护密码（未设置密码可直接确定）：', '')
        if (password === null) return

        try {
            doc.Unprotect(password)
        } catch (e) {
            api.showError(e, '取消保护失败')
            return
        }
        api.getApp().StatusBar = '已取消文档保护'
    }

    function setOpenPassword() {
        const doc = api.getDocument()
        if (!doc.Path) {
            alert('请先保存文档，再设置打开密码')
            return
        }

        const password = prompt('设置打开密码（留空表示清除）：', '')
        if (password === null) return
        if (password && password.length < 4) {
            alert('密码长度至少 4 位')
            return
        }

        try {
            doc.Password = password
        } catch (e) {
            api.showError(e, '设置打开密码失败')
            return
        }
        api.getApp().StatusBar = password ? '已设置打开密码，保存文档后生效' : '已清除打开密码，保存文档后生效'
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

    function setWritePassword() {
        const doc = api.getDocument()
        if (!doc.Path) {
            alert('请先保存文档，再设置修改密码')
            return
        }

        const password = prompt('设置修改密码（留空表示清除）：', '')
        if (password === null) return
        if (password && password.length < 4) {
            alert('密码长度至少 4 位')
            return
        }

        try {
            doc.WritePassword = password
        } catch (e) {
            api.showError(e, '设置修改密码失败')
            return
        }
        api.getApp().StatusBar = password ? '已设置修改密码，保存文档后生效' : '已清除修改密码，保存文档后生效'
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
        protectDocument: protectDocument,
        unprotectDocument: unprotectDocument,
        setOpenPassword: setOpenPassword,
        clearOpenPassword: clearOpenPassword,
        setWritePassword: setWritePassword,
        clearWritePassword: clearWritePassword
    }
})(window)
