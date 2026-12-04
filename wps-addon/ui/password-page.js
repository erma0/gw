(function () {
    const mode = new URLSearchParams(location.search).get('mode') || ''
    const info = GwSecurity.getDialogInfo(mode)
    const password = document.getElementById('password')
    const confirmInput = document.getElementById('confirm')
    const confirmRow = document.getElementById('confirmRow')
    const error = document.getElementById('error')

    if (!info) {
        document.getElementById('hint').textContent = '未知操作：' + mode
        document.getElementById('ok').disabled = true
        return
    }

    document.getElementById('hint').textContent = info.hint
    confirmRow.hidden = !info.confirm
    password.focus()

    function submit() {
        error.textContent = ''
        if (info.confirm && password.value !== confirmInput.value) {
            error.textContent = '两次输入的密码不一致'
            return
        }
        try {
            GwSecurity.apply(mode, password.value)
            window.close()
        } catch (e) {
            error.textContent = e && e.message ? e.message : String(e)
        }
    }

    document.getElementById('showPassword').addEventListener('change', function (event) {
        const type = event.target.checked ? 'text' : 'password'
        password.type = type
        confirmInput.type = type
    })
    document.getElementById('ok').addEventListener('click', submit)
    document.getElementById('cancel').addEventListener('click', function () { window.close() })
    ;[password, confirmInput].forEach(function (input) {
        input.addEventListener('keydown', function (event) {
            if (event.key === 'Enter') submit()
        })
    })
})(window)
