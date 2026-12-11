(function () {
    const FONT_INPUTS = ['oldFont', 'newFont', 'numberFont', 'letterFont']
    let fonts = []

    function $(id) {
        return document.getElementById(id)
    }

    function showError(message) {
        $('error').textContent = message || ''
    }

    function escapeHtml(value) {
        return String(value == null ? '' : value)
            .replace(/&/g, '&amp;')
            .replace(/"/g, '&quot;')
            .replace(/</g, '&lt;')
    }

    function loadFontList() {
        fonts = GwApi.getInstalledFonts().slice()
    }

    function closeLists() {
        document.querySelectorAll('.combo-list.open').forEach(function (list) {
            list.classList.remove('open')
        })
    }

    function renderList(input, filtered) {
        const list = input.parentNode.querySelector('.combo-list')
        const keyword = filtered ? input.value.trim().toLowerCase() : ''
        const matched = fonts.filter(function (name) {
            return !keyword || name.toLowerCase().indexOf(keyword) >= 0
        })

        if (!matched.length) {
            list.innerHTML = '<div class="combo-empty">没有匹配的字体</div>'
            return
        }
        list.innerHTML = matched.map(function (name) {
            return '<div class="combo-option">' + escapeHtml(name) + '</div>'
        }).join('')
    }

    function openList(input) {
        if (input.disabled) return
        closeLists()
        renderList(input, false)
        input.parentNode.querySelector('.combo-list').classList.add('open')
    }

    function setupCombo(id) {
        const input = $(id)
        const combo = input.parentNode
        const toggle = combo.querySelector('.combo-toggle')
        const list = combo.querySelector('.combo-list')
        let activeIndex = -1

        function options() {
            return Array.prototype.slice.call(list.querySelectorAll('.combo-option'))
        }

        function setActive(index) {
            const items = options()
            items.forEach(function (item) { item.classList.remove('active') })
            if (index < 0 || index >= items.length) {
                activeIndex = -1
                return
            }
            activeIndex = index
            items[index].classList.add('active')
            items[index].scrollIntoView({ block: 'nearest' })
        }

        input.addEventListener('focus', function () {
            activeIndex = -1
            openList(input)
        })
        input.addEventListener('input', function () {
            activeIndex = -1
            renderList(input, true)
            list.classList.add('open')
        })
        input.addEventListener('keydown', function (e) {
            if (e.key === 'Escape') {
                closeLists()
                e.preventDefault()
                return
            }
            if (!list.classList.contains('open')) return
            if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
                e.preventDefault()
                const items = options()
                if (!items.length) return
                if (e.key === 'ArrowDown') {
                    setActive(activeIndex >= items.length - 1 ? 0 : activeIndex + 1)
                } else {
                    setActive(activeIndex <= 0 ? items.length - 1 : activeIndex - 1)
                }
                return
            }
            if (e.key === 'Enter') {
                const items = options()
                const option = items[activeIndex] || items[0]
                if (option) input.value = option.textContent
                closeLists()
                e.preventDefault()
            }
        })
        toggle.addEventListener('click', function (e) {
            e.preventDefault()
            if (list.classList.contains('open')) closeLists()
            else openList(input)
        })
        list.addEventListener('mousedown', function (e) {
            const option = e.target.closest('.combo-option')
            if (!option) return
            e.preventDefault()
            input.value = option.textContent
            closeLists()
        })
    }

    function fill() {
        const general = GwSettings.get().general
        $('numberFont').value = general.numberFont
        $('letterFont').value = general.latinFont
        syncDisabled()
    }

    function syncDisabled() {
        ;[
            ['oldFont', 'doChinese'],
            ['newFont', 'doChinese'],
            ['numberFont', 'doNumber'],
            ['letterFont', 'doLetter']
        ].forEach(function (item) {
            const input = $(item[0])
            const disabled = !$(item[1]).checked
            input.disabled = disabled
            input.parentNode.querySelector('.combo-toggle').disabled = disabled
            if (disabled) input.parentNode.querySelector('.combo-list').classList.remove('open')
        })
    }

    function apply() {
        const doChinese = $('doChinese').checked
        const doNumber = $('doNumber').checked
        const doLetter = $('doLetter').checked
        if (!doChinese && !doNumber && !doLetter) {
            showError('请至少勾选一项替换内容')
            return
        }

        const oldFont = $('oldFont').value.trim()
        const newFont = $('newFont').value.trim()
        const numberFont = $('numberFont').value.trim()
        const letterFont = $('letterFont').value.trim()

        if (doChinese && (!oldFont || !newFont)) {
            showError('请填写原字体和新字体')
            $(oldFont ? 'newFont' : 'oldFont').focus()
            return
        }
        if (doNumber && !numberFont) {
            showError('请填写数字字体')
            $('numberFont').focus()
            return
        }
        if (doLetter && !letterFont) {
            showError('请填写英文字母字体')
            $('letterFont').focus()
            return
        }

        showError('')
        try {
            const selectionOnly = GwApi.hasSelection(GwApi.getSelection())
            if (!selectionOnly &&
                !confirm('未选定范围，将对全文执行字体替换。\n继续执行？')) return

            GwApi.withBulk('字体替换', function () {
                if (doChinese) GwFormat.fontSwitch(oldFont, newFont, true)
                if (doNumber) GwFormat.replaceNumberFont(numberFont, true)
                if (doLetter) GwFormat.replaceLetterFont(letterFont, true)
            })

            const settings = GwSettings.get()
            if (doNumber) settings.general.numberFont = numberFont
            if (doLetter) settings.general.latinFont = letterFont
            GwSettings.save(settings)

            GwApi.notify('字体替换完成')
            window.close()
        } catch (e) {
            GwApi.showError(e, '替换字体失败')
        }
    }

    $('apply').addEventListener('click', apply)
    $('cancel').addEventListener('click', function () { window.close() })
    if (window.GwDialog) window.GwDialog.bind({ save: apply, cancel: function () { window.close() } })
    ;['doChinese', 'doNumber', 'doLetter'].forEach(function (id) {
        $(id).addEventListener('change', syncDisabled)
    })
    document.addEventListener('input', function () { showError('') })
    document.addEventListener('change', function () { showError('') })
    document.addEventListener('mousedown', function (e) {
        if (!e.target.closest('.combo')) closeLists()
    })

    FONT_INPUTS.forEach(setupCombo)
    loadFontList()
    fill()
})(window)
