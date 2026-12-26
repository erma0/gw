(function (global) {
    let fonts = null
    let active = null

    function fontNames(force) {
        try {
            if (global.GwApi && typeof global.GwApi.getInstalledFonts === 'function') {
                return global.GwApi.getInstalledFonts(force).slice()
            }
        } catch (e) {
            console.warn('读取字体列表失败', e)
        }
        return []
    }

    function refresh() {
        closeAll()
        fonts = fontNames(true)
        return fonts.length
    }

    function escapeHtml(value) {
        return String(value == null ? '' : value)
            .replace(/&/g, '&amp;')
            .replace(/"/g, '&quot;')
            .replace(/</g, '&lt;')
    }

    function ensureDom(input) {
        let combo = input.parentNode
        if (!combo || !combo.classList || !combo.classList.contains('combo')) {
            combo = document.createElement('div')
            combo.className = 'combo'
            input.parentNode.insertBefore(combo, input)
            combo.appendChild(input)
        }

        let toggle = combo.querySelector('.combo-toggle')
        if (!toggle) {
            toggle = document.createElement('button')
            toggle.type = 'button'
            toggle.className = 'combo-toggle'
            toggle.setAttribute('aria-label', '选择字体')
            toggle.innerHTML = '<span class="combo-toggle-arrow" aria-hidden="true"></span>'
            combo.appendChild(toggle)
        }

        let list = combo.querySelector('.combo-list')
        if (!list) {
            list = document.createElement('div')
            list.className = 'combo-list'
            combo.appendChild(list)
        }
        list.classList.add('floating')
        return { combo: combo, toggle: toggle, list: list }
    }

    function optionsOf(state) {
        return Array.prototype.slice.call(state.list.querySelectorAll('.combo-option'))
    }

    function render(state, filter) {
        const keyword = String(filter == null ? '' : filter).trim().toLowerCase()
        const names = fonts.filter(function (name) {
            return !keyword || name.toLowerCase().indexOf(keyword) >= 0
        })

        if (!names.length) {
            state.list.innerHTML = '<div class="combo-empty">' +
                (fonts.length ? '没有匹配的字体' : '未读取到字体') + '</div>'
            state.activeIndex = -1
            return
        }

        const current = state.input.value.trim()
        state.list.innerHTML = names.map(function (name) {
            const selected = name === current ? ' selected' : ''
            return '<div class="combo-option' + selected + '" data-name="' + escapeHtml(name) +
                '" title="' + escapeHtml(name) + '">' + escapeHtml(name) + '</div>'
        }).join('')
        state.activeIndex = -1

        const selected = state.list.querySelector('.combo-option.selected')
        if (selected) revealOption(state, selected)
    }

    function revealOption(state, option) {
        if (!option) return
        const top = option.offsetTop
        const bottom = top + option.offsetHeight
        if (top < state.list.scrollTop) state.list.scrollTop = top
        else if (bottom > state.list.scrollTop + state.list.clientHeight) {
            state.list.scrollTop = bottom - state.list.clientHeight
        }
    }

    function place(state) {
        const rect = state.combo.getBoundingClientRect()
        const gap = 4
        const width = Math.max(rect.width, 200)
        const viewportW = global.innerWidth || document.documentElement.clientWidth
        const viewportH = global.innerHeight || document.documentElement.clientHeight
        const left = Math.max(8, Math.min(rect.left, viewportW - width - 8))
        const below = viewportH - rect.bottom - gap - 8
        const above = rect.top - gap - 8
        const dropUp = below < 120 && above > below

        state.list.style.left = left + 'px'
        state.list.style.width = width + 'px'
        state.list.style.maxHeight = Math.max(80, Math.min(220, dropUp ? above : below)) + 'px'
        if (dropUp) {
            state.list.style.top = 'auto'
            state.list.style.bottom = (viewportH - rect.top + gap) + 'px'
        } else {
            state.list.style.bottom = 'auto'
            state.list.style.top = (rect.bottom + gap) + 'px'
        }
    }

    function close(state) {
        if (!state) return
        state.list.classList.remove('open')
        state.open = false
        state.activeIndex = -1
        if (active === state) active = null
    }

    function open(state, filter) {
        if (state.input.disabled) return
        if (active && active !== state) close(active)
        if (!state.open) fonts = fontNames()
        render(state, filter)
        state.open = true
        state.list.classList.add('open')
        place(state)
        active = state
    }

    function setActive(state, index) {
        const items = optionsOf(state)
        items.forEach(function (item) { item.classList.remove('active') })
        if (index < 0 || index >= items.length) {
            state.activeIndex = -1
            return
        }
        state.activeIndex = index
        items[index].classList.add('active')
        revealOption(state, items[index])
    }

    function choose(state, option) {
        if (!option) return
        state.input.value = option.getAttribute('data-name') || option.textContent
        close(state)
        state.skipOpen = true
        state.input.dispatchEvent(new Event('input', { bubbles: true }))
        state.input.dispatchEvent(new Event('change', { bubbles: true }))
    }

    function attach(input) {
        if (!input) return null
        if (input.__gwFontCombo) return input.__gwFontCombo

        input.setAttribute('autocomplete', 'off')
        const dom = ensureDom(input)
        const state = {
            input: input,
            combo: dom.combo,
            toggle: dom.toggle,
            list: dom.list,
            open: false,
            activeIndex: -1
        }
        input.__gwFontCombo = state
        state.toggle.disabled = !!input.disabled

        input.addEventListener('focus', function () {
            open(state)
        })
        input.addEventListener('click', function () {
            if (!state.open) open(state)
        })
        input.addEventListener('input', function () {
            if (state.skipOpen) {
                state.skipOpen = false
                return
            }
            open(state, input.value)
        })
        input.addEventListener('keydown', function (event) {
            if (event.key === 'Escape') {
                if (state.open) {
                    event.preventDefault()
                    close(state)
                }
                return
            }

            if (!state.open) {
                if (event.key === 'ArrowDown') {
                    event.preventDefault()
                    open(state)
                    setActive(state, 0)
                }
                return
            }

            if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
                event.preventDefault()
                const items = optionsOf(state)
                if (!items.length) return
                if (event.key === 'ArrowDown') {
                    setActive(state, state.activeIndex >= items.length - 1 ? 0 : state.activeIndex + 1)
                } else {
                    setActive(state, state.activeIndex <= 0 ? items.length - 1 : state.activeIndex - 1)
                }
                return
            }

            if (event.key === 'Enter') {
                const items = optionsOf(state)
                const option = state.activeIndex >= 0 ? items[state.activeIndex] : null
                if (option) {
                    event.preventDefault()
                    choose(state, option)
                } else {
                    close(state)
                }
                return
            }

            if (event.key === 'Tab') close(state)
        })

        state.toggle.addEventListener('mousedown', function (event) {
            event.preventDefault()
        })
        state.toggle.addEventListener('click', function (event) {
            event.preventDefault()
            if (state.open) {
                close(state)
                return
            }
            input.focus()
            open(state)
        })

        state.list.addEventListener('mousedown', function (event) {
            const option = event.target.closest ? event.target.closest('.combo-option') : null
            if (!option) return
            event.preventDefault()
            choose(state, option)
        })

        return state
    }

    function setDisabled(input, disabled) {
        if (!input) return
        input.disabled = !!disabled
        const state = input.__gwFontCombo
        if (!state) return
        state.toggle.disabled = !!disabled
        if (disabled) close(state)
    }

    function closeAll() {
        if (active) close(active)
    }

    document.addEventListener('mousedown', function (event) {
        if (!active) return
        if (active.combo.contains(event.target)) return
        close(active)
    }, true)

    document.addEventListener('scroll', function (event) {
        if (!active) return
        if (active.list.contains(event.target)) return
        const rect = active.combo.getBoundingClientRect()
        const viewportH = global.innerHeight || document.documentElement.clientHeight
        if (rect.bottom < 0 || rect.top > viewportH) {
            close(active)
            return
        }
        place(active)
    }, true)

    global.addEventListener('resize', closeAll)
    global.addEventListener('blur', closeAll)

    global.GwFontCombo = {
        refresh: refresh,
        attach: attach,
        setDisabled: setDisabled,
        closeAll: closeAll
    }
})(window)
