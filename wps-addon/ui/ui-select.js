(function (global) {
    'use strict'

    const controllers = new WeakMap()
    let openControl = null
    let openMenu = null
    let openCleanup = null
    let uid = 0

    const valueDescriptor = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value')
    const disabledDescriptor = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'disabled')

    function optionLabel(option) {
        const text = option ? (option.label || option.textContent || '') : ''
        return String(text).replace(/\s+/g, ' ').trim()
    }

    function positionMenu(control) {
        const menu = control.menu
        const rect = control.trigger.getBoundingClientRect()
        const viewportW = global.innerWidth || document.documentElement.clientWidth
        const viewportH = global.innerHeight || document.documentElement.clientHeight
        const gap = 4
        const edge = 8

        const maxWidth = Math.max(120, viewportW - edge * 2)
        menu.style.maxWidth = maxWidth + 'px'
        menu.style.minWidth = Math.max(120, Math.min(rect.width, maxWidth)) + 'px'
        const width = menu.getBoundingClientRect().width
        let left = rect.left
        if (left + width > viewportW - edge) left = viewportW - edge - width
        if (left < edge) left = edge
        menu.style.left = Math.round(left) + 'px'

        const spaceBelow = viewportH - rect.bottom - gap - edge
        const spaceAbove = rect.top - gap - edge
        const estimated = Math.min(264, menu.scrollHeight || 160)
        const openUp = spaceBelow < Math.min(estimated, 180) && spaceAbove > spaceBelow
        const maxHeight = Math.max(96, Math.min(264, openUp ? spaceAbove : spaceBelow))
        menu.style.maxHeight = Math.round(maxHeight) + 'px'
        if (openUp) {
            menu.style.top = 'auto'
            menu.style.bottom = Math.round(viewportH - rect.top + gap) + 'px'
        } else {
            menu.style.bottom = 'auto'
            menu.style.top = Math.round(rect.bottom + gap) + 'px'
        }
    }

    function highlightOption(control, index) {
        const items = Array.prototype.slice.call(control.menu.querySelectorAll('.ui-select-option'))
        if (!items.length) return
        let next = Math.max(0, Math.min(items.length - 1, index))
        if (items[next].disabled) {
            const step = next >= control.activeIndex ? 1 : -1
            let cursor = next
            while (cursor >= 0 && cursor < items.length && items[cursor].disabled) cursor += step
            if (cursor >= 0 && cursor < items.length) next = cursor
        }
        control.activeIndex = next
        items.forEach(function (item, i) {
            item.classList.toggle('active', i === next)
            if (i === next) {
                try { item.scrollIntoView({ block: 'nearest' }) } catch (e) { }
            }
        })
    }

    function closeMenu() {
        if (openCleanup) {
            try { openCleanup() } catch (e) { }
            openCleanup = null
        }
        if (openMenu && openMenu.parentNode) openMenu.parentNode.removeChild(openMenu)
        if (openControl) {
            openControl.trigger.classList.remove('open')
            openControl.trigger.setAttribute('aria-expanded', 'false')
        }
        openControl = null
        openMenu = null
    }

    function chooseOption(control, index) {
        const option = control.select.options[index]
        if (!option || option.disabled) return
        const nextValue = option.value
        const changed = control.select.value !== nextValue
        control.select.value = nextValue
        control.sync()
        closeMenu()
        try { control.trigger.focus() } catch (e) { }
        if (changed) {
            control.select.dispatchEvent(new Event('change', { bubbles: true }))
        }
    }

    function renderMenu(control) {
        const menu = control.menu
        menu.innerHTML = ''
        const options = Array.prototype.slice.call(control.select.options)
        control.activeIndex = Math.max(0, control.select.selectedIndex)
        options.forEach(function (option, index) {
            const item = document.createElement('div')
            item.className = 'ui-select-option'
            item.setAttribute('role', 'option')
            item.setAttribute('aria-selected', index === control.select.selectedIndex ? 'true' : 'false')
            if (index === control.select.selectedIndex) item.classList.add('selected')
            if (option.disabled) {
                item.classList.add('disabled')
                item.setAttribute('aria-disabled', 'true')
            }
            const text = document.createElement('span')
            text.className = 'ui-select-option-text'
            text.textContent = optionLabel(option)
            item.appendChild(text)
            if (index === control.select.selectedIndex) {
                const mark = document.createElement('span')
                mark.className = 'ui-select-check'
                mark.setAttribute('aria-hidden', 'true')
                item.appendChild(mark)
            }
            item.addEventListener('mouseenter', function () {
                if (!option.disabled) highlightOption(control, index)
            })
            item.addEventListener('mousedown', function (event) {
                event.preventDefault()
            })
            item.addEventListener('click', function (event) {
                event.preventDefault()
                event.stopPropagation()
                chooseOption(control, index)
            })
            menu.appendChild(item)
        })
        if (!options.length) {
            const empty = document.createElement('div')
            empty.className = 'ui-select-empty'
            empty.textContent = '暂无可选项'
            menu.appendChild(empty)
        }
    }

    function openFor(control) {
        if (!control || control.select.disabled) return
        control.sync()
        if (openControl === control) {
            closeMenu()
            return
        }
        closeMenu()
        const menu = control.menu
        menu.innerHTML = ''
        document.body.appendChild(menu)
        control.trigger.classList.add('open')
        control.trigger.setAttribute('aria-expanded', 'true')
        openControl = control
        openMenu = menu
        renderMenu(control)
        positionMenu(control)
        highlightOption(control, Math.max(0, control.select.selectedIndex))

        const onOutside = function (event) {
            if (menu.contains(event.target) || control.trigger.contains(event.target)) return
            closeMenu()
        }
        const onKey = function (event) {
            const key = event.key
            const items = Array.prototype.slice.call(menu.querySelectorAll('.ui-select-option'))
            if (key === 'Escape') {
                event.preventDefault()
                closeMenu()
                control.trigger.focus()
                return
            }
            if (key === 'Tab') {
                closeMenu()
                return
            }
            if (key === 'ArrowDown') {
                event.preventDefault()
                highlightOption(control, control.activeIndex + 1)
            } else if (key === 'ArrowUp') {
                event.preventDefault()
                highlightOption(control, control.activeIndex - 1)
            } else if (key === 'Home') {
                event.preventDefault()
                highlightOption(control, 0)
            } else if (key === 'End') {
                event.preventDefault()
                highlightOption(control, items.length - 1)
            } else if (key === 'Enter' || key === ' ') {
                event.preventDefault()
                if (items[control.activeIndex]) chooseOption(control, control.activeIndex)
            } else if (key && key.length === 1) {
                const needle = key.toLowerCase()
                let start = control.activeIndex + 1
                for (let i = 0; i < items.length; i++) {
                    const idx = (start + i) % items.length
                    if (!items[idx].disabled && items[idx].textContent.toLowerCase().indexOf(needle) === 0) {
                        highlightOption(control, idx)
                        break
                    }
                }
            }
        }
        const onScroll = function (event) {
            if (menu.contains(event.target)) return
            closeMenu()
        }
        const onResize = function () { closeMenu() }
        document.addEventListener('mousedown', onOutside, true)
        document.addEventListener('keydown', onKey, true)
        global.addEventListener('scroll', onScroll, true)
        global.addEventListener('resize', onResize)
        openCleanup = function () {
            document.removeEventListener('mousedown', onOutside, true)
            document.removeEventListener('keydown', onKey, true)
            global.removeEventListener('scroll', onScroll, true)
            global.removeEventListener('resize', onResize)
        }
    }

    function enhance(select) {
        if (!select || select.tagName !== 'SELECT' || controllers.has(select)) return null
        if (select.classList.contains('ui-select-native')) return null

        const trigger = document.createElement('button')
        trigger.type = 'button'
        trigger.className = 'ui-select'
        trigger.setAttribute('aria-haspopup', 'listbox')
        trigger.setAttribute('aria-expanded', 'false')
        const label = document.createElement('span')
        label.className = 'ui-select-label'
        const arrow = document.createElement('span')
        arrow.className = 'ui-select-arrow'
        arrow.setAttribute('aria-hidden', 'true')
        trigger.appendChild(label)
        trigger.appendChild(arrow)

        const menu = document.createElement('div')
        menu.className = 'ui-select-menu'
        menu.setAttribute('role', 'listbox')
        menu.id = 'ui-select-menu-' + (++uid)
        trigger.setAttribute('aria-controls', menu.id)

        select.classList.add('ui-select-native')
        select.setAttribute('tabindex', '-1')
        select.insertAdjacentElement('afterend', trigger)

        const control = {
            select,
            trigger,
            menu,
            label,
            activeIndex: Math.max(0, select.selectedIndex),
            sync: function () {
                const option = select.options[select.selectedIndex]
                label.textContent = optionLabel(option)
                trigger.title = select.title || ''
                trigger.disabled = !!select.disabled
                const hidden = !!select.hidden || select.classList.contains('hidden')
                trigger.hidden = hidden
                const labelled = select.getAttribute('aria-label')
                if (labelled) trigger.setAttribute('aria-label', labelled)
            }
        }
        controllers.set(select, control)

        if (valueDescriptor && valueDescriptor.get && valueDescriptor.set) {
            try {
                Object.defineProperty(select, 'value', {
                    configurable: true,
                    get: function () { return valueDescriptor.get.call(select) },
                    set: function (value) {
                        valueDescriptor.set.call(select, value)
                        control.sync()
                    }
                })
            } catch (e) { }
        }
        if (disabledDescriptor && disabledDescriptor.get && disabledDescriptor.set) {
            try {
                Object.defineProperty(select, 'disabled', {
                    configurable: true,
                    get: function () { return disabledDescriptor.get.call(select) },
                    set: function (value) {
                        disabledDescriptor.set.call(select, value)
                        control.sync()
                    }
                })
            } catch (e) { }
        }
        try { select.focus = function () { trigger.focus() } } catch (e) { }

        trigger.addEventListener('click', function (event) {
            event.preventDefault()
            event.stopPropagation()
            openFor(control)
        })
        trigger.addEventListener('keydown', function (event) {
            if (openControl === control) return
            if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
                event.preventDefault()
                openFor(control)
            }
        })
        select.addEventListener('change', function () { control.sync() })

        const observer = new MutationObserver(function () {
            control.sync()
            if (openControl !== control) return
            if (control.select.disabled) {
                closeMenu()
                return
            }
            renderMenu(control)
            positionMenu(control)
            highlightOption(control, Math.max(0, control.select.selectedIndex))
        })
        observer.observe(select, {
            childList: true,
            subtree: true,
            characterData: true,
            attributes: true,
            attributeFilter: ['disabled', 'hidden', 'class', 'title', 'aria-label']
        })

        control.sync()
        return control
    }

    function scan(root) {
        if (!root) return
        if (root.nodeType === 1 && root.matches && root.matches('select')) {
            enhance(root)
            return
        }
        if (!root.querySelectorAll) return
        const list = root.querySelectorAll('select')
        for (let i = 0; i < list.length; i++) enhance(list[i])
    }

    function start() {
        scan(document)
        const watcher = new MutationObserver(function (records) {
            records.forEach(function (record) {
                for (let i = 0; i < record.addedNodes.length; i++) {
                    scan(record.addedNodes[i])
                }
            })
        })
        watcher.observe(document.documentElement, { childList: true, subtree: true })
    }

    document.addEventListener('click', function (event) {
        const label = event.target && event.target.closest ? event.target.closest('label') : null
        if (!label || (event.target.closest && event.target.closest('.ui-select, .ui-select-menu'))) return
        let select = null
        if (label.htmlFor) {
            select = document.getElementById(label.htmlFor)
        } else {
            select = label.querySelector('select')
        }
        if (!select) return
        const control = controllers.get(select)
        if (!control) return
        event.preventDefault()
        openFor(control)
    })

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', start)
    } else {
        start()
    }

    global.GwSelect = {
        enhance: enhance,
        refresh: function (select) {
            const control = controllers.get(select)
            if (control) control.sync()
        },
        close: closeMenu
    }
})(window)