(function (global) {
    const SIZES = [
        { name: '初号', pt: 42 },
        { name: '小初', pt: 36 },
        { name: '一号', pt: 26 },
        { name: '小一', pt: 24 },
        { name: '二号', pt: 22 },
        { name: '小二', pt: 18 },
        { name: '三号', pt: 16 },
        { name: '小三', pt: 15 },
        { name: '四号', pt: 14 },
        { name: '小四', pt: 12 },
        { name: '五号', pt: 10.5 },
        { name: '小五', pt: 9 },
        { name: '六号', pt: 7.5 },
        { name: '小六', pt: 6.5 },
        { name: '七号', pt: 5.5 },
        { name: '八号', pt: 5 }
    ]

    function options(selected) {
        const value = String(selected == null ? 16 : selected)
        const matched = SIZES.some(function (item) { return String(item.pt) === value })
        const list = SIZES.map(function (item) {
            return '<option value="' + item.pt + '"' +
                (String(item.pt) === value ? ' selected' : '') + '>' +
                item.name + '（' + item.pt + ' 磅）</option>'
        })
        if (!matched) {
            list.unshift('<option value="' + value + '" selected>自定义（' + value + ' 磅）</option>')
        }
        return list.join('')
    }

    function nameOf(pt) {
        const found = SIZES.find(function (item) { return item.pt === Number(pt) })
        return found ? found.name : ''
    }

    function ptOf(value) {
        const num = Number(value)
        return Number.isFinite(num) ? num : 16
    }

    global.GwFontSize = {
        SIZES: SIZES,
        options: options,
        nameOf: nameOf,
        ptOf: ptOf
    }
})(window)
