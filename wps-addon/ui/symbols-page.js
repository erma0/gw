(function () {
    const grid = document.getElementById('symbolGrid')
    const status = document.getElementById('status')

    const PAIRS = { '〔〕': true, '《》': true, '〈〉': true }
    const GROUPS = [
        { name: '公文常用', items: ['〔〕', '《》', '〈〉', '……', '——', '～', '·', '、'] },
        { name: '序号与方框', items: ['①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧', '⑨', '⑩', '□', '★'] },
        { name: '单位与运算', items: ['㎡', 'm³', '‰', '℃', '×', '÷', '＋', '－'] }
    ]

    function insert(symbol) {
        try {
            GwInsert.insertText(symbol)
            if (PAIRS[symbol]) {
                try {
                    const selection = window.Application.Selection
                    selection.SetRange(selection.Start - 1, selection.Start - 1)
                } catch (e) {
                    console.warn('移动光标到括号内失败', e)
                }
            }
            status.textContent = '已插入 ' + symbol
        } catch (e) {
            GwApi.showError(e, '插入符号失败')
        }
    }

    function renderGroup(title, items) {
        const section = document.createElement('section')
        section.className = 'sym-group'

        const heading = document.createElement('h2')
        heading.textContent = title
        section.appendChild(heading)

        const groupGrid = document.createElement('div')
        groupGrid.className = 'symbol-grid'
        items.forEach(function (symbol) {
            const button = document.createElement('button')
            button.type = 'button'
            button.textContent = symbol
            button.title = PAIRS[symbol] ? '插入 ' + symbol + '（光标停在括号内）' : '插入 ' + symbol
            button.addEventListener('click', function () { insert(symbol) })
            groupGrid.appendChild(button)
        })
        section.appendChild(groupGrid)
        grid.appendChild(section)
    }

    const rendered = {}
    GROUPS.forEach(function (group) {
        group.items.forEach(function (symbol) { rendered[symbol] = true })
        renderGroup(group.name, group.items)
    })

    const rest = GwInsert.symbols.filter(function (symbol) { return !rendered[symbol] })
    if (rest.length) renderGroup('其他', rest)

    document.getElementById('close').addEventListener('click', function () {
        window.close()
    })

    document.addEventListener('keydown', function (event) {
        if (event.key === 'Escape') window.close()
    })
})()
