(function () {
    const grid = document.getElementById('symbolGrid')

    const PAIRS = { '〔〕': true, '《》': true, '〈〉': true }
    const SYMBOLS = [
        '〔〕', '《》', '〈〉', '……', '——', '～', '·', '、',
        '①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧', '⑨', '⑩', '□', '★',
        '㎡', 'm³', '‰', '℃', '×', '÷', '＋', '－'
    ]

    function insert(symbol) {
        try {
            GwInsert.insertText(symbol)
            if (PAIRS[symbol]) {
                try {
                    GwApi.getSelection().MoveLeft(1, 1)
                } catch (e) {
                    console.warn('移动光标到括号内失败', e)
                }
            }
        } catch (e) {
            GwApi.showError(e, '插入符号失败')
        }
    }

    SYMBOLS.forEach(function (symbol) {
        const button = document.createElement('button')
        button.type = 'button'
        button.textContent = symbol
        button.title = PAIRS[symbol] ? '插入 ' + symbol : symbol
        button.addEventListener('click', function () { insert(symbol) })
        grid.appendChild(button)
    })

    document.getElementById('close').addEventListener('click', function () {
        window.close()
    })

    document.addEventListener('keydown', function (event) {
        if (event.key === 'Escape') window.close()
    })
})()
