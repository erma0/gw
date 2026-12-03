(function () {
    const grid = document.getElementById('symbolGrid')
    const status = document.getElementById('status')

    GwInsert.symbols.forEach(function (symbol) {
        const button = document.createElement('button')
        button.type = 'button'
        button.textContent = symbol
        button.title = '插入 ' + symbol
        button.addEventListener('click', function () {
            try {
                GwInsert.insertText(symbol)
                status.textContent = '已插入 ' + symbol
            } catch (e) {
                GwApi.showError(e, '插入符号失败')
            }
        })
        grid.appendChild(button)
    })

    document.getElementById('close').addEventListener('click', function () {
        window.close()
    })

    document.addEventListener('keydown', function (event) {
        if (event.key === 'Escape') window.close()
    })
})()
