(function (global) {
    const api = global.GwApi

    function insertDate() {
        api.withUndo('插入日期', function () {
            api.setFont(api.FONTS.body)
            const selection = api.getSelection()
            selection.InsertDateTime('YYYY年M月D日', false)
            selection.InsertParagraphAfter()
        })
    }

    function insertRedLine() {
        api.withUndo('插入红色间隔线', function () {
            const app = api.getApp()
            const border = api.getSelection().ParagraphFormat.Borders.Item(-3)
            app.ScreenUpdating = false
            try {
                border.LineStyle = api.ENUM.lineStyleSingle
                border.LineWidth = api.ENUM.lineWidth225pt
                border.Color = api.ENUM.colorRed
            } finally {
                app.ScreenUpdating = true
            }
        })
    }

    function insertFootTable(rows) {
        api.withUndo(rows > 1 ? '插入双行版记' : '插入单行版记', function () {
            const doc = api.getDocument()
            const table = doc.Tables.Add(api.getSelection().Range, rows, 1)

            table.Rows.RelativeVerticalPosition = 0
            table.Rows.VerticalPosition = -999997
            table.PreferredWidth = 443
            table.Rows.Height = 28.5
            table.Rows.Alignment = 0

            const top = table.Borders.Item(-1)
            top.LineStyle = api.ENUM.lineStyleSingle
            top.LineWidth = api.ENUM.lineWidth100pt

            const bottom = table.Borders.Item(-3)
            bottom.LineStyle = api.ENUM.lineStyleSingle
            bottom.LineWidth = api.ENUM.lineWidth100pt

            if (rows > 1) {
                const horizontal = table.Borders.Item(-5)
                horizontal.LineStyle = api.ENUM.lineStyleSingle
                horizontal.LineWidth = 6
            }

            table.Select()
            api.getSelection().Cells.VerticalAlignment = 1
            api.setFont(api.FONTS.foot)
        })
    }

    function insertSingleFootTable() {
        insertFootTable(1)
    }

    function insertDoubleFootTable() {
        insertFootTable(2)
    }

    global.GwInsert = {
        insertDate: insertDate,
        insertRedLine: insertRedLine,
        insertSingleFootTable: insertSingleFootTable,
        insertDoubleFootTable: insertDoubleFootTable
    }
})(window)
