(function (global) {
    const api = global.GwApi
    const WD_ACTIVE_END_PAGE = 3
    const WD_STATISTIC_PAGES = 2
    const WD_GO_TO_PAGE = 1
    const WD_GO_TO_ABSOLUTE = 1
    const WD_WRAP_SQUARE = 0

    function selectCurrentPage() {
        const doc = api.getDocument()
        const selection = api.getSelection()
        const page = Number(selection.Information(WD_ACTIVE_END_PAGE)) || 1
        const total = doc.ComputeStatistics(WD_STATISTIC_PAGES) || 1

        const startRange = selection.GoTo(WD_GO_TO_PAGE, WD_GO_TO_ABSOLUTE, page)
        const start = startRange.Start
        let end = doc.Content.End

        if (page < total) {
            const next = selection.GoTo(WD_GO_TO_PAGE, WD_GO_TO_ABSOLUTE, page + 1)
            end = next.Start
        }

        doc.Range(start, end).Select()
        api.getApp().StatusBar = '已选中第 ' + page + ' 页'
    }

    function selectAllShapes() {
        const shapes = api.getDocument().Shapes
        if (!shapes.Count) {
            api.getApp().StatusBar = '文档中没有浮动图形'
            return
        }
        shapes.SelectAll()
        api.getApp().StatusBar = '已选中 ' + shapes.Count + ' 个浮动图形'
    }

    function imagesToFloating() {
        const doc = api.getDocument()
        const inlineShapes = doc.InlineShapes
        if (!inlineShapes.Count) {
            api.getApp().StatusBar = '文档中没有嵌入图片'
            return
        }
        if (!confirm('将把文档中的 ' + inlineShapes.Count + ' 张嵌入图片转为浮动图片，是否继续？')) return

        let count = 0
        let failed = 0
        api.withBulk('图片转浮动', function () {
            for (let i = inlineShapes.Count; i >= 1; i--) {
                try {
                    const shape = inlineShapes.Item(i).ConvertToShape()
                    try { shape.WrapFormat.Type = WD_WRAP_SQUARE } catch (e) { }
                    count++
                } catch (e) {
                    failed++
                    console.warn('图片转浮动失败', e)
                }
            }
        })
        api.getApp().StatusBar = failed
            ? '已转换 ' + count + ' 张，' + failed + ' 张失败'
            : '已转换 ' + count + ' 张图片为浮动图片'
    }

    function imagesToInline() {
        const shapes = api.getDocument().Shapes
        if (!shapes.Count) {
            api.getApp().StatusBar = '文档中没有浮动图形'
            return
        }
        if (!confirm('将把文档中的 ' + shapes.Count + ' 个浮动图形转为嵌入对象，是否继续？')) return
        let count = 0
        let failed = 0

        api.withBulk('图片转嵌入', function () {
            for (let i = shapes.Count; i >= 1; i--) {
                try {
                    shapes.Item(i).ConvertToInlineShape()
                    count++
                } catch (e) {
                    failed++
                    console.warn('图形转嵌入失败', e)
                }
            }
        })
        api.getApp().StatusBar = failed
            ? '已转换 ' + count + ' 个，' + failed + ' 个失败'
            : (count ? '已转换 ' + count + ' 个图形为嵌入对象' : '没有可转换的浮动图片')
    }

    function deleteShapes() {
        const shapes = api.getDocument().Shapes
        if (!shapes.Count) {
            api.getApp().StatusBar = '文档中没有浮动图形'
            return
        }
        if (!confirm('将删除文档中的 ' + shapes.Count + ' 个浮动图形（文本框、图片、线条等）。是否继续？')) return

        let failed = 0
        api.withBulk('删除浮动图形', function () {
            for (let i = shapes.Count; i >= 1; i--) {
                try { shapes.Item(i).Delete() } catch (e) {
                    failed++
                    console.warn('删除浮动图形失败', e)
                }
            }
        })
        api.getApp().StatusBar = failed
            ? '浮动图形已删除，' + failed + ' 个删除失败'
            : '浮动图形已删除'
    }

    function openPdfImport() {
        api.showDialog('/ui/pdf-import.html', '插入 PDF', 560, 460)
    }

    global.GwObjects = {
        selectCurrentPage: selectCurrentPage,
        selectAllShapes: selectAllShapes,
        imagesToFloating: imagesToFloating,
        imagesToInline: imagesToInline,
        deleteShapes: deleteShapes,
        openPdfImport: openPdfImport
    }
})(window)