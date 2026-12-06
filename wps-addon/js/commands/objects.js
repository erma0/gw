(function (global) {
    const api = global.GwApi
    const WD_ACTIVE_END_PAGE = 3
    const WD_STATISTIC_PAGES = 2
    const WD_GO_TO_PAGE = 1
    const WD_GO_TO_ABSOLUTE = 1
    const WD_WRAP_SQUARE = 0

    function runSyncTask(title, total, action) {
        if (typeof api.runTask !== 'function' || total < 20) return action()
        return api.runTask({
            title: title,
            total: total,
            delay: 0,
            cancelable: false,
            doneText: title + '完成',
            work: action
        })
    }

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
    }

    function selectAllShapes() {
        const shapes = api.getDocument().Shapes
        if (!shapes.Count) {
            api.notify('文档中没有浮动图形')
            return
        }
        shapes.SelectAll()
    }

    function imagesToFloating() {
        const doc = api.getDocument()
        const inlineShapes = doc.InlineShapes
        if (!inlineShapes.Count) {
            api.notify('文档中没有嵌入图片')
            return
        }
        if (!confirm('将把文档中的 ' + inlineShapes.Count + ' 张嵌入图片转为浮动图片，是否继续？')) return

        let count = 0
        let failed = 0
        runSyncTask('图片转浮动', inlineShapes.Count, function () {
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
            return { summary: '转换 ' + count + ' 张' + (failed ? '，失败 ' + failed + ' 张' : '') }
        })
        if (failed) {
            api.notify('已转换 ' + count + ' 张，' + failed + ' 张失败')
        }
    }

    function imagesToInline() {
        const shapes = api.getDocument().Shapes
        if (!shapes.Count) {
            api.notify('文档中没有浮动图形')
            return
        }
        if (!confirm('将把文档中的 ' + shapes.Count + ' 个浮动图形转为嵌入对象，是否继续？')) return
        let count = 0
        let failed = 0

        runSyncTask('图片转嵌入', shapes.Count, function () {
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
            return { summary: '转换 ' + count + ' 个' + (failed ? '，失败 ' + failed + ' 个' : '') }
        })
        if (failed) {
            api.notify('已转换 ' + count + ' 个，' + failed + ' 个失败')
        } else if (!count) {
            api.notify('没有可转换的浮动图片')
        }
    }

    function deleteShapes() {
        const shapes = api.getDocument().Shapes
        if (!shapes.Count) {
            api.notify('文档中没有浮动图形')
            return
        }
        if (!confirm('将删除文档中的 ' + shapes.Count + ' 个浮动图形（文本框、图片、线条等）。是否继续？')) return

        let failed = 0
        runSyncTask('删除浮动图形', shapes.Count, function () {
            api.withBulk('删除浮动图形', function () {
                for (let i = shapes.Count; i >= 1; i--) {
                    try { shapes.Item(i).Delete() } catch (e) {
                        failed++
                        console.warn('删除浮动图形失败', e)
                    }
                }
            })
            return { summary: (failed ? failed + ' 个删除失败' : '已全部删除') }
        })
        if (failed) {
            api.notify('浮动图形已删除，' + failed + ' 个删除失败')
        }
    }

    function pickPdfFiles() {
        try {
            const dialog = api.getApp().FileDialog(3)
            dialog.Title = '选择 PDF 文件'
            dialog.AllowMultiSelect = true
            dialog.Filters.Clear()
            dialog.Filters.Add('PDF 文件', '*.pdf')
            if (dialog.Show() === 0) return []
            const items = dialog.SelectedItems
            const files = []
            for (let i = 1; i <= items.Count; i++) files.push(items.Item(i))
            files.sort(function (a, b) { return a.localeCompare(b, 'zh-CN') })
            return files
        } catch (e) {
            console.warn('打开文件对话框失败', e)
            const path = prompt('请输入 PDF 文件的完整路径：', '') || ''
            return path ? [path] : []
        }
    }

    function openPdfImport() {
        const files = pickPdfFiles()
        if (!files.length) return
        api.showDialog('/ui/pdf-import.html?files=' +
            encodeURIComponent(JSON.stringify(files)), '插入 PDF', 420, 190)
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