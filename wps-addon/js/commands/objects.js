(function (global) {
    const api = global.GwApi
    const WD_ACTIVE_END_PAGE = 3
    const WD_STATISTIC_PAGES = 2
    const WD_GO_TO_PAGE = 1
    const WD_GO_TO_ABSOLUTE = 1
    const WD_WRAP_SQUARE = 0

    function nextTick() {
        return new Promise(function (resolve) { setTimeout(resolve, 0) })
    }

    function runSyncTask(title, total, action) {
        const ctx = { update: function () { }, isCancelled: function () { return false } }
        if (typeof api.runTask !== 'function' || total < 20) return action(ctx)
        return api.runTask({
            title: title,
            total: total,
            delay: 0,
            cancelable: false,
            doneText: title + '完成',
            work: action
        })
    }

    function runBulkAsync(name, action) {
        if (typeof api.withBulkAsync === 'function') return api.withBulkAsync(name, action)
        return Promise.resolve(api.withBulk(name, action))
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
        return runSyncTask('图片转浮动', inlineShapes.Count, async function (ctx) {
            const update = ctx && ctx.update ? ctx.update : function () { }
            await runBulkAsync('图片转浮动', async function () {
                const total = inlineShapes.Count
                for (let i = total; i >= 1; i--) {
                    try {
                        const shape = inlineShapes.Item(i).ConvertToShape()
                        try { shape.WrapFormat.Type = WD_WRAP_SQUARE } catch (e) { }
                        count++
                    } catch (e) {
                        failed++
                        console.warn('图片转浮动失败', e)
                    }
                    const done = total - i + 1
                    if (done % 20 === 0 || (i === 1 && total >= 20)) {
                        update(done, total, '正在转换第 ' + done + ' / ' + total + ' 张')
                        await nextTick()
                    }
                }
                if (failed) api.notify('已转换 ' + count + ' 张，' + failed + ' 张失败')
            })
            return { summary: '转换 ' + count + ' 张' + (failed ? '，失败 ' + failed + ' 张' : '') }
        })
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

        return runSyncTask('图片转嵌入', shapes.Count, async function (ctx) {
            const update = ctx && ctx.update ? ctx.update : function () { }
            await runBulkAsync('图片转嵌入', async function () {
                const total = shapes.Count
                for (let i = total; i >= 1; i--) {
                    try {
                        shapes.Item(i).ConvertToInlineShape()
                        count++
                    } catch (e) {
                        failed++
                        console.warn('图形转嵌入失败', e)
                    }
                    const done = total - i + 1
                    if (done % 20 === 0 || (i === 1 && total >= 20)) {
                        update(done, total, '正在转换第 ' + done + ' / ' + total + ' 个')
                        await nextTick()
                    }
                }
                if (failed) {
                    api.notify('已转换 ' + count + ' 个，' + failed + ' 个失败')
                } else if (!count) {
                    api.notify('没有可转换的浮动图片')
                }
            })
            return { summary: '转换 ' + count + ' 个' + (failed ? '，失败 ' + failed + ' 个' : '') }
        })
    }

    function deleteShapes() {
        const shapes = api.getDocument().Shapes
        if (!shapes.Count) {
            api.notify('文档中没有浮动图形')
            return
        }
        if (!confirm('将删除文档中的 ' + shapes.Count + ' 个浮动图形（文本框、图片、线条等）。是否继续？')) return

        let failed = 0
        return runSyncTask('删除浮动图形', shapes.Count, async function (ctx) {
            const update = ctx && ctx.update ? ctx.update : function () { }
            await runBulkAsync('删除浮动图形', async function () {
                const total = shapes.Count
                for (let i = total; i >= 1; i--) {
                    try { shapes.Item(i).Delete() } catch (e) {
                        failed++
                        console.warn('删除浮动图形失败', e)
                    }
                    const done = total - i + 1
                    if (done % 20 === 0 || (i === 1 && total >= 20)) {
                        update(done, total, '正在删除第 ' + done + ' / ' + total + ' 个')
                        await nextTick()
                    }
                }
                if (failed) api.notify('浮动图形已删除，' + failed + ' 个删除失败')
            })
            return { summary: (failed ? failed + ' 个删除失败' : '已全部删除') }
        })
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

    // 有选区时只读取选区内的表格。倒序转换，避免转换后集合下标变化。
    function tablesToText() {
        const selection = api.getSelection()
        if (!selection) {
            api.notify('无法确定选区，请重新选择后再试')
            return
        }
        const selectionOnly = api.hasSelection(selection) || Number(selection.End) > Number(selection.Start)
        const scope = selectionOnly ? '选区' : '全文'
        const tables = []
        try {
            const source = selectionOnly ? selection.Tables : api.getDocument().Tables
            const count = Number(source.Count)
            for (let i = count; i >= 1; i--) tables.push(source.Item(i))
        } catch (e) {
            api.showError(e, '读取' + scope + '表格失败')
            return
        }
        if (!tables.length) {
            api.notify(scope + '中没有可转换的表格')
            return
        }
        if (!confirm('将把' + scope + '中的 ' + tables.length + ' 个表格整表转为文本，是否继续？')) return
        let converted = 0
        let failed = 0
        api.withBulk('表格转文本', function () {
            tables.forEach(function (table) {
                try {
                    if (typeof table.ConvertToText === 'function') {
                        table.ConvertToText('\t')
                        converted++
                    } else {
                        failed++
                    }
                } catch (e) {
                    failed++
                }
            })
        })
        if (failed) api.notify('已转换 ' + converted + ' 个表格，' + failed + ' 个转换失败')
    }

    global.GwObjects = {
        selectCurrentPage: selectCurrentPage,
        selectAllShapes: selectAllShapes,
        imagesToFloating: imagesToFloating,
        imagesToInline: imagesToInline,
        deleteShapes: deleteShapes,
        openPdfImport: openPdfImport,
        tablesToText: tablesToText
    }
})(window)
