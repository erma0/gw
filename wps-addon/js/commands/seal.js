(function (global) {
    const api = global.GwApi

    function pickPicture() {
        try {
            const dialog = api.getApp().FileDialog(3)
            dialog.Title = '选择公章图片'
            dialog.Filters.Clear()
            dialog.Filters.Add('图片文件', '*.png;*.gif;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff')
            dialog.Filters.Add('所有文件', '*.*')
            if (dialog.Show() === 0) return ''
            const items = dialog.SelectedItems
            return items.Count > 0 ? items.Item(1) : ''
        } catch (e) {
            console.warn('打开文件对话框失败，改用路径输入', e)
            try {
                return prompt('请输入公章图片的完整路径：', '') || ''
            } catch (e2) {
                alert('当前环境无法选择图片，请使用 WPS 的文件对话框重试')
                return ''
            }
        }
    }

    function positionShape(shape, pageSetup, options) {
        const app = api.getApp()
        const size = app.CentimetersToPoints(Number(options.size) || 4.2)
        const offsetX = app.CentimetersToPoints(Number(options.offsetX) || 0)
        const offsetY = app.CentimetersToPoints(Number(options.offsetY) || 0)

        shape.LockAspectRatio = -1
        shape.Width = size
        shape.WrapFormat.Type = options.behindText === false ? 3 : 5

        shape.RelativeHorizontalPosition = 1
        shape.RelativeVerticalPosition = 1

        if (options.position === 'center') {
            shape.Left = (pageSetup.PageWidth - shape.Width) / 2 + offsetX
            shape.Top = (pageSetup.PageHeight - shape.Height) / 2 + offsetY
        } else {
            shape.Left = pageSetup.PageWidth - pageSetup.RightMargin - shape.Width + offsetX
            shape.Top = pageSetup.PageHeight - pageSetup.BottomMargin - shape.Height + offsetY
        }

        try { shape.ZOrder(options.behindText === false ? 4 : 5) } catch (e) { console.warn('调整公章层次失败', e) }
    }

    function insertSeal(options) {
        const app = api.getApp()
        const doc = api.getDocument()
        const path = String(options.path || '').trim()
        if (!path) throw new Error('请先选择公章图片')
        if (!app.FileSystem.Exists(path)) throw new Error('找不到公章图片：\n' + path)

        const link = options.mode === 'link'

        api.withBulk('插入公章', function () {
            if (options.everyPage) {
                const sections = doc.Sections
                for (let i = 1; i <= sections.Count; i++) {
                    const section = sections.Item(i)
                    const types = [1]
                    try {
                        if (section.PageSetup.DifferentFirstPageHeaderFooter) types.push(2)
                        if (section.PageSetup.OddAndEvenPagesHeaderFooter) types.push(3)
                    } catch (e) { }

                    for (let t = 0; t < types.length; t++) {
                        const header = section.Headers.Item(types[t])
                        if (i > 1) {
                            let linked = false
                            try { linked = header.LinkToPrevious } catch (e) { }
                            if (linked) continue
                        }

                        const shape = header.Shapes.AddPicture(path, link, !link)
                        positionShape(shape, section.PageSetup, options)
                    }
                }
                return
            }

            const inline = api.getSelection().Range.InlineShapes.AddPicture(path, link, !link)
            const shape = inline.ConvertToShape()

            if (options.position === 'cursor') {
                shape.LockAspectRatio = -1
                if (Number(options.size) > 0) {
                    shape.Width = app.CentimetersToPoints(Number(options.size))
                }
                shape.WrapFormat.Type = options.behindText === false ? 3 : 5
                try { shape.ZOrder(options.behindText === false ? 4 : 5) } catch (e) { }
                return
            }

            positionShape(shape, doc.PageSetup, options)
        })

        api.getApp().StatusBar = options.everyPage ? '已在各节页眉插入公章' : '公章已插入'
        return true
    }

    function openDialog() {
        api.showDialog('/ui/seal.html', '插入公章', 520, 500)
    }

    global.GwSeal = {
        pickPicture: pickPicture,
        insertSeal: insertSeal,
        openDialog: openDialog
    }
})(window)
