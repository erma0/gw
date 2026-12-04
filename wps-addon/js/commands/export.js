(function (global) {
    const api = global.GwApi

    function savePdfCopy() {
        const app = api.getApp()
        const doc = api.getDocument()

        if (!doc.Path) {
            alert('请先保存当前文档，再生成 PDF 副本')
            return
        }

        const output = api.joinPath(doc.Path, api.getDocumentBaseName() + '.pdf')
        if (app.FileSystem.Exists(output) && !confirm('文件已存在，是否覆盖？\n' + output)) {
            return
        }

        app.StatusBar = '正在生成 PDF 格式副本...'
        doc.ExportAsFixedFormat(
            output,
            api.ENUM.exportFormatPdf,
            false,
            0,
            0,
            0,
            0,
            0,
            false,
            false,
            api.ENUM.exportCreateHeadingBookmarks
        )
        app.StatusBar = '已生成 PDF 格式副本：' + output
    }

    function saveDocCopy() {
        const app = api.getApp()
        const doc = api.getDocument()

        if (!doc.Path) {
            alert('请先保存当前文档，再生成 DOC 副本')
            return
        }

        const docx = /\.docx$/i.test(doc.Name)
        const output = api.joinPath(doc.Path, api.getDocumentBaseName() + (docx ? '.docx' : '.doc'))
        if (app.FileSystem.Exists(output) && !confirm('文件已存在，是否覆盖？\n' + output)) {
            return
        }

        app.StatusBar = '正在生成 DOC 格式副本...'
        doc.SaveCopyAs(output, docx ? 16 : 0)
        app.StatusBar = '已生成 DOC 格式副本：' + output
    }

    global.GwExport = {
        savePdfCopy: savePdfCopy,
        saveDocCopy: saveDocCopy
    }
})(window)
