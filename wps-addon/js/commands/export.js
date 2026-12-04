(function (global) {
    const api = global.GwApi

    function exists(path) {
        try {
            return !!api.getApp().FileSystem.Exists(path)
        } catch (e) {
            return false
        }
    }

    function savePdfCopy() {
        const app = api.getApp()
        const doc = api.getDocument()

        if (!doc.Path) {
            alert('请先保存当前文档，再生成 PDF 副本')
            return
        }

        const output = api.joinPath(doc.Path, api.getDocumentBaseName() + '.pdf')
        if (exists(output) && !confirm('文件已存在，是否覆盖？\n' + output)) {
            return
        }

        app.StatusBar = '正在生成 PDF 格式副本...'
        try {
            doc.ExportAsFixedFormat(output, api.ENUM.exportFormatPdf, false)
        } catch (e) {
            console.warn('导出 PDF 失败，尝试保存副本', e)
        }

        if (!exists(output)) {
            try {
                doc.SaveCopyAs(output, api.ENUM.exportFormatPdf)
            } catch (e) {
                console.warn('保存 PDF 副本失败', e)
            }
        }

        if (!exists(output)) {
            api.showError(new Error('未能生成 PDF 副本，请确认文档已保存且当前 WPS 版本支持导出 PDF。'), 'PDF 副本生成失败')
            return
        }

        app.StatusBar = '已生成 PDF 格式副本：' + output
        if (confirm('已生成 PDF 格式副本：\n' + output + '\n\n是否立即打开？')) {
            api.openUrl(output)
        }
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
        if (exists(output) && !confirm('文件已存在，是否覆盖？\n' + output)) {
            return
        }

        app.StatusBar = '正在生成 DOC 格式副本...'
        doc.SaveCopyAs(output, docx ? 16 : 0)

        if (!exists(output)) {
            api.showError(new Error('未能生成 DOC 副本，请确认文档所在目录可写。'), 'DOC 副本生成失败')
            return
        }

        app.StatusBar = '已生成 DOC 格式副本：' + output
    }

    global.GwExport = {
        savePdfCopy: savePdfCopy,
        saveDocCopy: saveDocCopy
    }
})(window)
