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

    function saveImageCopy(format) {
        const app = api.getApp()
        const doc = api.getDocument()
        if (!doc.Path) {
            alert('请先保存当前文档，再生成图片副本')
            return
        }

        const ext = format === 'jpg' ? 'jpg' : 'png'
        let pages = 1
        try { pages = doc.ComputeStatistics(2) } catch (e) { }
        const dir = doc.Path
        const base = api.getDocumentBaseName()
        if (!confirm('将在文档所在目录生成 ' + pages + ' 张 ' + ext.toUpperCase() + ' 图片：\n' +
            api.joinPath(dir, base + '_1.' + ext) + ' …\n\n继续？')) {
            return
        }

        const fs = app.FileSystem
        const temp = api.joinPath(fs.tmpdir(), 'gw-image-' + Date.now() + '.pdf')
        app.StatusBar = '正在生成临时 PDF...'
        try {
            doc.ExportAsFixedFormat(temp, api.ENUM.exportFormatPdf, false)
        } catch (e) {
            console.warn('导出临时 PDF 失败', e)
        }

        if (!exists(temp)) {
            api.showError(new Error('未能生成临时 PDF，请确认当前 WPS 版本支持导出 PDF。'), '图片副本生成失败')
            return
        }

        try {
            const dpr = global.devicePixelRatio || 1
            app.ShowDialog(
                api.getUrlPath() + '/ui/image-export.html?pdf=' + encodeURIComponent(temp) +
                    '&dir=' + encodeURIComponent(dir) + '&base=' + encodeURIComponent(base) + '&format=' + ext,
                '图片副本',
                Math.round(420 * dpr),
                Math.round(260 * dpr),
                true
            )
        } catch (e) {
            try { fs.Remove(temp) } catch (e2) { }
            api.showError(e, '图片副本生成失败')
        }
    }

    global.GwExport = {
        savePdfCopy: savePdfCopy,
        saveDocCopy: saveDocCopy,
        saveImageCopy: saveImageCopy
    }
})(window)
