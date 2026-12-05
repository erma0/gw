(function (global) {
    const api = global.GwApi

    function exists(path) {
        try {
            return !!api.getApp().FileSystem.Exists(path)
        } catch (e) {
            return false
        }
    }

    function remove(path) {
        try { api.getApp().FileSystem.Remove(path) } catch (e) { }
    }

    function copyFile(source, target) {
        const fs = api.getApp().FileSystem
        if (typeof fs.copyFileSync === 'function') {
            try {
                if (fs.copyFileSync(source, target) !== false) return true
            } catch (e) {
                console.warn('复制文件失败，尝试逐字节写入', e)
            }
        }
        try {
            const data = typeof fs.readAsBinaryString === 'function'
                ? fs.readAsBinaryString(source)
                : fs.ReadFile(source)
            const written = typeof fs.writeAsBinaryString === 'function'
                ? fs.writeAsBinaryString(target, data)
                : fs.WriteFile(target, data)
            return written !== false
        } catch (e) {
            console.warn('复制文件失败', e)
            return false
        }
    }

    function tempPath(prefix, ext) {
        const fs = api.getApp().FileSystem
        let dir = ''
        try { dir = fs.tmpdir() } catch (e) { }
        if (!dir) {
            try { dir = api.getDocument().Path } catch (e) { }
        }
        return api.joinPath(dir, prefix + Date.now() + '-' +
            Math.random().toString(36).slice(2, 8) + ext)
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

        api.cleanupTempFiles(24 * 60 * 60 * 1000)
        const temp = tempPath('gw-export-', '.pdf')
        let exported = false

        app.StatusBar = '正在生成 PDF 格式副本...'
        try {
            doc.ExportAsFixedFormat(temp, api.ENUM.exportFormatPdf, false)
            exported = exists(temp)
        } catch (e) {
            console.warn('导出 PDF 失败，尝试保存副本', e)
        }

        if (!exported) {
            remove(temp)
            try {
                doc.SaveCopyAs(temp, api.ENUM.exportFormatPdf)
                exported = exists(temp)
            } catch (e) {
                console.warn('保存 PDF 副本失败', e)
            }
        }

        if (!exported) {
            remove(temp)
            api.showError(new Error('未能生成 PDF 副本，请确认文档已保存且当前 WPS 版本支持导出 PDF。'), 'PDF 副本生成失败')
            return
        }

        const copied = copyFile(temp, output)
        remove(temp)
        if (!copied) {
            api.showError(new Error('PDF 副本已生成，但写入目标目录失败：\n' + output), 'PDF 副本生成失败')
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
        const ext = docx ? '.docx' : '.doc'
        const output = api.joinPath(doc.Path, api.getDocumentBaseName() + ext)
        if (exists(output) && !confirm('文件已存在，是否覆盖？\n' + output)) {
            return
        }

        api.cleanupTempFiles(24 * 60 * 60 * 1000)
        const temp = tempPath('gw-export-', ext)
        app.StatusBar = '正在生成 DOC 格式副本...'

        try {
            doc.SaveCopyAs(temp, docx ? api.ENUM.formatDocumentDefault : api.ENUM.formatDocument)
        } catch (e) {
            remove(temp)
            api.showError(e, 'DOC 副本生成失败')
            return
        }

        if (!exists(temp)) {
            api.showError(new Error('未能生成 DOC 副本，请确认文档所在目录可写。'), 'DOC 副本生成失败')
            return
        }

        const copied = copyFile(temp, output)
        remove(temp)
        if (!copied) {
            api.showError(new Error('DOC 副本已生成，但写入目标目录失败：\n' + output), 'DOC 副本生成失败')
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
        const firstImage = api.joinPath(dir, base + '_1.' + ext)

        if (exists(firstImage) && !confirm('同名图片已存在，是否覆盖？\n' + firstImage + ' …')) {
            return
        }
        if (!confirm('将在文档所在目录生成 ' + pages + ' 张 ' + ext.toUpperCase() + ' 图片：\n' +
            firstImage + ' …\n\n继续？')) {
            return
        }

        api.cleanupTempFiles(24 * 60 * 60 * 1000)
        const fs = app.FileSystem
        const temp = tempPath('gw-image-', '.pdf')
        let exported = false
        app.StatusBar = '正在生成临时 PDF...'
        try {
            doc.ExportAsFixedFormat(temp, api.ENUM.exportFormatPdf, false)
            exported = exists(temp)
        } catch (e) {
            console.warn('导出临时 PDF 失败', e)
        }

        if (!exported) {
            remove(temp)
            api.showError(new Error('未能生成临时 PDF，请确认当前 WPS 版本支持导出 PDF。'), '图片副本生成失败')
            return
        }

        try {
            api.showDialog('/ui/image-export.html?pdf=' + encodeURIComponent(temp) +
                '&dir=' + encodeURIComponent(dir) + '&base=' + encodeURIComponent(base) + '&format=' + ext,
                '图片副本', 420, 260)
        } catch (e) {
            remove(temp)
            api.showError(e, '图片副本生成失败')
        }
    }

    global.GwExport = {
        savePdfCopy: savePdfCopy,
        saveDocCopy: saveDocCopy,
        saveImageCopy: saveImageCopy
    }
})(window)
