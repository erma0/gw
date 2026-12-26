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

    function runExportTask(title, action, options) {
        if (typeof api.runTask === 'function') {
            return api.runTask(Object.assign({
                title: title,
                delay: 0,
                warmup: 800,
                cancelable: false,
                doneText: title + '完成'
            }, options || {}, { work: action }))
        }
        try {
            return action({ update: function () { }, isCancelled: function () { return false } })
        } catch (e) {
            api.showError(e, title + '失败')
            return null
        }
    }

    function nextFrame() {
        return new Promise(function (resolve) { setTimeout(resolve, 0) })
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

        return runExportTask('PDF 副本', async function (ctx) {
            const report = ctx && ctx.update ? ctx.update : function () { }
            report(0, 0, 'WPS 正在生成 PDF，暂时无法取消')
            await nextFrame()
            api.cleanupTempFiles(24 * 60 * 60 * 1000)
            const temp = tempPath('gw-export-', '.pdf')
            let exported = false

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
                throw new Error('未能生成 PDF 副本，请确认文档已保存且当前 WPS 版本支持导出 PDF。')
            }

            report(0, 0, '正在写入 PDF 副本…')
            const copied = copyFile(temp, output)
            remove(temp)
            if (!copied) {
                throw new Error('PDF 副本已生成，但写入目标目录失败：\n' + output)
            }

            return { summary: '已生成：' + output }
        }, { total: 0, text: 'WPS 正在生成 PDF，暂时无法取消' })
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
        const output = api.joinPath(doc.Path, api.getDocumentBaseName() + '-副本' + ext)
        if (exists(output) && !confirm('文件已存在，是否覆盖？\n' + output)) {
            return
        }

        api.cleanupTempFiles(24 * 60 * 60 * 1000)

        // WPS 的 SaveCopyAs 在部分版本会静默失败，改为直接取当前文档的二进制内容写副本。
        // SaveAsBinaryString 返回当前保存格式（docx/doc）的完整包，不改变当前文档路径。
        if (typeof doc.SaveAsBinaryString === 'function') {
            let data = ''
            try {
                data = doc.SaveAsBinaryString()
            } catch (e) {
                api.showError(e, 'DOC 副本生成失败')
                return
            }
            if (!data) {
                api.showError(new Error('未能读取当前文档内容，请确认文档已保存。'), 'DOC 副本生成失败')
                return
            }

            const fs = api.getApp().FileSystem
            let copied = false
            try {
                copied = typeof fs.writeAsBinaryString === 'function'
                    ? fs.writeAsBinaryString(output, data) !== false
                    : fs.WriteFile(output, data) !== false
            } catch (e) {
                api.showError(e, 'DOC 副本生成失败')
                return
            }
            if (!copied) {
                api.showError(new Error('DOC 副本写入失败：\n' + output), 'DOC 副本生成失败')
                return
            }

            api.notify('已生成 DOC 格式副本：' + output)
            return
        }

        const temp = tempPath('gw-export-', ext)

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

        api.notify('已生成 DOC 格式副本：' + output)
    }

    function getPages() {
        const app = api.getApp()
        let win = null
        try { win = app.ActiveWindow } catch (e) { }
        if (!win) {
            try { win = api.getDocument().ActiveWindow } catch (e) { }
        }
        if (!win || !win.ActivePane || !win.ActivePane.Pages) {
            throw new Error('当前 WPS 版本不支持按页导出图片，请改用高清图片副本。')
        }
        return win.ActivePane.Pages
    }

    function saveNativePageCopies(base, dir) {
        const app = api.getApp()
        let pages
        try {
            pages = getPages()
        } catch (e) {
            console.warn('原生页面导出不可用，改用高清图片副本', e)
            return savePdfImageCopy(base, dir, 'png')
        }
        const total = pages.Count
        if (!total) {
            console.warn('原生页面集合为空，改用高清图片副本')
            return savePdfImageCopy(base, dir, 'png')
        }

        const first = api.joinPath(dir, base + '_1.png')
        if (exists(first) && !confirm('同名图片已存在，是否覆盖？\n' + first + ' …')) return

        return runExportTask('图片副本', async function (ctx) {
            const report = ctx && ctx.update ? ctx.update : function () { }
            let failed = 0
            for (let i = 1; i <= total; i++) {
                report(i, total, '正在导出第 ' + i + ' / ' + total + ' 页')
                try {
                    pages.Item(i).SaveAsPNG(api.joinPath(dir, base + '_' + i + '.png'))
                } catch (e) {
                    failed++
                    console.warn('导出第 ' + i + ' 页失败', e)
                }
                // 每 10 页让出一次事件循环，既能让进度窗重绘，也不明显拖慢导出
                if (i % 10 === 0) await nextFrame()
            }
            if (failed) {
                throw new Error('有 ' + failed + ' 页导出失败，请检查文档目录写入权限。')
            }
            return { summary: '已生成 ' + total + ' 张 PNG 图片：' + first + ' …' }
        }, { total: total, text: '正在准备导出图片…' })
    }

    function saveCurrentPageImage() {
        const doc = api.getDocument()
        if (!doc.Path) {
            alert('请先保存当前文档，再导出当前页图片')
            return
        }

        const page = Number(api.getSelection().Information(3)) || 1
        const base = api.getDocumentBaseName()
        const subDir = api.joinPath(doc.Path, base + '_图片')
        const dir = ensureDir(subDir) ? subDir : doc.Path
        const output = api.joinPath(dir, base + '_第' + page + '页.png')
        if (exists(output) && !confirm('文件已存在，是否覆盖？\n' + output)) return

        try {
            getPages().Item(page).SaveAsPNG(output)
            if (api.notifyQuick) api.notifyQuick('已导出第 ' + page + ' 页：' + output)
            else api.notify('已导出第 ' + page + ' 页：' + output)
            return
        } catch (e) {
            console.warn('原生当前页导出失败，改用当前页 PDF 导出', e)
        }

        const temp = tempPath('gw-image-', '.pdf')
        let exported = false
        try {
            doc.ExportAsFixedFormat(temp, api.ENUM.exportFormatPdf, false, 0, 2)
            exported = exists(temp)
        } catch (e) {
            console.warn('当前页 PDF 导出失败', e)
        }

        if (exported) {
            try {
                api.showDialog('/ui/image-export.html?pdf=' + encodeURIComponent(temp) +
                    '&out=' + encodeURIComponent(output) + '&page=' + page + '&format=png',
                    '当前页图片', 420, 260)
                return
            } catch (e) {
                console.warn('打开当前页图片窗口失败', e)
            }
        }

        remove(temp)
        api.showError(new Error('当前页图片导出失败，请确认文档已保存且当前 WPS 版本支持。'), '当前页图片导出失败')
    }

    function savePdfImageCopy(base, dir, ext) {
        const doc = api.getDocument()
        const firstImage = api.joinPath(dir, base + '_1.' + ext)

        if (exists(firstImage) && !confirm('同名图片已存在，是否覆盖？\n' + firstImage + ' …')) {
            return
        }

        return runExportTask('图片副本', async function (ctx) {
            const report = ctx && ctx.update ? ctx.update : function () { }
            report(0, 0, 'WPS 正在生成临时 PDF，暂时无法取消')
            await nextFrame()
            api.cleanupTempFiles(24 * 60 * 60 * 1000)
            const temp = tempPath('gw-image-', '.pdf')
            let exported = false
            try {
                doc.ExportAsFixedFormat(temp, api.ENUM.exportFormatPdf, false)
                exported = exists(temp)
            } catch (e) {
                console.warn('导出临时 PDF 失败', e)
            }

            if (!exported) {
                remove(temp)
                throw new Error('未能生成临时 PDF，请确认当前 WPS 版本支持导出 PDF。')
            }

            try {
                api.showDialog('/ui/image-export.html?pdf=' + encodeURIComponent(temp) +
                    '&dir=' + encodeURIComponent(dir) + '&base=' + encodeURIComponent(base) + '&format=' + ext,
                    '图片副本', 420, 260)
            } catch (e) {
                remove(temp)
                throw e
            }
            return { summary: 'PDF 已生成，正在转换为 ' + ext.toUpperCase() + ' 图片' }
        }, { total: 0, text: 'WPS 正在生成临时 PDF，暂时无法取消' })
    }

    function ensureDir(dir) {
        const fs = api.getApp().FileSystem
        try {
            if (typeof fs.Exists === 'function' && fs.Exists(dir)) return true
        } catch (e) { }
        const names = ['CreateFolder', 'CreateDirectory', 'Mkdir']
        for (let i = 0; i < names.length; i++) {
            const fn = fs[names[i]]
            if (typeof fn !== 'function') continue
            try {
                fn.call(fs, dir)
                return true
            } catch (e) { }
        }
        return false
    }

    function saveImageCopy() {
        const doc = api.getDocument()
        if (!doc.Path) {
            alert('请先保存当前文档，再生成图片副本')
            return
        }

        const base = api.getDocumentBaseName()
        const subDir = api.joinPath(doc.Path, base + '_图片')
        const dir = ensureDir(subDir) ? subDir : doc.Path
        const general = global.GwSettings.get().general
        const scale = Number(general.imageScale)
        const format = general.imageFormat === 'jpg' ? 'jpg' : 'png'
        if (scale === 0 && format === 'png') {
            return saveNativePageCopies(base, dir)
        }

        return savePdfImageCopy(base, dir, format)
    }

    // 批量导出：逐个打开 Word 文件并在原目录生成同名 PDF，不改变当前文档
    function batchDocKey(path) {
        if (global.GwPlatform && typeof global.GwPlatform.normalizePath === 'function') {
            return global.GwPlatform.normalizePath(path)
        }
        return String(path || '').replace(/\//g, '\\').toLowerCase()
    }

    // 已经打开的文档不重复打开，也不能在导出后把它关掉
    function findOpenDocument(app, path) {
        const key = batchDocKey(path)
        try {
            const docs = app.Documents
            for (let i = 1; i <= docs.Count; i++) {
                const item = docs.Item(i)
                let full = ''
                try { full = item.FullName || '' } catch (e) { full = '' }
                if (full && batchDocKey(full) === key) return item
            }
        } catch (e) { }
        return null
    }

    function batchExportPdf() {
        const picker = global.GwInsert && typeof global.GwInsert.pickFiles === 'function'
            ? global.GwInsert.pickFiles : null
        if (!picker) {
            api.showError(new Error('文件选择不可用'), '批量导出 PDF')
            return
        }
        const files = picker('选择要导出 PDF 的 Word 文件', 'Word 文件', '*.docx;*.doc', { preserveOrder: true })
        if (!files || !files.length) return
        const app = api.getApp()
        const jobs = []
        files.forEach(function (file) {
            const target = String(file).replace(/\.[^.\\/]+$/, '') + '.pdf'
            jobs.push({ source: String(file), target: target, skipped: false })
        })
        const existing = jobs.filter(function (job) { return exists(job.target) })
        if (existing.length && !confirm('有 ' + existing.length + ' 个同名 PDF 已存在，是否覆盖？')) {
            jobs.forEach(function (job) { if (exists(job.target)) job.skipped = true })
        }
        return runExportTask('批量导出 PDF', async function (ctx) {
            const report = ctx && ctx.update ? ctx.update : function () { }
            const failed = []
            let done = 0
            for (let i = 0; i < jobs.length; i++) {
                const job = jobs[i]
                report(i, jobs.length, '正在导出 ' + (i + 1) + ' / ' + jobs.length)
                if (job.skipped) continue
                let opened = null
                let owned = false
                try {
                    opened = findOpenDocument(app, job.source)
                    if (!opened) {
                        opened = app.Documents.Open(job.source, false, true)
                        owned = true
                    }
                    if (!opened) throw new Error('无法打开文件')
                    opened.ExportAsFixedFormat(job.target, api.ENUM.exportFormatPdf, false)
                    if (!exists(job.target)) throw new Error('未能生成 PDF')
                    done++
                } catch (e) {
                    failed.push({ file: job.source, message: (e && e.message) || String(e) })
                } finally {
                    try { if (owned && opened && typeof opened.Close === 'function') opened.Close(0) } catch (e) { }
                }
                await nextFrame()
            }
            if (failed.length) {
                const first = failed[0]
                throw new Error('已导出 ' + done + ' 个，失败 ' + failed.length + ' 个：' +
                    first.file + '（' + first.message + '）')
            }
            return { summary: '已导出 ' + done + ' 个 PDF' }
        }, { total: jobs.length, text: '正在准备批量导出…' })
    }

    global.GwExport = {
        savePdfCopy: savePdfCopy,
        saveDocCopy: saveDocCopy,
        saveImageCopy: saveImageCopy,
        saveCurrentPageImage: saveCurrentPageImage,
        batchExportPdf: batchExportPdf
    }
})(window)
