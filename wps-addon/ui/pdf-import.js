(function (global) {
    const api = global.GwApi
    let running = false
    let canceled = false

    function $(id) {
        return document.getElementById(id)
    }

    function pickPdf() {
        try {
            const dialog = api.getApp().FileDialog(3)
            dialog.Title = '选择 PDF 文件'
            dialog.Filters.Clear()
            dialog.Filters.Add('PDF 文件', '*.pdf')
            if (dialog.Show() === 0) return ''
            const items = dialog.SelectedItems
            return items.Count > 0 ? items.Item(1) : ''
        } catch (e) {
            console.warn('打开文件对话框失败', e)
            return prompt('请输入 PDF 文件的完整路径：', '') || ''
        }
    }

    function parsePageList(text, total) {
        const value = String(text || '').trim()
        if (!value) {
            const all = []
            for (let i = 1; i <= total; i++) all.push(i)
            return all
        }

        const pages = new Set()
        value.split(/[,，、]/).forEach(function (part) {
            const item = part.trim()
            if (!item) return
            const range = /^(\d+)\s*[-~至]\s*(\d+)$/.exec(item)
            if (range) {
                let from = Number(range[1])
                let to = Number(range[2])
                if (from > to) {
                    const swap = from
                    from = to
                    to = swap
                }
                for (let i = from; i <= to; i++) {
                    if (i >= 1 && i <= total) pages.add(i)
                }
            } else if (/^\d+$/.test(item)) {
                const page = Number(item)
                if (page >= 1 && page <= total) pages.add(page)
            }
        })
        return Array.from(pages).sort(function (a, b) { return a - b })
    }

    function readPdfBytes(path) {
        const fs = api.getApp().FileSystem
        if (typeof fs.ReadFileAsArrayBuffer === 'function') {
            try {
                const buffer = fs.ReadFileAsArrayBuffer(path)
                if (buffer) return new Uint8Array(buffer)
            } catch (e) {
                console.warn('读取 PDF 二进制失败，改用二进制字符串', e)
            }
        }
        const binary = fs.readAsBinaryString(path)
        const bytes = new Uint8Array(binary.length)
        for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i) & 0xff
        return bytes
    }

    function writeImage(dataUrl, pageNumber, format) {
        const fs = api.getApp().FileSystem
        const base64 = dataUrl.substring(dataUrl.indexOf(',') + 1)
        const binary = atob(base64)
        const ext = format === 'jpg' ? 'jpg' : 'png'
        const name = 'gw-pdf-' + Date.now() + '-' + pageNumber + '.' + ext
        const path = api.joinPath(fs.tmpdir(), name)
        if (typeof fs.writeAsBinaryString === 'function') {
            fs.writeAsBinaryString(path, binary)
        } else {
            fs.WriteFile(path, binary)
        }
        return path
    }

    function removeFile(path) {
        try { api.getApp().FileSystem.Remove(path) } catch (e) { }
    }

    function contentSize() {
        const selection = api.getSelection()
        let setup = null
        try { setup = selection.PageSetup } catch (e) { }
        if (!setup) setup = api.getDocument().PageSetup
        return {
            width: setup.PageWidth - setup.LeftMargin - setup.RightMargin,
            height: setup.PageHeight - setup.TopMargin - setup.BottomMargin
        }
    }

    function insertImage(path, limit) {
        const selection = api.getSelection()
        const inline = selection.Range.InlineShapes.AddPicture(path, false, true)
        try { inline.LockAspectRatio = -1 } catch (e) { }

        let width = limit.width
        const ratio = inline.Height / inline.Width
        if (isFinite(ratio) && ratio > 0 && width * ratio > limit.height) {
            width = limit.height / ratio
        }
        inline.Width = width

        try {
            const format = inline.Range.ParagraphFormat
            format.Alignment = api.ENUM.alignCenter
            format.CharacterUnitFirstLineIndent = 0
            format.FirstLineIndent = 0
        } catch (e) {
            console.warn('设置图片段落格式失败', e)
        }
        return inline
    }

    function nextPage() {
        const selection = api.getSelection()
        try { selection.Collapse(0) } catch (e) { }
        try {
            selection.InsertBreak(7)
        } catch (e) {
            try { selection.TypeText('\f') } catch (e2) { }
        }
    }

    function setProgress(done, total, text) {
        const max = total || 1
        $('bar').max = max
        $('bar').value = done
        $('status').textContent = text
        $('percent').textContent = Math.round((done / max) * 100) + '%'
    }

    function setBusy(busy) {
        ;['path', 'quality', 'pages', 'format', 'browse', 'apply'].forEach(function (id) {
            $(id).disabled = busy
        })
    }

    async function run() {
        if (running) return

        const path = $('path').value.trim()
        if (!path) {
            alert('请先选择 PDF 文件')
            return
        }
        if (!api.getApp().FileSystem.Exists(path)) {
            alert('找不到 PDF 文件：\n' + path)
            return
        }
        if (typeof global.pdfjsLib === 'undefined') {
            alert('PDF 渲染库未加载，请重新构建加载项后再试')
            return
        }

        running = true
        canceled = false
        setBusy(true)
        $('progress').classList.add('show')
        setProgress(0, 100, '正在读取 PDF…')

        let pdf = null
        let undoStarted = false
        let inserted = 0
        const tempFiles = []

        try {
            const workerSrc = new URL('../js/vendor/pdfjs/pdf.worker.min.js', location.href).href
            global.pdfjsLib.GlobalWorkerOptions.workerSrc = workerSrc

            pdf = await global.pdfjsLib.getDocument({
                data: readPdfBytes(path),
                isEvalSupported: false,
                useSystemFonts: true
            }).promise

            const pages = parsePageList($('pages').value, pdf.numPages)
            if (!pages.length) {
                alert('没有可插入的页码')
                return
            }
            if (pages.length > 50 && !confirm('将渲染 ' + pages.length + ' 页，可能耗时并占用较多内存，是否继续？')) {
                return
            }

            const scale = Number($('quality').value) || 2
            const format = $('format').value === 'jpg' ? 'jpg' : 'png'
            const limit = contentSize()
            const canvas = document.createElement('canvas')
            const context = canvas.getContext('2d')

            try {
                api.getApp().UndoRecord.StartCustomRecord('PDF 转图片')
                undoStarted = true
            } catch (e) { }

            for (let i = 0; i < pages.length; i++) {
                if (canceled) break
                setProgress(i, pages.length, '正在渲染第 ' + pages[i] + ' 页，共 ' + pages.length + ' 页…')

                const page = await pdf.getPage(pages[i])
                const viewport = page.getViewport({ scale: scale })
                canvas.width = Math.ceil(viewport.width)
                canvas.height = Math.ceil(viewport.height)
                context.fillStyle = '#ffffff'
                context.fillRect(0, 0, canvas.width, canvas.height)
                await page.render({ canvasContext: context, viewport: viewport }).promise
                try { page.cleanup() } catch (e) { }

                const dataUrl = format === 'jpg'
                    ? canvas.toDataURL('image/jpeg', 0.9)
                    : canvas.toDataURL('image/png')
                const temp = writeImage(dataUrl, pages[i], format)
                tempFiles.push(temp)
                insertImage(temp, limit)
                inserted++

                if (i < pages.length - 1) nextPage()
                setProgress(i + 1, pages.length, '已插入 ' + inserted + ' / ' + pages.length + ' 页')
            }
        } catch (e) {
            api.showError(e, 'PDF 转图片失败')
        } finally {
            if (undoStarted) {
                try { api.getApp().UndoRecord.EndCustomRecord() } catch (e) { }
            }
            if (pdf) {
                try { pdf.destroy() } catch (e) { }
            }
            tempFiles.forEach(removeFile)
            running = false
            setBusy(false)
        }

        if (inserted > 0) {
            api.getApp().StatusBar = '已将 PDF 的 ' + inserted + ' 页转为图片插入文档'
            alert('已插入 ' + inserted + ' 页' + (canceled ? '（操作已停止）' : ''))
            window.close()
        } else if (!canceled) {
            api.getApp().StatusBar = '未插入任何页面'
        }
    }

    $('browse').addEventListener('click', function () {
        const path = pickPdf()
        if (path) $('path').value = path
    })
    function cancel() {
        if (running) {
            canceled = true
            $('status').textContent = '正在停止，请稍候…'
            return
        }
        window.close()
    }

    $('apply').addEventListener('click', run)
    $('cancel').addEventListener('click', cancel)
    if (window.GwDialog) window.GwDialog.bind({ save: run, cancel: cancel })
})(window)
