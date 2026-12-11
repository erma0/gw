(function (global) {
    const api = global.GwApi
    const SCALE = 1.5
    const STORAGE_KEY = 'files'

    let running = false
    let canceled = false

    function $(id) {
        return document.getElementById(id)
    }

    function readFiles() {
        const params = new URLSearchParams(global.location.search)
        const raw = params.get(STORAGE_KEY)
        if (raw) {
            try {
                const list = JSON.parse(raw)
                if (Array.isArray(list)) return list.filter(Boolean)
            } catch (e) { }
        }
        const single = params.get('path')
        return single ? [single] : []
    }

    function setProgress(percent, text) {
        $('bar').style.width = Math.max(0, Math.min(100, percent)) + '%'
        $('percent').textContent = Math.round(percent) + '%'
        if (text) $('status').textContent = text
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

    function writeImage(dataUrl, pageNumber) {
        const fs = api.getApp().FileSystem
        const binary = atob(dataUrl.substring(dataUrl.indexOf(',') + 1))
        const name = 'gw-pdf-' + Date.now() + '-' + pageNumber + '.png'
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
    }

    function nextPage() {
        const selection = api.getSelection()
        try { selection.Collapse(0) } catch (e) { }
        try {
            selection.InsertBreak(api.ENUM.pageBreak)
        } catch (e) {
            try { selection.TypeText('\f') } catch (e2) { }
        }
    }

    async function run() {
        if (running) return
        const files = readFiles()
        if (!files.length) {
            $('status').textContent = '没有选择 PDF 文件'
            $('cancel').textContent = '关闭'
            return
        }
        setProgress(0, '正在加载 PDF 引擎…')
        try {
            if (typeof global.GwLoadPdf !== 'function') throw new Error('PDF 加载器未就绪，请重开插入 PDF')
            await global.GwLoadPdf()
        } catch (e) {
            api.showError(e, '插入 PDF 失败')
            return
        }

        running = true
        canceled = false
        $('cancel').textContent = '取消'

        const workerSrc = new URL('../js/vendor/pdfjs/pdf.worker.min.js', location.href).href
        global.pdfjsLib.GlobalWorkerOptions.workerSrc = workerSrc

        const limit = contentSize()
        const canvas = document.createElement('canvas')
        const context = canvas.getContext('2d')
        let undoStarted = false
        let inserted = 0
        const tempFiles = []

        try {
            api.getApp().UndoRecord.StartCustomRecord('PDF 转图片')
            undoStarted = true
        } catch (e) { }

        try {
            for (let f = 0; f < files.length; f++) {
                if (canceled) break
                const file = files[f]
                setProgress((f / files.length) * 100,
                    '正在读取第 ' + (f + 1) + ' / ' + files.length + ' 个文件…')

                let pdf = null
                try {
                    pdf = await global.pdfjsLib.getDocument({
                        data: readPdfBytes(file),
                        isEvalSupported: false,
                        useSystemFonts: true
                    }).promise

                    for (let p = 1; p <= pdf.numPages; p++) {
                        if (canceled) break
                        const percent = ((f + (p - 1) / pdf.numPages) / files.length) * 100
                        setProgress(percent,
                            '文件 ' + (f + 1) + ' / ' + files.length +
                            ' · 第 ' + p + ' / ' + pdf.numPages + ' 页')

                        const page = await pdf.getPage(p)
                        const viewport = page.getViewport({ scale: SCALE })
                        canvas.width = Math.ceil(viewport.width)
                        canvas.height = Math.ceil(viewport.height)
                        context.fillStyle = '#ffffff'
                        context.fillRect(0, 0, canvas.width, canvas.height)
                        await page.render({ canvasContext: context, viewport: viewport }).promise
                        try { page.cleanup() } catch (e) { }

                        const temp = writeImage(canvas.toDataURL('image/png'), p)
                        tempFiles.push(temp)
                        insertImage(temp, limit)
                        inserted++

                        if (p < pdf.numPages) nextPage()
                    }
                } finally {
                    if (pdf) {
                        try { pdf.destroy() } catch (e) { }
                    }
                }

                if (!canceled && f < files.length - 1) nextPage()
            }
        } catch (e) {
            api.showError(e, 'PDF 转图片失败')
        } finally {
            if (undoStarted) {
                try { api.getApp().UndoRecord.EndCustomRecord() } catch (e) { }
            }
            tempFiles.forEach(removeFile)
            running = false
        }

        if (canceled) {
            $('status').textContent = '已停止，共插入 ' + inserted + ' 页'
            $('cancel').textContent = '关闭'
            return
        }
        if (inserted > 0) {
            setProgress(100, '已插入 ' + inserted + ' 页')
            $('cancel').textContent = '关闭'
            setTimeout(function () { try { window.close() } catch (e) { } }, 900)
        } else {
            $('status').textContent = '未插入任何页面'
            $('cancel').textContent = '关闭'
        }
    }

    $('cancel').addEventListener('click', function () {
        if (running) {
            canceled = true
            $('status').textContent = '正在停止，请稍候…'
            return
        }
        window.close()
    })

    window.addEventListener('beforeunload', function () {
        if (running) canceled = true
    })

    run()
})(window)
