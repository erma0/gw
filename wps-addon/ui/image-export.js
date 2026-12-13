(function (global) {
    const api = global.GwApi
    let canceled = false

    function param(name) {
        const match = new RegExp('[?&]' + name + '=([^&]*)').exec(location.search)
        return match ? decodeURIComponent(match[1]) : ''
    }

    function $(id) {
        return document.getElementById(id)
    }

    function setProgress(done, total, text) {
        const max = total || 1
        $('bar').max = max
        $('bar').value = done
        $('status').textContent = text
        $('percent').textContent = Math.round((done / max) * 100) + '%'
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

    function writeImage(dataUrl, path) {
        const fs = api.getApp().FileSystem
        const binary = atob(dataUrl.substring(dataUrl.indexOf(',') + 1))
        if (typeof fs.writeAsBinaryString === 'function') {
            fs.writeAsBinaryString(path, binary)
        } else {
            fs.WriteFile(path, binary)
        }
    }

    async function run() {
        const pdfPath = param('pdf')
        const dir = param('dir')
        const base = param('base')
        const out = param('out')
        const singlePage = Number(param('page')) || 1
        const format = param('format') === 'jpg' ? 'jpg' : 'png'
        const app = api.getApp()
        const fs = app.FileSystem
        let pdf = null

        if (!pdfPath || (!out && (!dir || !base))) {
            alert('缺少导出参数，请重新执行图片副本')
            window.close()
            return
        }

        try {
            setProgress(0, 1, '正在加载 PDF 引擎…')
            await new Promise(function (resolve) { setTimeout(resolve, 0) })
            if (typeof global.GwLoadPdf !== 'function') throw new Error('PDF 加载器未就绪，请重开图片副本')
            await global.GwLoadPdf()
            const workerSrc = new URL('../js/vendor/pdfjs/pdf.worker.min.js', location.href).href
            global.pdfjsLib.GlobalWorkerOptions.workerSrc = workerSrc

            pdf = await global.pdfjsLib.getDocument({
                data: readPdfBytes(pdfPath),
                isEvalSupported: false,
                useSystemFonts: true
            }).promise

            const canvas = document.createElement('canvas')
            const context = canvas.getContext('2d')
            const raw = Number(GwSettings.get().general.imageScale)
            const configured = raw === 0 ? 1.33 : (raw > 0 ? raw : 2)
            const scale = out ? Math.max(configured, 1.5) : configured

            const total = out ? 1 : pdf.numPages
            for (let i = 0; i < total; i++) {
                if (canceled) break
                const pageNumber = out
                    ? (pdf.numPages === 1 ? 1 : Math.min(singlePage, pdf.numPages))
                    : i + 1
                setProgress(i, total, '正在导出第 ' + pageNumber + ' / ' + (out ? pageNumber : total) + ' 页…')

                const page = await pdf.getPage(pageNumber)
                const viewport = page.getViewport({ scale: scale })
                canvas.width = Math.ceil(viewport.width)
                canvas.height = Math.ceil(viewport.height)
                context.fillStyle = '#ffffff'
                context.fillRect(0, 0, canvas.width, canvas.height)
                await page.render({ canvasContext: context, viewport: viewport }).promise
                try { page.cleanup() } catch (e) { }

                const dataUrl = format === 'jpg'
                    ? canvas.toDataURL('image/jpeg', 0.92)
                    : canvas.toDataURL('image/png')
                const target = out || api.joinPath(dir, base + '_' + pageNumber + '.' + format)
                writeImage(dataUrl, target)
                setProgress(i + 1, total, '已导出 ' + (i + 1) + ' / ' + total + ' 页')
            }

            if (!canceled) {
                api.notify(out
                    ? '已导出当前页：' + out
                    : '已生成 ' + pdf.numPages + ' 张图片：' +
                        api.joinPath(dir, base + '_1.' + format) + ' …')
                window.close()
            }
        } catch (e) {
            api.showError(e, '图片副本生成失败')
        } finally {
            if (pdf) {
                try { pdf.destroy() } catch (e) { }
            }
            try { fs.Remove(pdfPath) } catch (e) { }
            if (canceled) {
                try { window.close() } catch (e) { }
            }
        }
    }

    $('cancel').addEventListener('click', function () {
        canceled = true
        $('status').textContent = '正在取消，请稍候…'
    })
    document.addEventListener('keydown', function (event) {
        if (event.key !== 'Escape') return
        event.preventDefault()
        $('cancel').click()
    })

    run()
})(window)
