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
        const format = param('format') === 'jpg' ? 'jpg' : 'png'
        const app = api.getApp()
        const fs = app.FileSystem
        let pdf = null

        if (!pdfPath || !dir || !base) {
            alert('缺少导出参数，请重新执行图片副本')
            window.close()
            return
        }

        try {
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
            const scale = raw === 0 ? 1 : (raw > 0 ? raw : 2)

            for (let i = 1; i <= pdf.numPages; i++) {
                if (canceled) break
                setProgress(i - 1, pdf.numPages, '正在导出第 ' + i + ' / ' + pdf.numPages + ' 页…')

                const page = await pdf.getPage(i)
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
                writeImage(dataUrl, api.joinPath(dir, base + '_' + i + '.' + format))
                setProgress(i, pdf.numPages, '已导出 ' + i + ' / ' + pdf.numPages + ' 页')
            }

            if (!canceled) {
                alert('已生成 ' + pdf.numPages + ' 张图片：\n' +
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
