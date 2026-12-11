(function (global) {
    let loading = null

    // PDF 弹窗先画出进度界面，再按需加载 368KB 的 PDF.js，
    // 避免窗口打开时先卡在脚本解析上。
    function load() {
        if (global.pdfjsLib) return Promise.resolve(global.pdfjsLib)
        if (loading) return loading
        loading = new Promise(function (resolve, reject) {
            const script = document.createElement('script')
            script.src = new URL('../js/vendor/pdfjs/pdf.min.js', global.location.href).href
            script.onload = function () {
                if (global.pdfjsLib) resolve(global.pdfjsLib)
                else reject(new Error('PDF 渲染库加载失败'))
            }
            script.onerror = function () {
                loading = null
                reject(new Error('PDF 渲染库加载失败，请检查加载项文件是否完整'))
            }
            document.head.appendChild(script)
        })
        return loading
    }

    global.GwLoadPdf = load
})(window)
