import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { createLogger, defineConfig } from 'vite'
import { copyFile } from 'wpsjs/vite_plugins'
import devRibbon from './scripts/dev-ribbon.js'

const logger = createLogger()
const warn = logger.warn
logger.warn = function (message, options) {
    if (typeof message === 'string' && message.indexOf('can\'t be bundled without type="module"') >= 0) return
    warn(message, options)
}

function devRibbonPlugin() {
    return {
        name: 'gw-dev-ribbon',
        apply: 'serve',
        configureServer(server) {
            server.middlewares.use((req, res, next) => {
                const pathname = (req.url || '').split('?')[0]
                if (pathname !== '/ribbon.xml') return next()
                const xml = readFileSync(fileURLToPath(new URL('./ribbon.xml', import.meta.url)), 'utf8')
                res.setHeader('Content-Type', 'application/xml; charset=utf-8')
                res.setHeader('Cache-Control', 'no-store')
                res.end(devRibbon.toDevRibbonXml(xml))
            })
        }
    }
}

export default defineConfig({
    customLogger: logger,
    base: './',
    plugins: [
        devRibbonPlugin(),
        copyFile({ src: 'manifest.xml', dest: 'manifest.xml' }),
        copyFile({ src: 'js', dest: 'js' }),
        copyFile({ src: 'images', dest: 'images' }),
        copyFile({ src: 'ui', dest: 'ui' }),
        copyFile({ src: 'main.js', dest: 'main.js' }),
        copyFile({ src: 'ribbon.xml', dest: 'ribbon.xml' })
    ],
    server: {
        host: '0.0.0.0',
        // 开发时先把各弹窗脚本预热一遍，避免第一次打开设置/规则弹窗时
        // 才现场 transform，窗口会白等一两百毫秒。
        warmup: {
            clientFiles: [
                './ui/*.js',
                './js/*.js',
                './js/commands/*.js'
            ]
        }
    }
})
