import { createLogger, defineConfig } from 'vite'
import { copyFile } from 'wpsjs/vite_plugins'

const logger = createLogger()
const warn = logger.warn
logger.warn = function (message, options) {
    if (typeof message === 'string' && message.indexOf('can\'t be bundled without type="module"') >= 0) return
    warn(message, options)
}

export default defineConfig({
    customLogger: logger,
    base: './',
    plugins: [
        copyFile({ src: 'manifest.xml', dest: 'manifest.xml' }),
        copyFile({ src: 'js', dest: 'js' }),
        copyFile({ src: 'images', dest: 'images' }),
        copyFile({ src: 'ui', dest: 'ui' }),
        copyFile({ src: 'main.js', dest: 'main.js' }),
        copyFile({ src: 'ribbon.xml', dest: 'ribbon.xml' })
    ],
    server: {
        host: '0.0.0.0'
    }
})
