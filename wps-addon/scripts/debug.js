'use strict'

const cp = require('node:child_process')
const fs = require('node:fs')
const path = require('node:path')

const ROOT = path.resolve(__dirname, '..')
const PKG_PATH = path.join(ROOT, 'package.json')
const PROD_NAME = 'xkl-gw-wps'
const DEV_NAME = 'xkl-gw-wps-dev'
const NAME_RE = /("name"\s*:\s*)"([^"]+)"/
const EMPTY_PUBLISH_RE = /<jsplugins>(?:\s|&#[xX]0*[dDaA];|&#(?:10|13);)*<\/jsplugins>/

const original = fs.readFileSync(PKG_PATH, 'utf8')
const nameMatch = original.match(NAME_RE)
if (!nameMatch || (nameMatch[2] !== PROD_NAME && nameMatch[2] !== DEV_NAME)) {
    console.error('[错误] package.json 的 name 不是 ' + PROD_NAME)
    process.exit(1)
}

const appData = process.env.APPDATA || ''
const publishPath = appData ? path.join(appData, 'kingsoft', 'wps', 'jsaddons', 'publish.xml') : ''
const prodText = original.replace(NAME_RE, '$1"' + PROD_NAME + '"')
const devText = prodText.replace(NAME_RE, '$1"' + DEV_NAME + '"')
let pkgRestored = false
let cleaned = false
let child = null

// wpsjs 用 xml2js 读取 publish.xml，空根节点里只要有换行文本就会被当成字符串，
// 导致它写不进 jspluginonline 调试条目，所以启动前先把空的 <jsplugins> 收敛成无空白形式。
function normalizeEmptyPublish() {
    if (!publishPath) return
    try {
        if (!fs.existsSync(publishPath)) return
        const xml = fs.readFileSync(publishPath, 'utf8')
        const next = xml.replace(EMPTY_PUBLISH_RE, '<jsplugins></jsplugins>')
        if (next !== xml) fs.writeFileSync(publishPath, next, 'utf8')
    } catch (e) { }
}

function restorePackage() {
    if (pkgRestored) return
    pkgRestored = true
    try {
        const current = fs.readFileSync(PKG_PATH, 'utf8')
        if (current.indexOf(DEV_NAME) >= 0) fs.writeFileSync(PKG_PATH, prodText, 'utf8')
    } catch (e) { }
}

function removeDevEntry() {
    if (cleaned || !publishPath) return
    cleaned = true
    try {
        if (fs.existsSync(publishPath)) {
            const xml = fs.readFileSync(publishPath, 'utf8')
            const next = xml
                .replace(/[ \t]*<jspluginonline\b[^>]*\bname="xkl-gw-wps-dev"[^>]*\/>\r?\n?/g, '')
                .replace(/[ \t]*<jspluginonline\b[^>]*\bname="xkl-gw-wps-dev"[^>]*>[\s\S]*?<\/jspluginonline>\r?\n?/g, '')
            if (next !== xml) fs.writeFileSync(publishPath, next, 'utf8')
        }
        normalizeEmptyPublish()
    } catch (e) { }
}

function finish(signal) {
    restorePackage()
    removeDevEntry()
}

function stopChild() {
    if (!child || child.exitCode !== null) return
    try {
        if (process.platform === 'win32') {
            cp.spawnSync('taskkill', ['/pid', String(child.pid), '/T', '/F'], { stdio: 'ignore' })
        } else {
            child.kill('SIGINT')
        }
    } catch (e) { }
}

process.on('exit', finish)
process.on('SIGINT', function () {
    stopChild()
    process.exit(0)
})
process.on('SIGTERM', function () {
    stopChild()
    process.exit(0)
})

normalizeEmptyPublish()
fs.writeFileSync(PKG_PATH, devText, 'utf8')

console.log('正在启动 WPS 调试：标识 ' + DEV_NAME + '，选项卡「公文助手（调试）」')
console.log('正式版（' + PROD_NAME + '）可以同时保留，互不覆盖。')
console.log('')

child = cp.spawn('npx wpsjs debug', {
    cwd: ROOT,
    env: process.env,
    shell: true,
    stdio: 'inherit'
})

child.on('error', function (err) {
    console.error('[失败] 启动 wpsjs debug 失败：' + err.message)
    finish()
    process.exitCode = 1
})

child.on('exit', function (code) {
    finish()
    process.exitCode = code || 0
})

// wpsjs 读取 package.json 后会用内存里的配置重写一次。等它写入 publish.xml
// 并完成这次重写后，就把 package.json 恢复成正式名字，避免异常关窗留下 dev 配置。
const started = Date.now()
let publishSeenAt = 0
const watcher = setInterval(function () {
    if (pkgRestored) {
        clearInterval(watcher)
        return
    }
    const now = Date.now()
    if (!publishSeenAt && publishPath) {
        try {
            if (fs.existsSync(publishPath) &&
                fs.readFileSync(publishPath, 'utf8').indexOf('name="' + DEV_NAME + '"') >= 0) {
                publishSeenAt = now
            }
        } catch (e) { }
    }
    if (publishSeenAt) {
        let current = ''
        try {
            current = fs.readFileSync(PKG_PATH, 'utf8')
        } catch (e) { }
        const rewritten = current.indexOf(DEV_NAME) >= 0 && current !== devText
        if (rewritten || now - publishSeenAt > 2500) {
            restorePackage()
        }
    } else if (child.exitCode !== null || now - started > 8000) {
        restorePackage()
    }
}, 100)