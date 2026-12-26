#!/usr/bin/env node
'use strict'

// 构建 Linux 离线包（tar.gz + zip），供 UOS / 麒麟上的 WPS 实验使用。
// 不复用 Windows exe 安装逻辑：包内提供 install.sh / uninstall.sh。
const fs = require('node:fs')
const path = require('node:path')
const { execFileSync } = require('node:child_process')

const ROOT = path.resolve(__dirname, '..')
const pkg = require(path.join(ROOT, 'package.json'))
const NAME = pkg.name
const VERSION = pkg.version
const ASSET_NAME = 'xkl-gongwen-wps'
const DIST = path.join(ROOT, 'dist')
const BUILD_DIR = path.join(ROOT, 'wps-addon-build')
const WORK_DIR = path.join(BUILD_DIR, 'linux-work')
const PAYLOAD = path.join(WORK_DIR, 'payload')
const ADDON_DIR = path.join(PAYLOAD, `${NAME}_${VERSION}`)

function fail(message) {
    console.error('[build:linux] ' + message)
    process.exit(1)
}

function resolveOut() {
    const index = process.argv.indexOf('--out')
    if (index === -1) return path.join(BUILD_DIR, `${ASSET_NAME}-v${VERSION}-linux.tar.gz`)
    const value = process.argv[index + 1]
    if (!value) fail('--out 需要一个输出文件路径')
    return path.resolve(process.cwd(), value)
}

for (const file of ['manifest.xml', 'index.html', 'ribbon.xml', 'main.js']) {
    if (!fs.existsSync(path.join(DIST, file))) {
        fail(`dist 缺少 ${file}，请先执行 npm run build`)
    }
}

let sevenZip
try {
    sevenZip = require('7zip-bin').path7za
} catch (error) {
    fail('找不到 7zip-bin，请先执行 npm install')
}
if (process.platform !== 'win32') {
    try { fs.chmodSync(sevenZip, 0o755) } catch (error) { }
}

const outFile = resolveOut()
fs.rmSync(WORK_DIR, { recursive: true, force: true })
fs.mkdirSync(ADDON_DIR, { recursive: true })
fs.cpSync(DIST, ADDON_DIR, { recursive: true })
const license = path.join(ROOT, '..', 'LICENSE')
if (fs.existsSync(license)) fs.copyFileSync(license, path.join(ADDON_DIR, 'LICENSE'))

for (const name of ['install.sh', 'uninstall.sh']) {
    const source = fs.readFileSync(path.join(__dirname, 'linux', name), 'utf8')
        .replaceAll('__NAME__', NAME)
        .replaceAll('__VERSION__', VERSION)
        .replace(/\r?\n/g, '\n')
    const target = path.join(PAYLOAD, name)
    fs.writeFileSync(target, source, 'utf8')
    try { fs.chmodSync(target, 0o755) } catch (error) { }
}

// Node 备用路径使用项目已有的 XML 解析器，目标机无须联网安装依赖。
const installer = path.join(PAYLOAD, 'installer')
const xmlLib = path.dirname(require.resolve('@xmldom/xmldom'))
fs.cpSync(xmlLib, path.join(installer, 'xmldom'), {
    recursive: true,
    filter: source => source === xmlLib || source.endsWith('.js')
})
fs.copyFileSync(path.join(xmlLib, '..', 'LICENSE'), path.join(installer, 'xmldom', 'LICENSE'))
const publish = fs.readFileSync(path.join(__dirname, 'linux', 'publish.sh'), 'utf8')
fs.writeFileSync(path.join(installer, 'publish.sh'), publish.replace(/\r?\n/g, '\n'))

function run(args, cwd) {
    try {
        execFileSync(sevenZip, args, { cwd: cwd || PAYLOAD, stdio: 'pipe' })
    } catch (error) {
        const details = [error.message, error.stdout, error.stderr]
            .filter(Boolean).map((item) => String(item).trim()).filter(Boolean).join('\n')
        fail('打包失败' + (details ? '\n' + details : ''))
    }
}

// tar.gz：先打 tar，再压成 gzip；zip 作为备用
const tarFile = path.join(WORK_DIR, `${ASSET_NAME}-v${VERSION}-linux.tar`)
const entries = [`${NAME}_${VERSION}`, 'install.sh', 'uninstall.sh', 'installer']
run(['a', '-ttar', tarFile, ...entries])
fs.mkdirSync(path.dirname(outFile), { recursive: true })
if (/\.tar\.gz$/i.test(outFile)) {
    run(['a', '-tgzip', outFile, path.basename(tarFile)], WORK_DIR)
} else {
    fs.copyFileSync(tarFile, outFile)
}
const zipFile = outFile.replace(/\.tar\.gz$/i, '.zip')
if (zipFile !== outFile) {
    const tmpZip = path.join(WORK_DIR, 'linux.zip')
    run(['a', '-tzip', tmpZip, ...entries])
    fs.copyFileSync(tmpZip, zipFile)
}

fs.rmSync(WORK_DIR, { recursive: true, force: true })
const size = (fs.statSync(outFile).size / 1024 / 1024).toFixed(2)
console.log(`[build:linux] ${NAME} ${VERSION}`)
console.log(`[build:linux] 已生成 ${path.relative(ROOT, outFile)}（${size} MB）`)
if (zipFile !== outFile && fs.existsSync(zipFile)) {
    console.log(`[build:linux] 已生成 ${path.relative(ROOT, zipFile)}`)
}
