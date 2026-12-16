#!/usr/bin/env node
'use strict'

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
const WORK_DIR = path.join(BUILD_DIR, 'exe-work')
const PAYLOAD = path.join(WORK_DIR, 'payload')
const ADDON_DIR = path.join(PAYLOAD, `${NAME}_${VERSION}`)
const SFX = path.join(ROOT, 'node_modules', 'wpsjs', 'src', 'lib', 'res', '7zSD.sfx')

function fail(message) {
    console.error('[build:exe] ' + message)
    process.exit(1)
}

function resolveOutput() {
    const index = process.argv.indexOf('--out')
    if (index === -1) {
        return path.join(BUILD_DIR, `${ASSET_NAME}-v${VERSION}.exe`)
    }
    const value = process.argv[index + 1]
    if (!value) {
        fail('--out 需要一个输出文件路径')
    }
    return path.resolve(process.cwd(), value)
}

function resolvePayloadOut() {
    const index = process.argv.indexOf('--payload')
    if (index === -1) return ''
    const value = process.argv[index + 1]
    if (!value) {
        fail('--payload 需要一个输出目录')
    }
    return path.resolve(process.cwd(), value)
}

function resolveOfflineDir() {
    const index = process.argv.indexOf('--offline-dir')
    if (index === -1) return ''
    const value = process.argv[index + 1]
    if (!value) {
        fail('--offline-dir 需要一个输出目录')
    }
    return path.resolve(process.cwd(), value)
}

const outFile = resolveOutput()
const payloadOut = resolvePayloadOut()
const offlineDir = resolveOfflineDir()

for (const file of ['manifest.xml', 'index.html', 'ribbon.xml', 'main.js']) {
    if (!fs.existsSync(path.join(DIST, file))) {
        fail(`dist 缺少 ${file}，请先执行 npm run build`)
    }
}

if (!fs.existsSync(SFX)) {
    fail('找不到 wpsjs 自带的 7zSD.sfx，请确认 node_modules/wpsjs 已安装')
}

let sevenZip
try {
    sevenZip = require('7zip-bin').path7za
} catch (error) {
    fail('找不到 7zip-bin，请先执行 npm install')
}

// npm 在部分 Linux 环境不会保留二进制可执行位，显式补一下
if (process.platform !== 'win32') {
    try {
        fs.chmodSync(sevenZip, 0o755)
    } catch (error) {}
}

fs.rmSync(WORK_DIR, { recursive: true, force: true })
fs.mkdirSync(ADDON_DIR, { recursive: true })
fs.cpSync(DIST, ADDON_DIR, { recursive: true })

const license = path.join(ROOT, '..', 'LICENSE')
if (fs.existsSync(license)) {
    fs.copyFileSync(license, path.join(ADDON_DIR, 'LICENSE'))
}

const ps1 = fs
    .readFileSync(path.join(__dirname, 'install-exe.ps1'), 'utf8')
    .replaceAll('__NAME__', NAME)
    .replaceAll('__VERSION__', VERSION)
fs.writeFileSync(path.join(PAYLOAD, 'install.ps1'), '\uFEFF' + ps1, 'utf8')

const bat = fs
    .readFileSync(path.join(__dirname, 'install-exe.bat'), 'utf8')
    .replace(/\r?\n/g, '\r\n')
fs.writeFileSync(path.join(PAYLOAD, 'install.bat'), bat, 'utf8')

const archive = path.join(WORK_DIR, 'payload.7z')
try {
    execFileSync(
        sevenZip,
        ['a', '-t7z', '-mx=9', archive, `${NAME}_${VERSION}`, 'install.bat', 'install.ps1'],
        { cwd: PAYLOAD, stdio: 'pipe' }
    )
} catch (error) {
    const details = [error.message, error.stdout, error.stderr]
        .filter(Boolean)
        .map((item) => String(item).trim())
        .filter(Boolean)
        .join('\n')
    fail('7z 打包失败' + (details ? '\n' + details : ''))
}

let offlineFile = ''
if (offlineDir) {
    const webArchive = path.join(WORK_DIR, 'web-offline.7z')
    try {
        execFileSync(
            sevenZip,
            ['a', '-t7z', '-mx=9', webArchive, `${NAME}_${VERSION}`],
            { cwd: PAYLOAD, stdio: 'pipe' }
        )
    } catch (error) {
        const details = [error.message, error.stdout, error.stderr]
            .filter(Boolean)
            .map((item) => String(item).trim())
            .filter(Boolean)
            .join('\n')
        fail('网页离线包打包失败' + (details ? '\n' + details : ''))
    }
    fs.mkdirSync(offlineDir, { recursive: true })
    offlineFile = path.join(offlineDir, `${ASSET_NAME}-v${VERSION}.7z`)
    fs.copyFileSync(webArchive, offlineFile)
    fs.writeFileSync(
        path.join(offlineDir, 'offline.json'),
        JSON.stringify({ version: VERSION, file: path.basename(offlineFile) }, null, 2) + '\n',
        'utf8'
    )
}

// 发布 zip 复用同一份 payload，保证离线包和 exe 安装结果一致
if (payloadOut) {
    fs.rmSync(payloadOut, { recursive: true, force: true })
    fs.cpSync(PAYLOAD, payloadOut, { recursive: true })
}

const config = [
    ';!@Install@!UTF-8!',
    `Title="小恐龙公文排版助手 WPS 专版 ${VERSION}"`,
    'BeginPrompt="安装小恐龙公文排版助手 WPS 专版到当前用户的 WPS 加载项目录？"',
    'RunProgram="install.bat"',
    ';!@InstallEnd@!',
    ''
].join('\r\n')

fs.mkdirSync(path.dirname(outFile), { recursive: true })
const fd = fs.openSync(outFile, 'w')
try {
    fs.writeSync(fd, fs.readFileSync(SFX))
    fs.writeSync(fd, Buffer.from(config, 'utf8'))
    fs.writeSync(fd, fs.readFileSync(archive))
} finally {
    fs.closeSync(fd)
}

fs.rmSync(WORK_DIR, { recursive: true, force: true })

const size = (fs.statSync(outFile).size / 1024 / 1024).toFixed(2)
console.log(`[build:exe] ${NAME} ${VERSION}`)
console.log(`[build:exe] 已生成 ${path.relative(ROOT, outFile)}（${size} MB）`)
if (payloadOut) {
    console.log(`[build:exe] 已生成离线包目录 ${payloadOut}`)
}
if (offlineFile) {
    const offlineSize = (fs.statSync(offlineFile).size / 1024 / 1024).toFixed(2)
    console.log(`[build:exe] 已生成网页离线安装包 ${path.relative(ROOT, offlineFile)}（${offlineSize} MB）`)
}
