const fs = require('node:fs')
const path = require('node:path')

const ROOT = path.resolve(__dirname, '..', '..')
const CHANGELOG_PATH = path.join(ROOT, 'CHANGELOG.md')
const TEMPLATE_PATH = path.join(ROOT, '.github', 'release-template.md')

function normalizeVersion(value) {
    return String(value == null ? '' : value).trim().replace(/^v/i, '')
}

function escapeRegExp(text) {
    return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

function extractChangelog(markdown, version) {
    const target = normalizeVersion(version)
    if (!target) throw new Error('缺少版本号')
    const lines = String(markdown || '').replace(/\r\n?/g, '\n').split('\n')
    const header = new RegExp('^##\\s+\\[' + escapeRegExp(target) + '\\](?:\\s+-\\s+\\d{4}-\\d{2}-\\d{2})?\\s*$')
    let start = -1
    for (let i = 0; i < lines.length; i++) {
        if (header.test(lines[i].trim())) {
            start = i + 1
            break
        }
    }
    if (start < 0) throw new Error('CHANGELOG.md 缺少版本 ' + target + ' 的更新内容')
    let end = lines.length
    for (let i = start; i < lines.length; i++) {
        if (/^##\s+/.test(lines[i].trim())) {
            end = i
            break
        }
    }
    // 分隔线不写进 Release 正文；分类小标题降一级，避免和「更新内容」同级。
    const text = lines.slice(start, end)
        .join('\n')
        .replace(/^---\s*$/gm, '')
        .replace(/^###\s+/gm, '#### ')
        .trim()
    if (!text) throw new Error('CHANGELOG.md 中版本 ' + target + ' 的更新内容为空')
    return text
}

function buildReleaseBody(options) {
    const opts = options || {}
    const tag = String(opts.tag || '').trim()
    const version = normalizeVersion(tag)
    if (!version) throw new Error('缺少版本号')
    const markdown = opts.changelog != null ? opts.changelog : fs.readFileSync(CHANGELOG_PATH, 'utf8')
    const template = opts.template != null ? opts.template : fs.readFileSync(TEMPLATE_PATH, 'utf8')
    const notes = extractChangelog(markdown, version)
    return template
        .replace(/\{\{tag\}\}/g, () => 'v' + version)
        .replace(/\{\{changelog\}\}/g, () => notes)
        .trim() + '\n'
}

if (require.main === module) {
    try {
        process.stdout.write(buildReleaseBody({ tag: process.argv[2] }))
    } catch (err) {
        console.error((err && err.message) || String(err))
        process.exit(1)
    }
}

module.exports = { extractChangelog, buildReleaseBody, normalizeVersion }