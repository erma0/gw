const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const { ROOT } = require('./helpers/load-addon')

test('清理向导：互斥与包含项在页面声明，冲突提示有落点', () => {
    const html = fs.readFileSync(path.join(ROOT, 'ui', 'clean-guide.html'), 'utf8')

    assert.match(html, /<title>清理向导<\/title>/)
    assert.match(html, /id="notice"/)

    const pairs = [
        ['removeAllSpaces', 'removeParagraphLeadingSpaces'],
        ['punctuationToChinese', 'punctuationToEnglish'],
        ['punctuationToEnglish', 'punctuationToChinese']
    ]
    pairs.forEach(function (pair) {
        const re = new RegExp('data-action="' + pair[0] + '"[^>]*data-excludes="' + pair[1] + '"')
        assert.match(html, re, pair[0] + ' 未声明与 ' + pair[1] + ' 的冲突')
    })
})

test('清理向导：加载 docxml.js 以启用批量 XML 快路径', () => {
    const html = fs.readFileSync(path.join(ROOT, 'ui', 'clean-guide.html'), 'utf8')
    const docxml = html.indexOf('../js/docxml.js')
    const clean = html.indexOf('../js/commands/clean.js')

    assert.ok(docxml >= 0, '清理向导必须加载 docxml.js')
    assert.ok(docxml < clean, 'docxml.js 必须在 clean.js 之前加载')
})

test('弹窗页面：所有本地脚本引用都真实存在', () => {
    const uiDir = path.join(ROOT, 'ui')
    fs.readdirSync(uiDir).filter(function (name) {
        return /\.html$/i.test(name)
    }).forEach(function (name) {
        const content = fs.readFileSync(path.join(uiDir, name), 'utf8')
        const re = /<script[^>]+src="([^"]+)"/g
        let match
        while ((match = re.exec(content))) {
            const src = match[1]
            if (/^https?:/i.test(src)) continue
            const target = path.resolve(uiDir, src)
            assert.ok(fs.existsSync(target), name + ' 引用的脚本不存在：' + src)
        }
    })
})
