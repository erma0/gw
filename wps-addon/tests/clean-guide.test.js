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
        ['removeBlankPages', 'removePageBreaks'],
        ['punctuationToChinese', 'punctuationToEnglish'],
        ['punctuationToEnglish', 'punctuationToChinese']
    ]
    pairs.forEach(function (pair) {
        const re = new RegExp('data-action="' + pair[0] + '"[^>]*data-excludes="' + pair[1] + '"')
        assert.match(html, re, pair[0] + ' 未声明与 ' + pair[1] + ' 的冲突')
    })
})
