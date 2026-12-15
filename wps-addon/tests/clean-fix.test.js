const test = require('node:test')
const assert = require('node:assert/strict')
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom')
const { createSandbox, loadScript } = require('./helpers/load-addon')

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function documentXml(body) {
    return '<w:document xmlns:w="' + W + '"><w:body>' + body + '</w:body></w:document>'
}

function paragraph(inner) {
    return '<w:p>' + inner + '</w:p>'
}

function textRun(text) {
    return '<w:r><w:t>' + text + '</w:t></w:r>'
}

function loadCleanWithXml(raw, options) {
    const opts = options || {}
    const writes = []
    const messages = []
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: opts.text || '',
            InsertXML(xml) { writes.push(xml) }
        },
        Paragraphs: { Count: 200, Item() { return { Range: { Text: '' } } } },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            getSelection() { return opts.selection || { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return !!opts.selection },
            perfLog() { },
            withUndo(name, action) { action() },
            withBulk(name, action) { action() },
            notify(message) { messages.push(message) }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/commands/clean.js')
    // 批量 XML 测试只关心写回的 XML 与传参，不依赖真实 WPS 的写回校验。
    sandbox.GwDocXml.write = function (session, expected, writeOptions) {
        writes.push({
            xml: sandbox.GwDocXml.serialize(session),
            expected: expected,
            options: writeOptions || {}
        })
        return {}
    }
    return { sandbox: sandbox, doc: doc, writes: writes, messages: messages }
}

test('删除空行：只含 w:cr 的段落不删除', () => {
    const raw = documentXml(
        paragraph('<w:r><w:cr/></w:r>') +
        paragraph(textRun('正文')) +
        paragraph(textRun('尾段'))
    )
    const env = loadCleanWithXml(raw)

    const result = env.sandbox.GwClean.runBatch(['removeEmptyLines'])

    assert.equal(result.viaXml, true)
    assert.equal(env.writes.length, 0)
})

test('删除空白页：只含分栏符、换行符或制表符的段落不判空', () => {
    const raw = documentXml(
        paragraph('<w:r><w:br w:type="page"/></w:r>') +
        paragraph('<w:r><w:br w:type="column"/></w:r>') +
        paragraph('<w:r><w:br w:type="textWrapping"/></w:r>') +
        paragraph('<w:r><w:tab/></w:r>') +
        paragraph(textRun('正文')) +
        paragraph(textRun('尾段'))
    )
    const env = loadCleanWithXml(raw)

    const result = env.sandbox.GwClean.runBatch(['removeBlankPages'])

    assert.equal(result.viaXml, true)
    assert.equal(env.writes.length, 1)
    const out = env.writes[0].xml
    assert.ok(out.indexOf('w:type="column"') >= 0)
    assert.ok(out.indexOf('w:type="textWrapping"') >= 0)
    assert.ok(out.indexOf('<w:tab/>') >= 0)
    assert.equal((out.match(/w:type="page"/g) || []).length, 0)
})

test('删除空白页：COM 保守路径不删含垂直制表符或制表符的段落', () => {
    ['\v\r', '\t\r'].forEach(function (marker) {
        const deleted = []
        function makeParagraph(text) {
            return {
                Range: {
                    Text: text,
                    Information() { return false },
                    InlineShapes: { Count: 0 },
                    Delete() { deleted.push(text || 'empty') }
                }
            }
        }
        const texts = ['正文\r', marker, '尾段\r']
        const doc = {
            Paragraphs: {
                Count: texts.length,
                Item(index) { return makeParagraph(texts[index - 1]) }
            }
        }
        const sandbox = createSandbox({
            GwApi: {
                ENUM: { informationInTable: 12 },
                getDocument() { return doc },
                getSelection() { return { Type: 1, Characters: { Count: 0 } } },
                hasSelection() { return false },
                withBulk(name, action) { action() },
                perfLog() { }
            }
        })
        loadScript(sandbox, 'js/commands/clean.js')

        sandbox.GwClean.removeBlankPages()

        assert.deepEqual(deleted, [])
    })
})

test('删除页眉水印：只按页眉部件形状 id 删除，正文首段浮动图片保留', () => {
    const deleted = []
    function makeShape(id, storyLength) {
        return {
            ID: id,
            Type: 13,
            Top: 0,
            Left: 0,
            WrapFormat: { Type: 3 },
            Anchor: { Start: 0, End: 1, StoryLength: storyLength },
            Delete() { deleted.push(id) }
        }
    }
    // id=1 是页眉部件里的形状，id=2 是正文首段的浮动图片；两者的锚点字段都可以很“像页眉”。
    const items = [makeShape(1, 6), makeShape(2, 2)]
    const packageXml = '<pkg:package>' +
        '<pkg:part pkg:name="/word/header1.xml"><pkg:xmlData>' +
        '<w:hdr><w:p><w:r><w:drawing><wp:anchor wp:simplePos="0">' +
        '<wp:docPr id="1" name="页眉图片"/></wp:anchor></w:drawing></w:r></w:p></w:hdr>' +
        '</pkg:xmlData></pkg:part></pkg:package>'
    const messages = []
    const doc = {
        Content: { WordOpenXML: packageXml },
        Shapes: { Count: items.length, Item(index) { return items[index - 1] } },
        Sections: {
            Count: 1,
            Item() {
                return { Headers: { Item() { return { Shapes: { Count: 0 } } } } }
            }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            getDocument() { return doc },
            getApp() { return {} },
            withBulk(name, action) { action() },
            notify(message) { messages.push(message) }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.removeHeaderWatermark()

    assert.deepEqual(deleted, [1])
    assert.match(messages[0], /已删除 1 个页眉图形/)
})

test('删除分页符：与 COM 一致，不删文本框内的分页符', () => {
    const raw = documentXml(
        paragraph(textRun('正文')) +
        paragraph('<w:r><w:br w:type="page"/></w:r>') +
        paragraph('<w:r><w:txbxContent><w:p><w:r><w:br w:type="page"/></w:r></w:p></w:txbxContent></w:r>') +
        paragraph(textRun('尾段'))
    )
    const env = loadCleanWithXml(raw)

    const result = env.sandbox.GwClean.runBatch(['removePageBreaks'])

    assert.equal(result.viaXml, true)
    assert.equal(env.writes.length, 1)
    assert.equal((env.writes[0].xml.match(/w:type="page"/g) || []).length, 1)
    assert.ok(env.writes[0].xml.indexOf('<w:txbxContent>') >= 0)
})

test('自定义替换：规则按顺序在最新文本上生效', () => {
    const calls = []
    const content = {
        Text: 'A',
        Find: {
            ClearFormatting() { },
            Replacement: { ClearFormatting() { } },
            Execute(findText) {
                calls.push(findText)
                if (findText === 'A') content.Text = 'B'
                else if (findText === 'B') content.Text = 'C'
                return true
            }
        }
    }
    const doc = { Content: content }
    const sandbox = createSandbox({
        GwApi: {
            getSettings() { return { replaceRules: ['A => B', 'B => C'] } },
            getDocument() { return doc },
            getSelection() { return { Type: 1, Characters: { Count: 0 } } },
            hasSelection() { return false },
            withBulk(name, action) { action() },
            notify() { }
        }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    const result = sandbox.GwClean.autoReplace()

    assert.deepEqual(calls, ['A', 'B'])
    assert.equal(result.hits, 2)
    assert.equal(result.total, 2)
    assert.equal(content.Text, 'C')
})

test('标点英转中：跨 run 句点回退 COM 查找', () => {
    const raw = documentXml(
        paragraph('<w:r><w:t>完成</w:t></w:r><w:r><w:t>.</w:t></w:r>')
    )
    const env = loadCleanWithXml(raw, { text: '完成.' })
    const calls = []
    env.doc.Content.Find = {
        ClearFormatting() { },
        Replacement: { ClearFormatting() { } },
        Execute(findText) {
            calls.push(findText)
            if (findText === '([!0-9])\\.([!0-9])') {
                if (env.doc.Content.Text.indexOf('.') < 0) return false
                env.doc.Content.Text = env.doc.Content.Text.replace('.', '。')
                return true
            }
            return false
        }
    }

    env.sandbox.GwClean.punctuationToChinese()

    assert.ok(calls.indexOf('([!0-9])\\.([!0-9])') >= 0)
    assert.equal(env.doc.Content.Text, '完成。')
    assert.equal(env.writes.length, 0)
})

test('标点英转英：跨 run 省略号回退 COM 查找', () => {
    const raw = documentXml(
        paragraph('<w:r><w:t>…</w:t></w:r><w:r><w:t>…</w:t></w:r>')
    )
    const env = loadCleanWithXml(raw, { text: '……' })
    const calls = []
    env.doc.Content.Find = {
        ClearFormatting() { },
        Replacement: { ClearFormatting() { } },
        Execute(findText) {
            calls.push(findText)
            if (findText === '……') {
                env.doc.Content.Text = '...'
                return true
            }
            return false
        }
    }

    env.sandbox.GwClean.punctuationToEnglish()

    assert.ok(calls.indexOf('……') >= 0)
    assert.equal(env.doc.Content.Text, '...')
    assert.equal(env.writes.length, 0)
})

test('批量清理 XML：仅文本类动作传 formatSample 5，结构类与混合传 0', () => {
    const textOnly = loadCleanWithXml(
        documentXml(paragraph(textRun('中文 A'))),
        { }
    )
    const textResult = textOnly.sandbox.GwClean.runBatch(['removeAllSpaces'])
    assert.equal(textResult.viaXml, true)
    assert.equal(textOnly.writes.length, 1)
    assert.equal(textOnly.writes[0].options.formatSample, 5)

    const structural = loadCleanWithXml(
        documentXml(paragraph(textRun('正文')) + paragraph('') + paragraph(textRun('尾段')))
    )
    const structuralResult = structural.sandbox.GwClean.runBatch(['removeEmptyLines'])
    assert.equal(structuralResult.viaXml, true)
    assert.equal(structural.writes.length, 1)
    assert.equal(structural.writes[0].options.formatSample, 0)

    const mixed = loadCleanWithXml(
        documentXml(paragraph(textRun('中文 A')) + paragraph('') + paragraph(textRun('尾段')))
    )
    const mixedResult = mixed.sandbox.GwClean.runBatch(['removeAllSpaces', 'removeEmptyLines'])
    assert.equal(mixedResult.viaXml, true)
    assert.equal(mixed.writes.length, 1)
    assert.equal(mixed.writes[0].options.formatSample, 0)
})

test('删除段前空格：COM 选区模式只处理选区段落', () => {
    const deleted = []
    const selectedParagraph = { Range: { Text: '  选区段落', Start: 10 } }
    const fullDocumentParagraph = { Range: { Text: '  全文段落', Start: 0 } }
    const selection = {
        Type: 1,
        Characters: { Count: 1 },
        Paragraphs: { Count: 1, Item() { return selectedParagraph } }
    }
    const doc = {
        Paragraphs: { Count: 1, Item() { return fullDocumentParagraph } },
        Range(start, end) {
            return {
                Delete() { deleted.push([start, end]) }
            }
        }
    }
    const sandbox = createSandbox({
        GwApi: {
            getDocument() { return doc },
            getSelection() { return selection },
            hasSelection() { return true },
            withBulk(name, action) { action() },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/commands/clean.js')

    sandbox.GwClean.removeParagraphLeadingSpaces()

    assert.deepEqual(deleted, [[10, 12]])
})

test('中英文加空格：COM 定位跳过域代码并识别表格单元格标记', () => {
    function runCase(text, start, end, fields) {
        const inserted = []
        const doc = {
            Content: { Start: start, End: end, Text: text },
            Fields: {
                Count: fields.length,
                Item(index) { return fields[index - 1] }
            },
            Range(rangeStart, rangeEnd) {
                return {
                    set Text(value) { inserted.push([rangeStart, rangeEnd, value]) }
                }
            }
        }
        const sandbox = createSandbox({
            GwApi: {
                getDocument() { return doc },
                getSelection() { return { Type: 1, Characters: { Count: 0 } } },
                hasSelection() { return false },
                withBulk(name, action) { action() },
                perfLog() { }
            }
        })
        loadScript(sandbox, 'js/commands/clean.js')
        sandbox.GwClean.addSpaceBetweenChineseAndLatin()
        return inserted
    }

    // 表格单元格标记 '\r\x07' 两个字符只占一个文档位置，后面的 B 仍在真实位置 13。
    const table = runCase('中A\r\x07B中', 10, 15, [])
    assert.deepEqual(table, [[14, 14, ' '], [11, 11, ' ']])

    // 域代码与域结束符不在 Range.Text 里：结果首字符前的边界要落在域起始符前。
    const field = runCase('前AB中', 0, 9, [
        { Code: { Start: 2, End: 4 }, Result: { Start: 5, End: 7 } }
    ])
    assert.deepEqual(field, [[8, 8, ' '], [1, 1, ' ']])
})
