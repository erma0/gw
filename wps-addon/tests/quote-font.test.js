const test = require('node:test')
const assert = require('node:assert/strict')
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom')
const { createSandbox, loadScript } = require('./helpers/load-addon')

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function documentXml(body) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="' + W + '"><w:body>' + body + '</w:body></w:document>'
}

function loadQuote(raw, apiOverrides) {
    const notes = []
    const undos = []
    const writes = []
    const errors = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '' }
    }
    const api = Object.assign({
        getDocument() { return doc },
        getSelection() { return { Text: '', Start: 0, End: 0 } },
        perfLog() { },
        notify(message) { notes.push(message) },
        withUndo(name, fn) { undos.push(name); return fn() },
        showError(err) { errors.push(err) }
    }, apiOverrides || {})
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: api
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const sessions = []
    const originalOpen = sandbox.GwDocXml.open
    sandbox.GwDocXml.open = function () {
        const session = originalOpen()
        sessions.push(session)
        return session
    }
    sandbox.GwDocXml.write = function (session, expected, options) {
        writes.push({ expected: expected, options: options })
        doc.Content.WordOpenXML = new XMLSerializer().serializeToString(session.documentNode)
        return {}
    }
    loadScript(sandbox, 'js/commands/quote-font.js')
    return {
        sandbox: sandbox,
        doc: doc,
        notes: notes,
        undos: undos,
        writes: writes,
        errors: errors,
        sessions: sessions
    }
}

function runsOf(session) {
    return session.documentNode.getElementsByTagNameNS(W, 'r')
}

function runText(run, name) {
    const list = run.getElementsByTagNameNS(W, name)
    return list.length ? list[0].getAttributeNS(W, 'hint') : null
}

test('引号字体：中文语境 run 补 w:hint="eastAsia"，纯西文 run 不动，二次执行不再写回', () => {
    const raw = documentXml(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="仿宋"/></w:rPr><w:t>“你好”</w:t></w:r></w:p>' +
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="仿宋"/></w:rPr><w:t>Hello</w:t></w:r></w:p>'
    )
    const ctx = loadQuote(raw)
    const count = ctx.sandbox.GwQuoteFont.repair()

    assert.equal(count, 1)
    assert.equal(ctx.writes.length, 1)
    assert.equal(ctx.writes[0].expected, '“你好”\nHello')
    assert.deepEqual(Object.keys(ctx.writes[0].options), [])
    assert.deepEqual(ctx.undos, ['修复引号字体'])
    assert.equal(ctx.notes[0], '已修复 1 个中文引号字体')

    const runs = runsOf(ctx.sessions[0])
    assert.equal(runText(runs[0], 'rFonts'), 'eastAsia')
    assert.equal(runText(runs[1], 'rFonts'), null)

    const second = ctx.sandbox.GwQuoteFont.repair()
    assert.equal(second, 0)
    assert.equal(ctx.writes.length, 1)
    assert.equal(ctx.notes[1], '未发现需要修复的中文引号')
})

test('引号字体：OLE 对象等风险结构回退 COM，逐字符重设原字体名并计数', () => {
    const raw = documentXml(
        '<w:p><w:r><w:t>“你好”</w:t></w:r><w:r><w:object/></w:r></w:p>'
    )
    const fontWrites = []
    const text = '“你好”'
    const doc = {
        Content: { WordOpenXML: raw, Text: text, Start: 0, End: text.length },
        Paragraphs: {
            Count: 1,
            Item() {
                return { Range: { Start: 0, End: text.length, Text: text } }
            }
        },
        Range(start, end) {
            return {
                Font: {
                    get NameFarEast() { return '仿宋' },
                    set NameFarEast(value) { fontWrites.push(['farEast', start, end, value]) },
                    get NameAscii() { return 'Times New Roman' },
                    set NameAscii(value) { fontWrites.push(['ascii', start, end, value]) }
                }
            }
        }
    }
    const ctx = loadQuote('', {
        getDocument() { return doc },
        getSelection() { return { Text: '', Start: 0, End: 0 } }
    })
    // 上面 loadQuote 里 mock doc 的 getDocument 会被覆盖，这里确保 COM 拿到 crafted doc
    const count = ctx.sandbox.GwQuoteFont.repair()

    assert.equal(count, 2)
    assert.equal(fontWrites.length, 4)
    assert.deepEqual(fontWrites.map(function (item) { return item[0] + '@' + item[1] }), ['farEast@0', 'ascii@0', 'farEast@3', 'ascii@3'])
    assert.equal(ctx.notes[0], '已修复 2 处中文引号字体')
    assert.deepEqual(ctx.undos, ['修复引号字体'])
})

test('引号字体：有选区时跳过 XML 路径，只处理选区内的歧义标点', () => {
    const fontWrites = []
    const text = '你好“世界”'
    const doc = {
        Content: { WordOpenXML: '', Text: text, Start: 0, End: text.length },
        Paragraphs: {
            Count: 1,
            Item() {
                return { Range: { Start: 0, End: text.length, Text: text } }
            }
        },
        Range(start, end) {
            return {
                Font: {
                    get NameFarEast() { return '仿宋' },
                    set NameFarEast(value) { fontWrites.push([start, value]) },
                    get NameAscii() { return 'Times New Roman' },
                    set NameAscii(value) { }
                }
            }
        }
    }
    const ctx = loadQuote('', {
        getDocument() { return doc },
        getSelection() { return { Text: '“世界”', Start: 2, End: 6 } }
    })
    const count = ctx.sandbox.GwQuoteFont.repair()
    assert.equal(count, 2)
    assert.deepEqual(fontWrites.map(function (item) { return item[0] }), [2, 5])
    assert.equal(ctx.writes.length, 0)
})

test('引号字体：COM 选区路径只遍历选区段落，不读取全文段落', () => {
    const fontWrites = []
    const text = '你好“世界”'
    const selectionParagraphs = {
        Count: 1,
        Item() { return { Range: { Start: 0, End: text.length, Text: text } } }
    }
    const doc = {
        Content: { Text: text, Start: 0, End: text.length },
        get Paragraphs() { throw new Error('不应读取全文段落') },
        Range(start) {
            return {
                Font: {
                    get NameFarEast() { return '仿宋' },
                    set NameFarEast(value) { fontWrites.push([start, value]) },
                    get NameAscii() { return 'Times New Roman' },
                    set NameAscii(value) { }
                }
            }
        }
    }
    const ctx = loadQuote('', {
        getDocument() { return doc },
        getSelection() {
            return { Text: '“世界”', Start: 2, End: 6, Paragraphs: selectionParagraphs }
        }
    })

    assert.equal(ctx.sandbox.GwQuoteFont.repair(), 2)
    assert.deepEqual(fontWrites.map(function (item) { return item[0] }), [2, 5])
})

test('公共文本判断：区分中文语境与歧义标点', () => {
    const sandbox = createSandbox()
    loadScript(sandbox, 'js/text.js')

    assert.equal(sandbox.GwText.isCjkContext('“你好”'), true)
    assert.equal(sandbox.GwText.isCjkContext('Hello'), false)
    assert.equal(sandbox.GwText.isAmbiguousPunct('“'), true)
    assert.equal(sandbox.GwText.isAmbiguousPunct('，'), false)
})
