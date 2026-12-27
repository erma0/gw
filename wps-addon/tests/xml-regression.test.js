const test = require('node:test')
const assert = require('node:assert/strict')
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom')
const { createSandbox, loadScript } = require('./helpers/load-addon')

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage'

function documentXml(body, withDeclaration) {
    return (withDeclaration === false ? '' : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>') +
        '<w:document xmlns:w="' + W + '" xmlns:w14="' + W14 + '">' +
        '<w:body>' + body + '</w:body></w:document>'
}

function loadDoc(raw) {
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() {
                return { Content: { WordOpenXML: raw, Text: '' } }
            },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    return { xml: sandbox.GwDocXml, session: sandbox.GwDocXml.open() }
}

function p(text, attrs) {
    return '<w:p' + (attrs || '') + '><w:r><w:t>' + text + '</w:t></w:r></w:p>'
}

test('回归矩阵：纯文本段落走快路径且文本可往返', () => {
    const raw = documentXml(p('第一段') + p('第二段'))
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), false)
    assert.equal(xml.fullText(session.documentNode), '第一段\n第二段')
    const result = xml.transformText(session, function (text) {
        return { text: text.replace('第一段', '已替换'), count: 1 }
    })
    assert.equal(result.changes, 1)
    assert.equal(xml.fullText(session.documentNode), '已替换\n第二段')
})

test('回归矩阵：制表位定义与内联文本框不算正文', () => {
    const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
    const a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    const pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
    const raw = documentXml(
        '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="420"/></w:tabs></w:pPr>' +
        '<w:r><w:t>标题</w:t></w:r></w:p>' +
        '<w:p><w:r><w:tab/><w:t>正文</w:t></w:r></w:p>' +
        '<w:p><w:r><w:drawing><wp:inline xmlns:wp="' + wp + '">' +
        '<wps:txbx xmlns:wps="' + wps + '"><w:txbxContent>' + p('框内文字') + '</w:txbxContent></wps:txbx>' +
        '</wp:inline></w:drawing></w:r></w:p>' +
        '<w:p><w:r><w:drawing><wp:inline xmlns:wp="' + wp + '">' +
        '<a:graphic xmlns:a="' + a + '"><pic:pic xmlns:pic="' + pic + '"/></a:graphic>' +
        '</wp:inline></w:drawing></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    // 制表位定义不是正文制表符；文本框不算 "/"；内联图片才算 "/"
    assert.equal(xml.fullText(session.documentNode), '标题\n\t正文\n\n/')
})

test('信函首页：正文二次排版保留首段的机关名称和两组页面定位双线', () => {
    const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    function anchor(index, y, width, body) {
        return '<w:r><w:drawing><wp:anchor xmlns:wp="' + wp + '">' +
            '<wp:positionV relativeFrom="page"><wp:posOffset>' + y + '</wp:posOffset></wp:positionV>' +
            '<wp:extent cx="' + width + '" cy="' + (index ? 33020 : 720090) + '"/>' +
            '<wp:docPr id="' + (index + 1) + '" name="GwLetterFirstPage_' + index + '"/>' +
            (body || '') + '</wp:anchor></w:drawing></w:r>'
    }
    const raw = documentXml('<w:p>' +
        anchor(2, 9926320, 6120130) + anchor(1, 1681480, 6120130) +
        anchor(0, 1036955, 5615940, '<w:txbxContent>' + p('某某科技有限公司') + '</w:txbxContent>') +
        '<w:r><w:t>关于检查工作的函</w:t></w:r></w:p>')
    const { xml, session } = loadDoc(raw)
    const font = { name: '仿宋', size: 16, bold: false, italic: false }
    for (let i = 0; i < 2; i++) {
        const paragraphs = xml.paragraphs(session, true)
        assert.equal(paragraphs.length, 1)
        xml.applyParagraph(paragraphs[0], { paragraph: {} }, font, false, '', false)
        assert.equal(xml.fullText(session.documentNode), '关于检查工作的函')
        const out = xml.serialize(session)
        assert.match(out, /txbxContent><w:p><w:r><w:t>某某科技有限公司/)
        assert.equal((out.match(/name="GwLetterFirstPage_/g) || []).length, 3)
        assert.equal((out.match(/cx="6120130" cy="33020"/g) || []).length, 2)
        assert.match(out, /<wp:posOffset>9926320<\/wp:posOffset>/)
        assert.match(out, /<wp:posOffset>1681480<\/wp:posOffset>/)
    }
})

test('样式施加：不碰文本框内文字和修订删除内容，段落标记同步字体', () => {
    const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    const raw = documentXml(
        '<w:p><w:r><w:t>正文</w:t></w:r>' +
        '<w:r><w:drawing><wp:inline xmlns:wp="' + wp + '"><w:txbxContent>' + p('框内文字') +
        '</w:txbxContent></wp:inline></w:drawing></w:r>' +
        '<w:del w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>已删除</w:delText></w:r></w:del></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    const paragraph = xml.paragraphs(session, true)[0]
    const font = { name: '仿宋', size: 16, bold: false, italic: false }
    xml.applyParagraph(paragraph, { paragraph: {} }, font, false, '', false)
    const out = xml.serialize(session)

    // 正文 run、图形锚点 run（无文字）和段落标记各一处；文本框和修订删除内容保持原样
    assert.equal((out.match(/w:eastAsia="仿宋"/g) || []).length, 3)
    assert.match(out, /txbxContent><w:p><w:r><w:t>框内文字/)
    assert.match(out, /<w:del[^>]*><w:r><w:delText>已删除/)
})

test('样式施加：固定值未填磅数时不擅自写 12 磅', () => {
    const { xml, session } = loadDoc(documentXml(p('正文')))
    const paragraph = xml.paragraphs(session, true)[0]
    xml.applyParagraph(paragraph, { paragraph: { lineSpacingRule: 4 } }, null, true, '', false)
    const out = xml.serialize(session)
    assert.match(out, /w:lineRule="exact"/)
    assert.ok(!/w:line="240"/.test(out), '固定值缺省时不能写 240')
})

test('段落级改写：同一 run 内替换保留格式', () => {
    const raw = documentXml(
        '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>（1）</w:t></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    const result = xml.rewriteRuns(session, function () {
        return [{ start: 0, end: 3, text: '①' }]
    })
    assert.equal(result.crossRun, false)
    assert.equal(result.count, 1)
    assert.equal(xml.fullText(session.documentNode), '①')
    assert.match(xml.serialize(session), /<w:b\/>/)
})

test('段落级改写：run 边界插入空格并保留空格', () => {
    const raw = documentXml(
        '<w:p><w:r><w:t>中</w:t></w:r><w:r><w:t>A</w:t></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    const result = xml.rewriteRuns(session, function () {
        return [{ start: 1, end: 1, text: ' ' }]
    })
    assert.equal(result.crossRun, false)
    assert.equal(xml.fullText(session.documentNode), '中 A')
    assert.match(xml.serialize(session), /xml:space="preserve"/)
})

test('段落级改写：跨 run 的替换整体回退', () => {
    const raw = documentXml(
        '<w:p><w:r><w:t>（1</w:t></w:r><w:r><w:t>）</w:t></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    const before = xml.serialize(session)
    const result = xml.rewriteRuns(session, function () {
        return [{ start: 0, end: 4, text: '①' }]
    })
    assert.equal(result.crossRun, true)
    assert.equal(result.changes, 0)
    assert.equal(xml.fullText(session.documentNode), '（1）')
    assert.equal(xml.serialize(session), before)
})

test('回归矩阵：w14:paraId/textId 不触发风险且序列化保留', () => {
    const raw = documentXml(
        p('第一段', ' w14:paraId="12345678" w14:textId="9ABCDEF0"') +
        p('第二段', ' w14:paraId="87654321" w14:textId="0FEDCBA9"')
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), false)
    const serialized = xml.serialize(session)
    assert.match(serialized, /w14:paraId="12345678"/)
    assert.match(serialized, /w14:textId="9ABCDEF0"/)
    xml.transformText(session, function (text) {
        return { text: text.replace('第二段', '第二段改'), count: 1 }
    })
    assert.match(xml.serialize(session), /w14:paraId="12345678"/)
})

test('回归矩阵：表格段落只在 includeTables 时进入段落列表', () => {
    const raw = documentXml(
        '<w:tbl><w:tblPr/><w:tblGrid/>' +
        '<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>' + p('合并单元格') + '</w:tc></w:tr>' +
        '<w:tr><w:tc>' + p('普通单元格') + '</w:tc></w:tr>' +
        '</w:tbl>' + p('表格后正文')
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), false)
    assert.equal(xml.paragraphs(session, false).length, 1)
    assert.equal(xml.paragraphs(session, true).length, 3)
    assert.match(xml.serialize(session), /gridSpan w:val="2"/)
    xml.transformText(session, function (text) {
        return { text: text.replace('合并单元格', '合并单元格改'), count: 1 }
    })
    assert.equal(xml.fullText(session.documentNode).indexOf('合并单元格改') >= 0, true)
})

test('回归矩阵：内容控件不触发风险且文本可变换', () => {
    const raw = documentXml(
        '<w:sdt><w:sdtPr/><w:sdtContent>' + p('控件内文字') + '</w:sdtContent></w:sdt>' +
        p('正文')
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), false)
    const result = xml.transformText(session, function (text) {
        return { text: text.replace('控件内文字', '控件内文字改'), count: 1 }
    })
    assert.equal(result.changes, 1)
    assert.equal(xml.fullText(session.documentNode).indexOf('控件内文字改') >= 0, true)
})

test('回归矩阵：批注范围触发风险并回退', () => {
    const raw = documentXml(
        '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>批注文字</w:t></w:r>' +
        '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), true)
})

test('回归矩阵：修订标记触发风险并回退', () => {
    const raw = documentXml(
        '<w:p><w:ins w:id="1" w:author="测试"><w:r><w:t>插入的文字</w:t></w:r></w:ins>' +
        '<w:del w:id="2" w:author="测试"><w:r><w:delText>删除的文字</w:delText></w:r></w:del></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), true)
})

test('回归矩阵：域代码触发风险并回退', () => {
    const raw = documentXml(
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
        '<w:r><w:instrText> PAGE </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
        '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), true)
})

test('回归矩阵：图形/图片触发风险并回退', () => {
    const raw = documentXml(
        '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        '<wp:extent cx="100" cy="100"/></wp:inline></w:drawing></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), true)
})

test('回归矩阵：文本框内部段落不进入列表，也不参与全文文本', () => {
    const raw = documentXml(
        '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        '<w:txbxContent>' + p('框内文字') + '</w:txbxContent>' +
        '</wp:inline></w:drawing></w:r><w:r><w:t>框外文字</w:t></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), true)
    const paras = xml.paragraphs(session, true)
    assert.equal(paras.length, 1)
    assert.equal(xml.fullText(session.documentNode).indexOf('框内文字'), -1)
})

test('回归矩阵：标题自动编号被识别，普通段落不误判', () => {
    const numbered = '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
        '<w:r><w:t>自动编号标题</w:t></w:r></w:p>'
    const converted = '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr>' +
        '<w:r><w:t>一、已转文字的标题</w:t></w:r></w:p>'
    const raw = documentXml(numbered + p('普通段落') + converted)
    const { xml, session } = loadDoc(raw)
    const paragraphs = xml.paragraphs(session, true)
    assert.equal(xml.hasNumbering(paragraphs[0]), true)
    assert.equal(xml.hasNumbering(paragraphs[1]), false)
    assert.equal(xml.hasNumbering(paragraphs[2]), false, 'WPS 编号转文字留下的 numId=0 不算自动编号')
})

test('回归矩阵：开启自动编号且标题是文字序号时回退 COM 重排', async () => {
    const raw = documentXml(p('关于印发安全生产责任清单的通知') + p('一、目的') + p('正文内容。'))
    const texts = ['关于印发安全生产责任清单的通知', '一、目的', '正文内容。']
    const paragraphs = texts.map(function (text) {
        return {
            Range: {
                Text: text + '\r',
                Information() { return 0 },
                ListFormat: { ListString: '', RemoveNumbers() { } },
                InlineShapes: { Count: 0 },
                Font: {},
                ParagraphFormat: {}
            },
            Format: { SpaceBefore: 0, SpaceAfter: 0, LineUnitBefore: 0, LineUnitAfter: 0, SpaceBeforeAuto: 0, SpaceAfterAuto: 0 },
            Style: { NameLocal: '正文' }
        }
    })
    const headingCalls = []
    const doc = {
        Content: { WordOpenXML: raw, Text: '', Start: 0, End: 100, InsertXML() { } },
        Paragraphs: { Count: paragraphs.length, Item(index) { return paragraphs[index - 1] } }
    }
    const settings = {
        fonts: {
            title: { name: '方正小标宋简体', size: 22 },
            title1: { name: '黑体', size: 16 },
            title2: { name: '楷体', size: 16 },
            title3: { name: '仿宋', size: 16 },
            title4: { name: '仿宋', size: 16 },
            body: { name: '仿宋', size: 16 }
        },
        rules: [],
        rulesVersion: 3,
        rulesIncludeTables: false,
        rulesAutoNumber: true,
        general: { latinFont: 'Times New Roman' }
    }
    const selection = { Characters: { Count: 0 }, Start: 0, End: 0, Text: '' }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwSettings: {
            get() { return settings },
            save(next) { return next }
        },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getSelection() { return selection },
            getDocument() { return doc },
            getApp() { return { ScreenUpdating: true } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            withUndoAsync(name, action) { return action() },
            withBulk(name, action) { action() },
            applyPageSetup() { },
            perfLog() { },
            setRangeFont(font, value) {
                font.Name = value.name
                font.Size = value.size
            }
        },
        GwHeading: {
            parseManual(text) {
                return /^[一二三四五六七八九十百零〇两]+、/.test(text) ? { level: 1 } : null
            },
            applyToRange(range, level) {
                headingCalls.push({ text: range.Text.replace(/\r$/, ''), level: level })
            },
            syncAutoNumberFont() { }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/rules.js')

    const result = await sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, undefined, '文字序号需要转自动编号时不能走 XML 快路径写完')
    assert.deepEqual(headingCalls, [{ text: '一、目的', level: 1 }])
    assert.equal(paragraphs[2].CharacterUnitFirstLineIndent, 2)
})

test('回归矩阵：包模式下只改 document.xml，页眉部件保持原样', () => {
    const raw = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<pkg:package xmlns:pkg="' + PKG + '">' +
        '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
        '<pkg:xmlData>' + documentXml(p('正文'), false) + '</pkg:xmlData></pkg:part>' +
        '<pkg:part pkg:name="/word/header1.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml">' +
        '<pkg:xmlData><w:hdr xmlns:w="' + W + '">' + p('页眉文字') + '</w:hdr></pkg:xmlData></pkg:part>' +
        '</pkg:package>'
    const { xml, session } = loadDoc(raw)
    assert.equal(session.packageMode, true)
    assert.equal(xml.fullText(session.documentNode), '正文')
    xml.transformText(session, function (text) {
        return { text: text.replace('正文', '正文改'), count: 1 }
    })
    const serialized = xml.serialize(session)
    assert.match(serialized, /页眉文字/)
    assert.match(serialized, /正文改/)
})

test('P1.1 包模式只解析 document 部件，序列化回填整包', () => {
    const raw = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<pkg:package xmlns:pkg="' + PKG + '">' +
        '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
        '<pkg:xmlData>' + documentXml(p('正文'), false) + '</pkg:xmlData></pkg:part>' +
        '<pkg:part pkg:name="/word/header1.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml">' +
        '<pkg:xmlData><w:hdr xmlns:w="' + W + '">' + p('页眉文字') + '</w:hdr></pkg:xmlData></pkg:part>' +
        '</pkg:package>'
    const doc = { Content: { WordOpenXML: raw, Text: '正文\r' } }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const xml = sandbox.GwDocXml
    const session = xml.open({ documentOnly: true })

    assert.equal(session.packageMode, true)
    assert.equal(session.documentOnly, true)
    assert.equal(session.parseMode, 'document')
    assert.equal(session.pkgDoc, null)
    assert.equal(xml.fullText(session.documentNode), '正文')
    xml.transformText(session, function (text) {
        return { text: text.replace('正文', '正文改'), count: 1 }
    })
    const serialized = xml.serialize(session)
    assert.match(serialized, /^<\?xml/)
    assert.match(serialized, /pkg:package/)
    assert.match(serialized, /正文改/)
    assert.match(serialized, /页眉文字/)
    assert.doesNotMatch(serialized, /<pkg:xmlData><w:document[^>]*><w:body><w:p><w:r><w:t>正文<\/w:t>/)
})

test('P1.1 documentOnly 同步切出 styles 并支持跳过统计快照', () => {
    const raw = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<pkg:package xmlns:pkg="' + PKG + '">' +
        '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
        '<pkg:xmlData>' + documentXml(
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>标题</w:t></w:r></w:p>',
            false
        ) + '</pkg:xmlData></pkg:part>' +
        '<pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">' +
        '<pkg:xmlData><w:styles xmlns:w="' + W + '">' +
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>' +
        '</w:styles></pkg:xmlData></pkg:part>' +
        '<pkg:part pkg:name="/word/media/image1.png" pkg:contentType="image/png">' +
        '<pkg:binaryData>' + 'A'.repeat(200000) + '</pkg:binaryData></pkg:part>' +
        '</pkg:package>'
    const doc = { Content: { WordOpenXML: raw, Text: '' } }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const xml = sandbox.GwDocXml
    const session = xml.open({ documentOnly: true, skipStats: true })

    assert.equal(session.pkgDoc, null)
    assert.equal(session.textBefore, '')
    assert.equal(session.paragraphsBefore, 0)
    const info = xml.getStyleInfo(session)
    assert.equal(info.available, true)
    assert.equal(info.styles.Heading1.outlineLevel, 1)
    const paragraph = session.documentNode.getElementsByTagNameNS(W, 'p')[0]
    assert.equal(xml.effectiveOutlineLevel(session, paragraph, info), 1)
    const serialized = xml.serialize(session)
    assert.match(serialized, /<w:styles/)
    assert.match(serialized, /A{1000}/)
})

test('回归矩阵：分节符不触发风险，序列化保留 sectPr', () => {
    const raw = documentXml(
        p('第一节') +
        '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>' +
        p('第二节')
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), false)
    assert.match(xml.serialize(session), /sectPr/)
    assert.equal(xml.paragraphs(session, true).length, 3)
})

test('回归矩阵：书签不触发风险，文本变换后书签仍在', () => {
    const raw = documentXml(
        '<w:p><w:bookmarkStart w:id="0" w:name="锚点"/><w:r><w:t>书签文字</w:t></w:r>' +
        '<w:bookmarkEnd w:id="0"/></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), false)
    xml.transformText(session, function (text) {
        return { text: text.replace('书签文字', '书签文字改'), count: 1 }
    })
    const serialized = xml.serialize(session)
    assert.match(serialized, /bookmarkStart/)
    assert.match(serialized, /书签文字改/)
})

test('回归矩阵：超链接节点不触发风险，文本变换保留链接容器', () => {
    const raw = documentXml(
        '<w:p><w:hyperlink w:anchor="目标"><w:r><w:t>链接文字</w:t></w:r></w:hyperlink></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), false)
    xml.transformText(session, function (text) {
        return { text: text.replace('链接文字', '链接文字改'), count: 1 }
    })
    const serialized = xml.serialize(session)
    assert.match(serialized, /w:hyperlink/)
    assert.match(serialized, /链接文字改/)
})

test('回归矩阵：批注、修订、域、图形混合时整体回退', () => {
    const raw = documentXml(
        '<w:p><w:commentRangeStart w:id="0"/><w:ins w:id="1" w:author="测试"><w:r><w:t>修订</w:t></w:r></w:ins>' +
        '<w:r><w:instrText> PAGE </w:instrText></w:r>' +
        '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        '<wp:extent cx="100" cy="100"/></wp:inline></w:drawing></w:r>' +
        '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), true)
})

test('回归矩阵：图片与批注可以放行，修订和域仍需显式选项', () => {
    const raw = documentXml(
        '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>批注文字</w:t></w:r>' +
        '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        '<wp:extent cx="100" cy="100"/></wp:inline></w:drawing></w:r>' +
        '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session, { allowComments: true, allowDrawings: true }), false)
    assert.equal(xml.hasRiskyMarkup(session, { allowComments: true }), true)
})

test('回归矩阵：修订、域、图形、批注全部放行时不再触发风险', () => {
    const raw = documentXml(
        '<w:p><w:commentRangeStart w:id="0"/><w:ins w:id="1" w:author="测试"><w:r><w:t>修订</w:t></w:r></w:ins>' +
        '<w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:r>' +
        '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        '<wp:extent cx="100" cy="100"/></wp:inline></w:drawing></w:r>' +
        '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session, {
        allowRevisions: true,
        allowComments: true,
        allowFields: true,
        allowDrawings: true
    }), false)
})

test('回归矩阵：文本变换跳过修订、简单域和文本框内文字', () => {
    const raw = documentXml(
        '<w:p><w:ins w:id="1" w:author="测试"><w:r><w:t>修订文字</w:t></w:r></w:ins>' +
        '<w:fldSimple w:instr=" PAGE "><w:r><w:t>域结果</w:t></w:r></w:fldSimple>' +
        '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        '<w:txbxContent>' + p('框内文字') + '</w:txbxContent></wp:inline></w:drawing></w:r>' +
        '<w:r><w:t>正文文字</w:t></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    const result = xml.transformText(session, function (text) {
        return { text: text.replace('文字', '文字改'), count: 1 }
    })
    assert.equal(result.changes, 1)
    const serialized = xml.serialize(session)
    assert.match(serialized, /修订文字/)
    assert.match(serialized, /域结果/)
    assert.match(serialized, /框内文字/)
    assert.match(serialized, /正文文字改/)
})

test('回归矩阵：OLE 对象默认不放行，需显式 allowObjects', () => {
    const raw = documentXml(
        '<w:p><w:r><w:object><w:embedSysData/></w:object></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.hasRiskyMarkup(session), true)
    assert.equal(xml.hasRiskyMarkup(session, { allowObjects: true }), false)
})

test('回归矩阵：识别目录/交叉引用/题注域，普通 PAGE 域不算复杂域', () => {
    const raw = documentXml(
        '<w:p><w:r><w:instrText> TOC \\o "1-3" \\h </w:instrText></w:r>' +
        '<w:r><w:instrText> PAGE </w:instrText></w:r>' +
        '<w:r><w:instrText> PAGEREF _Ref123 \\h </w:instrText></w:r>' +
        '<w:fldSimple w:instr=" REF _Ref123 \\h "><w:r><w:t>引用结果</w:t></w:r></w:fldSimple>' +
        '<w:r><w:instrText> SEQ 图 </w:instrText></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.complexFieldTypes(session).sort().join(','), 'PAGEREF,REF,SEQ,TOC')
})

test('段前段后距：规则磅值按 1/20 磅写入 XML', () => {
    const raw = documentXml(p('正文'))
    const { xml, session } = loadDoc(raw)
    const paragraph = xml.paragraphs(session, true)[0]
    xml.applyParagraph(paragraph, {
        paragraph: { spaceBefore: 6, spaceAfter: 3 }
    }, null, true, '', false)
    const serialized = xml.serialize(session)
    assert.match(serialized, /<w:spacing[^>]*w:before="120"/)
    assert.match(serialized, /<w:spacing[^>]*w:after="60"/)
})

test('行距：单倍/1.5 倍/两倍未给行距值时按 240/360/480 写入，固定值按磅换算', () => {
    // 属性顺序不固定，用前瞻断言同一 spacing 节点上的两个属性
    function spacing(line, rule) {
        return new RegExp('<w:spacing(?=[^>]*w:line="' + line + '")(?=[^>]*w:lineRule="' + rule + '")[^>]*/>')
    }
    const rules = [
        [{ lineSpacingRule: 0 }, spacing(240, 'auto')],
        [{ lineSpacingRule: 1 }, spacing(360, 'auto')],
        [{ lineSpacingRule: 2 }, spacing(480, 'auto')],
        [{ lineSpacingRule: 4, lineSpacing: 28 }, spacing(560, 'exact')]
    ]
    rules.forEach(function (item) {
        const { xml, session } = loadDoc(documentXml(p('正文')))
        const paragraph = xml.paragraphs(session, true)[0]
        xml.applyParagraph(paragraph, { paragraph: item[0] }, null, true, '', false)
        assert.match(xml.serialize(session), item[1])
    })
})

test('零变化：同一规则二次施加不改 DOM、返回 false', () => {
    const raw = documentXml(p('正文') + p('第二段'))
    const { xml, session } = loadDoc(raw)
    const rule = {
        paragraph: { alignment: 3, firstLineIndent: 2, spaceBefore: 0, spaceAfter: 0, outlineLevel: 10 }
    }
    const font = { name: '仿宋_GB2312', size: 16, bold: false, italic: false }
    const paragraphs = xml.paragraphs(session, true)
    const first = xml.applyParagraph(paragraphs[0], rule, font, false, '', false)
    assert.equal(first, true)
    const afterFirst = xml.serialize(session)
    const second = xml.applyParagraph(paragraphs[0], rule, font, false, '', false)
    assert.equal(second, false)
    assert.equal(xml.serialize(session), afterFirst)
})

test('写回文本口径：表格单元格、软换行、分页符与 COM 文本归一', () => {
    const { xml } = loadDoc(documentXml(p('正文')))
    assert.equal(
        xml.normalizeText('第一段\r第二段\r\u0007单元格\r\v换行\f分页\u2011连字符\r'),
        '第一段\n第二段\n单元格\n\n换行\n分页-连字符'
    )
})

test('零变化跳写回：dirty=false 且显式要求时不再调用 InsertXML', () => {
    const raw = documentXml(p('正文'))
    const calls = []
    const doc = {
        Paragraphs: { Count: 1, Item() { return { Range: { Text: '正文\r' } } } },
        Content: {
            Text: '正文\r',
            WordOpenXML: raw,
            InsertXML(xml) { calls.push(xml) }
        },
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
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const session = sandbox.GwDocXml.open()
    const result = sandbox.GwDocXml.write(session, '正文', { skipIfUnchanged: true })
    assert.equal(result.skipped, true)
    assert.equal(calls.length, 0)
})

function makeDoc(raw, options) {
    const settings = options || {}
    let count = settings.count || 1
    const paragraphs = settings.paragraphs || []
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: settings.text || '',
            InsertXML(xml) {
                settings.inserts = (settings.inserts || 0) + 1
                this.WordOpenXML = xml
                if (settings.insert) settings.insert(doc)
            }
        },
        Paragraphs: {
            get Count() { return count },
            Item(index) { return paragraphs[index - 1] }
        },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: settings.inlineShapes || 0 }, Shapes: { Count: 0 },
        Tables: { Count: settings.tables || 0 }, Bookmarks: { Count: 0 },
        Hyperlinks: { Count: 0 }, Sections: { Count: settings.sections || 1 },
        Undo() { }
    }
    doc._setCount = function (value) { count = value }
    doc._paragraphs = paragraphs
    return doc
}

test('写回：按 DOM 段落差删掉 InsertXML 补出的尾段', () => {
    const raw = documentXml(p('正文') + p('第二段'))
    const paragraphs = [
        { Range: { Text: '正文\r', InlineShapes: { Count: 0 } } },
        { Range: { Text: '第二段\r', InlineShapes: { Count: 0 } } }
    ]
    const doc = makeDoc(raw, {
        count: 2,
        text: '正文\r第二段\r',
        paragraphs: paragraphs,
        insert(doc) {
            doc._setCount(3)
            doc._paragraphs.push({
                Range: {
                    Text: '\r',
                    InlineShapes: { Count: 0 },
                    Delete() {
                        doc._setCount(2)
                        doc._paragraphs.pop()
                        doc.Content.Text = '正文\r第二段\r'
                    }
                }
            })
            doc.Content.Text = '正文\r第二段\r\r'
        }
    })
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const session = sandbox.GwDocXml.open()
    const result = sandbox.GwDocXml.write(session)

    assert.equal(result.expectedParagraphs, 2)
    assert.equal(result.afterCount, 2)
    assert.equal(doc.Content.Text, '正文\r第二段\r')
    assert.equal(doc._paragraphs.length, 2)
})

test('写回：撤销无法恢复原文档时抛 fatal，禁止上层回退旧路径', () => {
    const raw = documentXml(p('正文'))
    const doc = makeDoc(raw, {
        count: 1,
        text: '正文\r',
        paragraphs: [{ Range: { Text: '正文\r' } }],
        insert(doc) { doc.Content.Text = '破坏\r' }
    })
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const session = sandbox.GwDocXml.open()
    let error = null
    try {
        sandbox.GwDocXml.write(session, '正文')
    } catch (e) {
        error = e
    }
    assert.ok(error)
    assert.equal(error.fatal, true)
    assert.match(error.message, /撤销未能恢复原文档/)
    assert.equal(sandbox.GwDocXml.isFatalError(error), true)
})

test('写回：表格文档的段落数与文本按 WPS 行末段落口径对齐', () => {
    const raw = documentXml(
        p('前') +
        '<w:tbl><w:tr><w:tc>' + p('单元格') + '</w:tc></w:tr></w:tbl>' +
        p('后')
    )
    // 真机口径：DOM 3 段 + 1 行 = Paragraphs.Count 4，行末段落文本为 \r\u0007
    const doc = makeDoc(raw, {
        count: 4,
        text: '前\r单元格\r\u0007\r\u0007后\r',
        tables: 1,
        paragraphs: [
            { Range: { Text: '前\r' } },
            { Range: { Text: '单元格\r\u0007' } },
            { Range: { Text: '\r\u0007' } },
            { Range: { Text: '后\r' } }
        ]
    })
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const session = sandbox.GwDocXml.open()

    assert.equal(session.paragraphsBefore, 4, 'DOM 3 段 + 1 个行末段落')
    assert.equal(sandbox.GwDocXml.modelParagraphCount(session.documentNode), 4)
    const result = sandbox.GwDocXml.write(session, sandbox.GwDocXml.fullText(session.documentNode))

    assert.equal(result.textMatch, 'exact', '整篇文本口径已对齐，不再依赖段落兜底')
    assert.equal(result.expectedParagraphs, 4)
    assert.equal(result.afterCount, 4)
})

test('写回：嵌套表格按行末段落逐层计数，与外层表格不重复', () => {
    const raw = documentXml(
        p('前') +
        '<w:tbl><w:tr><w:tc>' + p('外层A') + '</w:tc><w:tc>' +
            '<w:tbl><w:tr><w:tc>' + p('内层1') + '</w:tc></w:tr>' +
            '<w:tr><w:tc>' + p('内层2') + '</w:tc></w:tr></w:tbl>' +
            p('') +
        '</w:tc></w:tr></w:tbl>' +
        p('后')
    )
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return { Content: { WordOpenXML: raw, Text: '' } } },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const session = sandbox.GwDocXml.open()
    const doc = session.documentNode

    // DOM 6 段（前、外层A、内层1、内层2、单元格收尾空段、后）+ 3 个行末段落
    assert.equal(sandbox.GwDocXml.modelParagraphCount(doc), 9)
    const stream = sandbox.GwDocXml.paragraphStream(doc, true)
    assert.equal(stream.length, 9)
    // 段落流由沙箱内创建，用宿主 realm 重新收集，避免跨 realm 数组比较
    const marks = Array.from(stream, function (node) {
        return node === null ? '|' : sandbox.GwDocXml.paragraphText(node)
    })
    assert.deepEqual(marks, ['前', '外层A', '内层1', '|', '内层2', '|', '', '|', '后'],
        '内层每行、外层行末各占一个占位，空段落不被当成行末')
})

function writeFixture(doc) {
    const sandbox = createSandbox({ DOMParser, XMLSerializer, GwApi: { getDocument() { return doc } } })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const xml = sandbox.GwDocXml
    const session = xml.open()
    return options => xml.write(session, undefined, options)
}

test('写回：模拟宿主丢失旧式图形、对象或格式修订，文本相同仍须撤销', () => {
    for (const [markup, lost] of [
        ['<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape><v:imagedata/></v:shape></w:pict>', '<v:imagedata/>'],
        ['<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape/></w:pict>', '<v:shape/>'],
        ['<w:object/>', '<w:object/>'],
        ['<w:rPr><w:rPrChange w:id="2"><w:rPr/></w:rPrChange></w:rPr>', '<w:rPrChange w:id="2"><w:rPr/></w:rPrChange>']
    ]) {
        const raw = documentXml('<w:p><w:r>' + markup + '<w:t>正文</w:t></w:r></w:p>')
        const doc = makeDoc(raw, { text: '正文\r', insert(doc) { doc.Content.WordOpenXML = raw.replace(lost, '') } })
        let undone = false
        doc.Undo = function () { undone = true; doc.Content.WordOpenXML = raw }
        assert.throws(() => writeFixture(doc)({ allowTrackChanges: true }), /结构校验不一致/)
        assert.equal(undone, true, lost)
    }
})

test('写回：基线决定统计来源，写后 XML 短暂不可读时重试，持续不可读时禁止静默通过', () => {
    const raw = documentXml(p('正文'))
    for (const mode of ['com', 'retry', 'failed']) {
        let reads = 0
        let undone = 0
        const doc = makeDoc(raw, { text: '正文\r' })
        Object.defineProperty(doc.Content, 'WordOpenXML', {
            get() {
                reads++
                if ((mode === 'com' && reads === 2) || (mode === 'retry' && reads === 3) ||
                    (mode === 'failed' && reads >= 3 && !undone)) throw Error('暂不可读')
                return raw
            },
            set() {}
        })
        doc.Undo = function () { undone++ }
        const write = writeFixture(doc)
        if (mode === 'failed') {
            assert.throws(() => write(), /无法读取结构快照/)
            assert.equal(undone, 1)
        } else {
            assert.equal(write().structure.source, mode === 'com' ? 'com' : 'xml')
            assert.equal(undone, 0)
        }
    }
})

test('写回：文字清理抽样保护粗斜体和段间距', () => {
    for (const key of ['Bold', 'Italic', 'SpaceBefore', 'SpaceAfter']) {
        const props = { [key]: 0 }
        const doc = makeDoc(documentXml(p('正文')), {
            paragraphs: [{ Range: { Font: props }, Format: props }],
            insert() { props[key] = 1 }
        })
        doc.Undo = function () { props[key] = 0 }
        assert.throws(() => writeFixture(doc)({ formatSample: 5 }), /格式抽样不一致/)
        assert.equal(props[key], 0)
    }
})

test('写回：格式抽样不一致且撤销无效时抛 fatal', () => {
    const raw = documentXml(p('正文'))
    const font = { Name: '仿宋', NameFarEast: '仿宋', Size: 16, Bold: 0, Italic: 0 }
    const paragraph = {
        Range: {
            Text: '正文\r',
            Font: font,
            Percent: 100,
            Format: { Alignment: 0, SpaceBefore: 0, SpaceAfter: 0, FirstLineIndent: 0 }
        }
    }
    const doc = makeDoc(raw, {
        count: 1,
        text: '正文\r',
        paragraphs: [paragraph],
        insert() { font.Name = '黑体' }
    })
    paragraph.OutlineLevel = 10
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const session = sandbox.GwDocXml.open()
    let error = null
    try {
        sandbox.GwDocXml.write(session, undefined, { formatSample: 1 })
    } catch (e) {
        error = e
    }
    assert.ok(error)
    assert.equal(error.fatal, true)
    assert.match(error.message, /撤销未能恢复原文档/)
})

test('格式抽样：普通文档 5 段，超过 800 段的大文档封顶首/中/尾 3 段', () => {
    const sandbox = createSandbox({})
    loadScript(sandbox, 'js/docxml.js')
    function makeParagraph() {
        return {
            Format: { Alignment: 3, SpaceBefore: 0, SpaceAfter: 0, FirstLineIndent: 2 },
            Range: {
                Font: { Name: '仿宋', NameFarEast: '仿宋', Size: 16, Bold: 0, Italic: 0 }
            },
            OutlineLevel: 10
        }
    }
    function makeDoc(total) {
        const paragraphs = []
        for (let i = 0; i < total; i++) paragraphs.push(makeParagraph())
        return { Paragraphs: { Count: total, Item(index) { return paragraphs[index - 1] } } }
    }

    const small = sandbox.GwDocXml.captureFormatSample(makeDoc(20), 5)
    assert.equal(small.length, 5, '普通文档仍抽 5 段')
    assert.deepEqual(Array.from(small[0].font), ['仿宋', '仿宋', 16, 0, 0])
    assert.deepEqual(Array.from(small[0].paragraph), [3, 2, 10, 0, 0])

    const big = sandbox.GwDocXml.captureFormatSample(makeDoc(1000), 5)
    assert.deepEqual(Array.from(big, function (item) { return item.index }), [1, 501, 1000])
})

test('字体替换：eastAsia 精确匹配才改，其他属性和格式变更历史不动', () => {
    const raw = documentXml(
        '<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋_GB2312"/></w:rPr></w:pPr>' +
        '<w:r><w:rPr><w:rFonts w:eastAsia="仿宋_GB2312" w:hAnsi="仿宋_GB2312"/></w:rPr><w:t>旧字体</w:t></w:r></w:p>' +
        '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="楷体"/></w:rPr><w:t>别的字体</w:t></w:r></w:p>' +
        '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="仿宋"/><w:rPrChange w:id="1" w:author="a"><w:rPr>' +
        '<w:rFonts w:eastAsia="仿宋_GB2312"/></w:rPr></w:rPrChange></w:rPr><w:t>历史</w:t></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    const result = xml.remapFonts(session, { eastAsiaFrom: '仿宋_GB2312', eastAsiaTo: '仿宋' })

    assert.equal(result.fonts, 2, '正文 run 和段落标记各一处')
    assert.equal(session.dirty, true)
    const out = xml.serialize(session)
    assert.match(out, /w:ascii="Times New Roman"/, 'ascii 不受影响')
    assert.match(out, /w:eastAsia="楷体"/, '非目标字体不动')
    assert.match(out, /w:rPrChange[^>]*><w:rPr><w:rFonts w:eastAsia="仿宋_GB2312"/, '格式变更历史保留原值')
    assert.equal((out.match(/w:eastAsia="仿宋_GB2312"/g) || []).length, 1, '只剩历史里的那一处')
})

test('字体替换：西文模式只给含字母数字的 run 加 ascii/hAnsi，中文 run 不动', () => {
    const raw = documentXml(
        '<w:p><w:r><w:t>纯中文</w:t></w:r></w:p>' +
        '<w:p><w:r><w:t>中文abc123</w:t></w:r></w:p>' +
        '<w:p><w:r><w:rPr><w:b w:val="1"/></w:rPr><w:t>含数字 2026</w:t></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    const result = xml.remapFonts(session, { charPattern: '[A-Za-z0-9]', asciiTo: 'Times New Roman' })

    assert.equal(result.runs, 2)
    assert.equal(session.dirty, true)
    const out = xml.serialize(session)
    assert.equal((out.match(/w:ascii="Times New Roman"/g) || []).length, 2)
    assert.match(out, /<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:hint="eastAsia"\/><w:b w:val="1"\/><\/w:rPr>/,
        'rFonts 排在 b 前面，原有加粗保留')
    assert.match(out, /<w:p><w:r><w:t>纯中文<\/w:t><\/w:r><\/w:p>/, '中文 run 不产生 rPr')
})

test('字体替换：没有匹配时不算改动，零变化可跳过写回', () => {
    const raw = documentXml('<w:p><w:r><w:t>纯中文</w:t></w:r></w:p>')
    const { xml, session } = loadDoc(raw)
    const result = xml.remapFonts(session, { charPattern: '[A-Za-z0-9]', asciiTo: 'Times New Roman' })
    assert.equal(result.runs, 0)
    assert.equal(session.dirty, false)

    const eastAsia = xml.remapFonts(session, { eastAsiaFrom: '仿宋_GB2312', eastAsiaTo: '仿宋' })
    assert.equal(eastAsia.fonts, 0)
    assert.equal(session.dirty, false)
})

test('rPr 子元素按规范排序，rFonts 不会落到 sz 之后', () => {
    const raw = documentXml(
        '<w:p><w:r><w:rPr><w:i w:val="0"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>' +
        '<w:t>中文abc</w:t></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    xml.remapFonts(session, { charPattern: '[A-Za-z0-9]', asciiTo: 'Times New Roman' })

    const out = xml.serialize(session)
    assert.match(out,
        /<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:hint="eastAsia"\/><w:i w:val="0"\/><w:sz w:val="32"\/><w:szCs w:val="32"\/><\/w:rPr>/,
        'rFonts、i、sz、szCs 依次排列')
})

test('样式施加：中文引号所在 run 补 w:hint="eastAsia"，二次施加不重复改动', () => {
    const raw = documentXml('<w:p><w:r><w:t>“正文”abc</w:t></w:r></w:p>')
    const { xml, session } = loadDoc(raw)
    const paragraph = xml.paragraphs(session, true)[0]
    const font = { name: '仿宋', size: 16, bold: false, italic: false }
    const latin = 'Times New Roman'

    assert.equal(xml.applyParagraph(paragraph, { paragraph: {} }, font, false, latin, false), true)
    const out = xml.serialize(session)
    assert.match(out,
        /<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="仿宋" w:cs="Times New Roman" w:hint="eastAsia"\/>/,
        'run 带 hint，引号按 eastAsia 字体渲染')
    assert.equal((out.match(/w:hint="eastAsia"/g) || []).length, 2, 'run 与段落标记各一处')

    const before = xml.serialize(session)
    assert.equal(xml.applyParagraph(paragraph, { paragraph: {} }, font, false, latin, false), false,
        '提示位已匹配时判定为无变化')
    assert.equal(xml.serialize(session), before)
})

test('字体替换：eastAsia 替换命中节点同时补 hint，未命中节点不动', () => {
    const raw = documentXml(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋_GB2312"/></w:rPr><w:t>“旧字体”</w:t></w:r></w:p>' +
        '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="楷体"/></w:rPr><w:t>“别的字体”</w:t></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    const result = xml.remapFonts(session, { eastAsiaFrom: '仿宋_GB2312', eastAsiaTo: '仿宋' })

    assert.equal(result.fonts, 1)
    const out = xml.serialize(session)
    assert.match(out, /w:ascii="Times New Roman" w:eastAsia="仿宋" w:hint="eastAsia"/, '命中的 rFonts 补上 hint')
    assert.match(out, /<w:rFonts w:eastAsia="楷体"\/>/, '非目标字体不动')
})

test('回归矩阵：正文改写后首尾出现空格时标 preserve', () => {
    const raw = documentXml('<w:p><w:r><w:t>中文</w:t></w:r></w:p>')
    const { xml, session } = loadDoc(raw)
    xml.transformText(session, function (text) {
        return { text: ' ' + text + ' ', count: 1 }
    })
    assert.match(xml.serialize(session), /<w:t xml:space="preserve"> 中文 <\/w:t>/)
})

test('段落级改写：编辑跨制表符或软换行时整体回退，单 run 内仍可改写', () => {
    const raw = documentXml('<w:p><w:r><w:t>甲</w:t><w:tab/><w:t>乙</w:t><w:br/><w:t>丙</w:t></w:r></w:p>')
    const { xml, session } = loadDoc(raw)
    const before = xml.serialize(session)

    assert.equal(xml.fullText(session.documentNode), '甲\t乙\n丙')
    const crossed = xml.rewriteRuns(session, function () {
        return [{ start: 0, end: 5, text: '整段' }]
    })
    assert.equal(crossed.crossRun, true)
    assert.equal(xml.serialize(session), before, '跨断点编辑不落地')

    const crossedTab = xml.rewriteRuns(session, function () {
        return [{ start: 0, end: 3, text: '甲乙' }]
    })
    assert.equal(crossedTab.crossRun, true, '含制表符的区间不能当作连续文本')

    const insideRun = xml.rewriteRuns(session, function () {
        return [{ start: 4, end: 5, text: '丁' }]
    })
    assert.equal(insideRun.crossRun, false)
    assert.equal(insideRun.count, 1)
    assert.equal(xml.fullText(session.documentNode), '甲\t乙\n丁')
})

test('复杂域识别：拆在多个 instrText 里的域代码按 fldChar 聚合，STYLEREF/NOTEREF/INDEX 也识别', () => {
    function field(parts) {
        return '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
            parts.map(function (text) {
                return '<w:r><w:instrText xml:space="preserve">' + text + '</w:instrText></w:r>'
            }).join('') +
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
            '<w:r><w:t>结果</w:t></w:r>' +
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    }
    const raw = documentXml(
        '<w:p>' + field([' TO', 'C \\o "1-3" \\h ']) + '</w:p>' +
        '<w:p><w:r><w:instrText xml:space="preserve"> STYLEREF 1 \\s </w:instrText></w:r></w:p>' +
        '<w:p><w:r><w:instrText xml:space="preserve"> NOTEREF _Ref9 \\h </w:instrText></w:r></w:p>' +
        '<w:p><w:r><w:instrText xml:space="preserve"> INDEX \\c "1" </w:instrText></w:r></w:p>' +
        '<w:p><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    assert.equal(xml.complexFieldTypes(session).sort().join(','), 'INDEX,NOTEREF,STYLEREF,TOC')
})

test('写回：InsertXML 补出的尾段带域时不删，按校验失败回滚', () => {
    const raw = documentXml(p('正文'))
    let deleteCalls = 0
    const doc = makeDoc(raw, {
        count: 1,
        text: '正文\r',
        paragraphs: [{ Range: { Text: '正文\r', InlineShapes: { Count: 0 } } }],
        insert(doc) {
            doc._setCount(2)
            doc._paragraphs.push({
                Range: {
                    Text: '\r',
                    InlineShapes: { Count: 0 },
                    Fields: { Count: 1 },
                    Delete() { deleteCalls++ }
                }
            })
            doc.Content.Text = '正文\r\r'
        }
    })
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return doc },
            perfLog() { }
        }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    const session = sandbox.GwDocXml.open()
    let error = null
    try {
        sandbox.GwDocXml.write(session)
    } catch (e) {
        error = e
    }
    assert.equal(deleteCalls, 0, '带域的尾段不能当空段删掉')
    assert.ok(error, '段数对不上时应走失败回滚')
    assert.match(String(error.message), /段落数不一致/)
})

test('附件排版：XML 快路径识别附件区并写回格式', async () => {
    const pageBreak = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
    const raw = documentXml(
        p('关于印发安全生产责任清单的通知') +
        p('正文内容。') +
        p('附件：1.第一份材料') +
        p('2.第二份材料') +
        pageBreak +
        p('附件1') +
        '<w:p/>' +
        p('第一份材料') +
        p('一、总体要求') +
        pageBreak +
        p('附件2') +
        '<w:p/>' +
        p('第二份材料')
    )

    const preSignals = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return { Content: { WordOpenXML: raw, Text: '' } } },
            perfLog() { }
        }
    })
    loadScript(preSignals, 'js/text.js')
    loadScript(preSignals, 'js/docxml.js')
    const pre = preSignals.GwDocXml.open()
    const initialText = preSignals.GwDocXml.normalizeText(preSignals.GwDocXml.fullText(pre.documentNode))
    const rawParagraphs = pre.documentNode.getElementsByTagNameNS(W, 'p')
    assert.equal(preSignals.GwDocXml.canFormatBlank(rawParagraphs[6]), true, '纯空段可套用正文格式')
    assert.equal(preSignals.GwDocXml.canFormatBlank(rawParagraphs[4]), false, '分页符段落不能当空行处理')

    let inserted = ''
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: initialText,
            InsertXML(xml) { inserted = xml; this.WordOpenXML = xml }
        },
        Paragraphs: { Count: 13 },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const settings = {
        fonts: {
            title: { name: '方正小标宋简体', size: 22 },
            title1: { name: '黑体', size: 16 },
            title2: { name: '楷体', size: 16 },
            title3: { name: '仿宋', size: 16 },
            title4: { name: '仿宋', size: 16 },
            body: { name: '仿宋', size: 16 },
            attachmentLabel: { name: '黑体', size: 16 },
            attachmentTitle: { name: '方正小标宋简体', size: 22 },
            head: { name: '黑体', size: 16 },
            name: { name: '楷体', size: 16 },
            foot: { name: '仿宋', size: 14 },
            pageNumber: { name: '宋体', size: 14 }
        },
        rules: [],
        rulesVersion: 3,
        rulesIncludeTables: false,
        rulesAutoNumber: false,
        general: { latinFont: 'Times New Roman' }
    }
    const selection = { Characters: { Count: 0 }, Start: 0, End: 0, Text: '' }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        setTimeout: setTimeout,
        clearTimeout: clearTimeout,
        GwSettings: {
            get() { return settings },
            save(next) { return next }
        },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getSelection() { return selection },
            getDocument() { return doc },
            getApp() { return { ScreenUpdating: true } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            withUndoAsync(name, action) { return action() },
            withBulk(name, action) { action() },
            applyPageSetup() { },
            perfLog() { },
            notify() { }
        },
        GwHeading: {
            applyToRange() { },
            syncAutoNumberFont() { }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/rules.js')

    const result = await sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    assert.match(result.summary, /附件说明 2/)
    assert.match(result.summary, /附件标识 2/)
    assert.match(result.summary, /附件标题 2/)

    const paragraphs = inserted.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 13)
    assert.match(paragraphs[2], /w:eastAsia="仿宋"/)
    assert.match(paragraphs[2], /w:left="1840"/)
    assert.match(paragraphs[2], /w:hanging="1200"/, '说明首行回行对齐名称首字')
    assert.doesNotMatch(paragraphs[2], /w:leftChars=|w:hangingChars=/, '悬挂缩进按 twips 写，避免 WPS 字符单位换算偏差')
    assert.match(paragraphs[3], /w:left="1840"/, '多附件说明续行左缩进到名称首字位置')
    assert.match(paragraphs[3], /w:hanging="240"/, '续行回行对齐名称首字')
    assert.doesNotMatch(paragraphs[3], /w:leftChars=|w:hangingChars=/)
    assert.doesNotMatch(paragraphs[3], /w:outlineLvl w:val="2"/, '多附件说明续行不能写成三级标题')

    assert.match(paragraphs[5], /w:eastAsia="黑体"/)
    assert.doesNotMatch(paragraphs[5], /<w:pageBreakBefore/, '已有分页符不重复补分页')
    assert.match(paragraphs[5], /w:sz w:val="32"/)
    assert.match(paragraphs[5], /w:jc w:val="left"/)
    assert.match(paragraphs[5], /w:firstLineChars="0"/)
    assert.match(paragraphs[6], /w:eastAsia="仿宋"/, '附件标识后的空行套用正文格式')
    assert.match(paragraphs[6], /w:firstLineChars="0"/)
    assert.match(paragraphs[7], /w:eastAsia="方正小标宋简体"/)
    assert.match(paragraphs[7], /w:sz w:val="44"/)
    assert.match(paragraphs[7], /w:jc w:val="center"/)
    assert.match(paragraphs[7], /w:firstLineChars="0"/)
    assert.match(paragraphs[8], /w:eastAsia="黑体"/, '附件正文分级标题仍走通用规则')

    assert.match(paragraphs[10], /w:eastAsia="黑体"/)
    assert.match(paragraphs[12], /w:jc w:val="center"/)
    assert.match(paragraphs[4], /w:type="page"/, '分页符原样保留')
})

test('图片排版：XML 快路径图片居中单倍行距并识别图注', async () => {
    const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    const image = '<w:p><w:r><w:drawing><wp:inline xmlns:wp="' + wp + '">' +
        '<wp:extent cx="100" cy="100"/></wp:inline></w:drawing></w:r></w:p>'
    const raw = documentXml(
        p('关于印发安全生产责任清单的通知') +
        p('正文内容。') +
        image +
        p('图1 系统架构') +
        p('后续正文。')
    )

    const preSignals = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return { Content: { WordOpenXML: raw, Text: '' } } },
            perfLog() { }
        }
    })
    loadScript(preSignals, 'js/text.js')
    loadScript(preSignals, 'js/docxml.js')
    const pre = preSignals.GwDocXml.open()
    const initialText = preSignals.GwDocXml.normalizeText(preSignals.GwDocXml.fullText(pre.documentNode))
    const rawParagraphs = pre.documentNode.getElementsByTagNameNS(W, 'p')
    assert.equal(preSignals.GwDocXml.isImageParagraph(rawParagraphs[2]), true)
    assert.equal(preSignals.GwDocXml.isImageParagraph(rawParagraphs[1]), false)

    let inserted = ''
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: initialText,
            InsertXML(xml) { inserted = xml; this.WordOpenXML = xml }
        },
        Paragraphs: { Count: 5 },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 1 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const settings = {
        fonts: {
            title: { name: '方正小标宋简体', size: 22 },
            title1: { name: '黑体', size: 16 },
            title2: { name: '楷体', size: 16 },
            title3: { name: '仿宋', size: 16 },
            title4: { name: '仿宋', size: 16 },
            body: { name: '仿宋', size: 16 },
            caption: { name: '仿宋', size: 12 },
            attachmentLabel: { name: '黑体', size: 16 },
            attachmentTitle: { name: '方正小标宋简体', size: 22 },
            head: { name: '黑体', size: 16 },
            name: { name: '楷体', size: 16 },
            foot: { name: '仿宋', size: 14 },
            pageNumber: { name: '宋体', size: 14 }
        },
        rules: [],
        rulesVersion: 3,
        rulesIncludeTables: false,
        rulesAutoNumber: false,
        general: { latinFont: 'Times New Roman' }
    }
    const selection = { Characters: { Count: 0 }, Start: 0, End: 0, Text: '' }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        setTimeout: setTimeout,
        clearTimeout: clearTimeout,
        GwSettings: {
            get() { return settings },
            save(next) { return next }
        },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getSelection() { return selection },
            getDocument() { return doc },
            getApp() { return { ScreenUpdating: true } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            withUndoAsync(name, action) { return action() },
            withBulk(name, action) { action() },
            applyPageSetup() { },
            perfLog() { },
            notify() { }
        },
        GwHeading: {
            applyToRange() { },
            syncAutoNumberFont() { }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/rules.js')

    const result = await sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    assert.match(result.summary, /图片 1/)
    assert.match(result.summary, /图注 1/)

    const paragraphs = inserted.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 5)
    assert.match(paragraphs[2], /w:jc w:val="center"/)
    assert.match(paragraphs[2], /w:firstLineChars="0"/)
    assert.match(paragraphs[2], /w:lineRule="auto"/, '图片段必须写单倍行距覆盖节级固定行距')
    assert.match(paragraphs[2], /w:line="240"/)
    assert.match(paragraphs[3], /w:jc w:val="center"/)
    assert.match(paragraphs[3], /w:firstLineChars="0"/)
    assert.match(paragraphs[3], /w:eastAsia="仿宋"/)
    assert.match(paragraphs[3], /w:sz w:val="24"/, '图注默认小四号')
    assert.match(paragraphs[3], /w:lineRule="auto"/)
    assert.match(paragraphs[4], /w:firstLineChars="200"/, '图注后的正文仍按正文缩进')
})

test('附件排版：XML 快路径自动补分页与标题前空行', async () => {
    const raw = documentXml(
        p('关于印发安全生产责任清单的通知') +
        p('正文内容。') +
        p('附件：1.甲材料') +
        p('2.乙材料') +
        p('附件1') +
        p('甲材料') +
        p('一、正文')
    )
    const initialLines = ['关于印发安全生产责任清单的通知', '正文内容。', '附件：1.甲材料', '2.乙材料', '附件1', '甲材料', '一、正文']
    const afterLines = ['关于印发安全生产责任清单的通知', '正文内容。', '附件：1.甲材料', '2.乙材料', '附件1', '', '甲材料', '一、正文']

    const preSignals = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        GwApi: {
            getDocument() { return { Content: { WordOpenXML: raw, Text: '' } } },
            perfLog() { }
        }
    })
    loadScript(preSignals, 'js/text.js')
    loadScript(preSignals, 'js/docxml.js')
    const pre = preSignals.GwDocXml.open()
    const preParagraphs = pre.documentNode.getElementsByTagNameNS(W, 'p')
    assert.equal(preSignals.GwDocXml.hasPageBreakBefore(preParagraphs[4]), false)
    assert.equal(preSignals.GwDocXml.hasPageBreak(preParagraphs[1]), false)

    let inserted = ''
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: initialLines.join('\n'),
            InsertXML(xml) {
                inserted = xml
                doc.Content.WordOpenXML = xml
                doc.Content.Text = afterLines.join('\n')
                doc.Paragraphs.Count = afterLines.length
            }
        },
        Paragraphs: { Count: initialLines.length },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const settings = {
        fonts: {
            title: { name: '方正小标宋简体', size: 22 },
            title1: { name: '黑体', size: 16 },
            title2: { name: '楷体', size: 16 },
            title3: { name: '仿宋', size: 16 },
            title4: { name: '仿宋', size: 16 },
            body: { name: '仿宋', size: 16 },
            attachmentLabel: { name: '黑体', size: 16 },
            attachmentTitle: { name: '方正小标宋简体', size: 22 }
        },
        rules: [],
        rulesVersion: 3,
        rulesIncludeTables: false,
        rulesAutoNumber: false,
        attachmentAutoPageBreak: true,
        attachmentAutoBlankLine: true,
        general: { latinFont: 'Times New Roman' }
    }
    const selection = { Characters: { Count: 0 }, Start: 0, End: 0, Text: '' }
    const sandbox = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        setTimeout: setTimeout,
        clearTimeout: clearTimeout,
        GwSettings: {
            get() { return settings },
            save(next) { return next }
        },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getSelection() { return selection },
            getDocument() { return doc },
            getApp() { return { ScreenUpdating: true } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            withUndoAsync(name, action) { return action() },
            withBulk(name, action) { action() },
            applyPageSetup() { },
            perfLog() { },
            notify() { }
        },
        GwHeading: {
            applyToRange() { },
            syncAutoNumberFont() { }
        },
        confirm() { return true }
    })
    loadScript(sandbox, 'js/text.js')
    loadScript(sandbox, 'js/docxml.js')
    loadScript(sandbox, 'js/rules.js')

    const result = await sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)

    const paragraphs = inserted.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 8, '缺空行时自动补一段')
    assert.match(paragraphs[2], /w:left="1840"/)
    assert.match(paragraphs[2], /w:hanging="1200"/)
    assert.match(paragraphs[3], /w:left="1840"/)
    assert.match(paragraphs[3], /w:hanging="240"/)
    assert.match(paragraphs[4], /<w:pageBreakBefore w:val="1"\/>/)
    assert.match(paragraphs[4], /w:eastAsia="黑体"/)
    assert.match(paragraphs[5], /w:eastAsia="仿宋"/)
    assert.match(paragraphs[5], /w:firstLineChars="0"/)
    assert.match(paragraphs[6], /w:eastAsia="方正小标宋简体"/)
    assert.match(paragraphs[6], /w:jc w:val="center"/)
    assert.match(paragraphs[7], /w:eastAsia="黑体"/)
})

test('汇编 XML：有效大纲级别读取直接格式、样式继承与显式正文', () => {
    const raw = documentXml(
        '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一级</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:outlineLvl w:val="8"/></w:pPr><w:r><w:t>九级</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:outlineLvl w:val="9"/></w:pPr><w:r><w:t>正文</w:t></w:r></w:p>' +
        p('普通')
    )
    const { xml, session } = loadDoc(raw)
    const list = xml.paragraphs(session, true)
    assert.equal(xml.effectiveOutlineLevel(session, list[0]), 1)
    assert.equal(xml.effectiveOutlineLevel(session, list[1]), 9)
    assert.equal(xml.effectiveOutlineLevel(session, list[2]), 10, '显式正文 val=9 应为正文')
    assert.equal(xml.effectiveOutlineLevel(session, list[3]), 10)

    const styles = '<w:styles xmlns:w="' + W + '">' +
        '<w:docDefaults><w:pPrDefault><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:pPrDefault></w:docDefaults>' +
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Heading2"><w:basedOn w:val="Heading1"/></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>' +
        '</w:styles>'
    const pkg = '<pkg:package xmlns:pkg="' + PKG + '">' +
        '<pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">' +
        '<pkg:xmlData>' + styles + '</pkg:xmlData></pkg:part>' +
        '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
        '<pkg:xmlData>' + documentXml(
            '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>继承一级</w:t></w:r></w:p>' +
            '<w:p><w:pPr><w:pStyle w:val="Missing"/></w:pPr><w:r><w:t>默认样式</w:t></w:r></w:p>' +
            p('无样式默认正文')
        , false) + '</pkg:xmlData></pkg:part></pkg:package>'
    const second = loadDoc(pkg)
    const secondList = second.xml.paragraphs(second.session, true)
    const styleInfo = second.xml.getStyleInfo(second.session)
    assert.equal(styleInfo.available, true)
    assert.equal(styleInfo.defaultOutline, 3)
    assert.equal(second.xml.effectiveOutlineLevel(second.session, secondList[0], styleInfo), 1, '样式继承大纲')
    assert.equal(second.xml.effectiveOutlineLevel(second.session, secondList[1], styleInfo), 3, '未定义样式回落文档默认')
    assert.equal(second.xml.effectiveOutlineLevel(second.session, secondList[2], styleInfo), 10, '默认样式显式正文')
})

test('汇编 XML：允许带段前分页的空段复用，书签和分页符仍视为不安全', () => {
    const raw = documentXml(
        '<w:p><w:pPr><w:pageBreakBefore w:val="1"/></w:pPr></w:p>' +
        '<w:p><w:bookmarkStart w:id="1" w:name="b"/><w:bookmarkEnd w:id="1"/></w:p>' +
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
    )
    const { xml, session } = loadDoc(raw)
    const list = xml.paragraphs(session, true)
    assert.equal(xml.canFormatBlank(list[0]), false)
    assert.equal(xml.canFormatCompileBlank(list[0]), true)
    assert.equal(xml.canFormatCompileBlank(list[1]), false)
    assert.equal(xml.canFormatCompileBlank(list[2]), false)
})

test('汇编 XML：表格内空段不能作为篇间空段复用', () => {
    const raw = documentXml('<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>' + p('文件标题'))
    const { xml, session } = loadDoc(raw)
    const list = xml.paragraphs(session, true)
    assert.equal(xml.canFormatCompileBlank(list[0]), false)
})

test('一键排版 XML：关闭主送机关规则时只补空行，主送机关按正文缩进', async () => {
    const lines = ['关于安全生产的通知', '（征求意见稿）', '各单位：', '正文。']
    const after = [lines[0], lines[1], '', lines[2], lines[3]]
    const raw = documentXml(lines.map(text => p(text)).join(''))
    const settings = titleBlankSettings({ rules: [{ id: 'addressee', enabled: false }] })
    const loaded = compileXmlSandbox(raw, lines, after, settings)
    const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const paras = loaded.getInserted().match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g)
    assert.equal(paras.length, 5)
    assert.match(paras[3], /各单位：/)
    assert.match(paras[3], /w:firstLineChars="200"/)
})

test('一键排版 XML：表格、分页、连续分节都阻断主送机关识别', async () => {
    for (const [barrier, text] of [
        ['<w:tbl><w:tr><w:tc>' + p('表格内容') + '</w:tc></w:tr></w:tbl>', '表格内容'],
        ['<w:p><w:r><w:br w:type="page"/></w:r></w:p>', ''],
        ['<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr></w:p>', '']
    ]) {
        const lines = ['关于安全生产的通知', text, '各单位：', '正文。']
        const raw = documentXml(p(lines[0]) + barrier + p(lines[2]) + p(lines[3]))
        const loaded = compileXmlSandbox(raw, lines, lines, titleBlankSettings({ titleAutoBlankLine: false }))
        const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
        assert.equal(result.viaXml, true)
        const paras = loaded.getInserted().match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g)
        assert.match(paras[2], /w:firstLineChars="200"/, barrier)
    }
})

test('合成 DOCX 样本：连续排版两轮保持正文、顶格范围及空行数量', async () => {
    const { cases, makeDocx } = require('../scripts/format-samples')
    const JSZip = require('jszip')
    for (const item of cases) {
        const zip = await JSZip.loadAsync(await makeDocx(item.lines))
        let raw = await zip.file('word/document.xml').async('string')
        const after = item.lines.slice()
        if (item.insertBlankAt !== undefined) after.splice(item.insertBlankAt, 0, '')
        for (const input of [item.lines, after]) {
            const loaded = compileXmlSandbox(raw, input, after, titleBlankSettings())
            const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
            assert.equal(result.viaXml, true, item.name)
            raw = loaded.doc.Content.WordOpenXML
            const { xml, session } = loadDoc(raw)
            assert.equal(xml.fullText(session.documentNode), after.join('\n'), item.name)
            const paras = xml.paragraphs(session, true)
            for (const index of new Set([Math.max(2, item.recipient), after.length - 1])) {
                const ind = paras[index].getElementsByTagNameNS(W, 'ind')[0]
                assert.equal(ind.getAttributeNS(W, 'firstLineChars'), index === item.recipient ? '0' : '200', item.name)
            }
        }
    }
})

function titleBlankSettings(extra) {
    return Object.assign({
        fonts: {
            title: { name: '方正小标宋简体', size: 22 },
            title1: { name: '黑体', size: 16 },
            title2: { name: '楷体', size: 16 },
            title3: { name: '仿宋', size: 16 },
            title4: { name: '仿宋', size: 16 },
            body: { name: '仿宋', size: 16 }
        },
        rules: [], rulesVersion: 4, rulesIncludeTables: false, rulesAutoNumber: false,
        titleAutoBlankLine: true,
        signatureAutoBlankLine: true,
        general: { latinFont: 'Times New Roman' }
    }, extra || {})
}

test('一键排版 XML：文件标题下缺空行时自动补一个空段', async () => {
    const raw = documentXml(p('关于印发安全生产责任清单的通知') + p('正文内容。'))
    const lines = ['关于印发安全生产责任清单的通知', '正文内容。']
    const afterLines = ['关于印发安全生产责任清单的通知', '', '正文内容。']
    const loaded = compileXmlSandbox(raw, lines, afterLines, titleBlankSettings())
    const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const output = loaded.getInserted()
    const paragraphs = output.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 3, '标题下补一个空段')
    assert.match(paragraphs[0], /w:eastAsia="方正小标宋简体"/)
    assert.match(paragraphs[1], /w:eastAsia="仿宋"/, '空段按正文格式规范')
    assert.match(paragraphs[1], /w:firstLineChars="0"/, '空段不首行缩进')
    assert.match(paragraphs[1], /w:jc w:val="both"/)
    assert.match(paragraphs[2], /w:firstLineChars="200"/, '正文仍按正文缩进')
})

test('一键排版 XML：标题下已有空段只规范不重复补，括注日期不补', async () => {
    const reuseRaw = documentXml(p('关于印发安全生产责任清单的通知') + '<w:p/>' + p('正文内容。'))
    const reuseLines = ['关于印发安全生产责任清单的通知', '', '正文内容。']
    const reuse = compileXmlSandbox(reuseRaw, reuseLines, reuseLines, titleBlankSettings())
    const result = await reuse.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const output = reuse.getInserted()
    const paragraphs = output.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 3, '已有空段不重复补')
    assert.match(paragraphs[1], /w:eastAsia="仿宋"/, '空段按正文格式规范')
    assert.match(paragraphs[1], /w:firstLineChars="0"/)
    assert.match(paragraphs[2], /w:firstLineChars="200"/)

    const datedRaw = documentXml(
        p('关于表彰先进集体的决定') + p('（2026年12月23日XX会议通过）') + p('正文内容。')
    )
    const datedLines = ['关于表彰先进集体的决定', '（2026年12月23日XX会议通过）', '正文内容。']
    const dated = compileXmlSandbox(datedRaw, datedLines, datedLines, titleBlankSettings())
    const datedResult = await dated.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(datedResult.viaXml, true)
    const datedOutput = dated.getInserted()
    assert.equal((datedOutput.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []).length, 3, '括注日期前不补空段')
    assert.match(datedOutput, /（2026年12月23日XX会议通过）/, '括注日期保持原位')
})

test('一键排版 XML：未开启文件标题下自动空行时不补空段', async () => {
    const raw = documentXml(p('关于印发安全生产责任清单的通知') + p('正文内容。'))
    const lines = ['关于印发安全生产责任清单的通知', '正文内容。']
    const loaded = compileXmlSandbox(raw, lines, lines, titleBlankSettings({
        titleAutoBlankLine: false
    }))
    const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const output = loaded.getInserted()
    assert.equal((output.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []).length, 2, '关闭时不补空段')
})

test('一键排版 XML：落款按加盖印章口径右对齐（署名居中于成文日期右空四字）', async () => {
    const raw = documentXml(
        p('关于印发安全生产责任清单的通知') + p('正文内容。') +
        p('XX市人民政府办公室') + p('2026年12月23日')
    )
    const lines = ['关于印发安全生产责任清单的通知', '正文内容。', 'XX市人民政府办公室', '2026年12月23日']
    const afterLines = ['关于印发安全生产责任清单的通知', '正文内容。', '', 'XX市人民政府办公室', '2026年12月23日']
    const loaded = compileXmlSandbox(raw, lines, afterLines, titleBlankSettings({ titleAutoBlankLine: false }))
    const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const output = loaded.getInserted()
    const paragraphs = output.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 5, '落款前缺空行时补一个空段')
    assert.match(paragraphs[1], /w:firstLineChars="200"/, '正文不受影响')
    assert.match(paragraphs[2], /w:eastAsia="仿宋"/, '空段按正文格式规范')
    assert.match(paragraphs[2], /w:firstLineChars="0"/, '空段不首行缩进')
    assert.match(paragraphs[3], /w:jc w:val="right"/, '署名右对齐')
    assert.match(paragraphs[3], /w:rightChars="300"/, '署名右空 3 字符')
    assert.match(paragraphs[3], /w:firstLineChars="0"/)
    assert.match(paragraphs[3], /w:eastAsia="仿宋"/)
    assert.match(paragraphs[4], /w:jc w:val="right"/, '成文日期右对齐')
    assert.match(paragraphs[4], /w:rightChars="400"/, '成文日期右空四字')
    assert.match(paragraphs[4], /w:firstLineChars="0"/)

    const second = compileXmlSandbox(output, afterLines, afterLines, titleBlankSettings({ titleAutoBlankLine: false }))
    const result2 = await second.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result2.viaXml, true)
    assert.equal(result2.skipped, true, '二次排版零变化跳过写回')
    assert.equal(second.getInserted(), '')
})

test('一键排版 XML：已有落款空段只规范不重复补，关闭时不补', async () => {
    const raw = documentXml(
        p('关于印发安全生产责任清单的通知') + p('正文内容。') +
        '<w:p/>' + p('XX市人民政府办公室') + p('2026年12月23日')
    )
    const lines = ['关于印发安全生产责任清单的通知', '正文内容。', '', 'XX市人民政府办公室', '2026年12月23日']
    const reuse = compileXmlSandbox(raw, lines, lines, titleBlankSettings({ titleAutoBlankLine: false }))
    const result = await reuse.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const output = reuse.getInserted()
    const paragraphs = output.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 5, '已有空段不重复补')
    assert.match(paragraphs[2], /w:eastAsia="仿宋"/, '空段按正文格式规范')
    assert.match(paragraphs[2], /w:firstLineChars="0"/)

    const offRaw = documentXml(
        p('关于印发安全生产责任清单的通知') + p('正文内容。') +
        p('XX市人民政府办公室') + p('2026年12月23日')
    )
    const off = compileXmlSandbox(offRaw, lines.slice(0, 2).concat(lines.slice(3)), lines.slice(0, 2).concat(lines.slice(3)),
        titleBlankSettings({ titleAutoBlankLine: false, signatureAutoBlankLine: false }))
    const offResult = await off.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(offResult.viaXml, true)
    const offParagraphs = off.getInserted().match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(offParagraphs.length, 4, '关闭时不补空段')
    assert.match(offParagraphs[2], /w:jc w:val="right"/, '关闭开关不影响落款识别')
})

function compileXmlSandbox(raw, lines, afterLines, settings) {
    let inserted = ''
    const perfLogs = []
    const doc = {
        Content: {
            WordOpenXML: raw,
            Text: lines.join('\n'),
            InsertXML(xml) {
                inserted = xml
                doc.Content.WordOpenXML = xml
                doc.Content.Text = afterLines.join('\n')
                doc.Paragraphs.Count = afterLines.length
            }
        },
        Paragraphs: { Count: lines.length },
        TrackRevisions: false,
        Comments: { Count: 0 }, Revisions: { Count: 0 }, Fields: { Count: 0 },
        InlineShapes: { Count: 0 }, Shapes: { Count: 0 }, Tables: { Count: 0 },
        Bookmarks: { Count: 0 }, Hyperlinks: { Count: 0 }, Sections: { Count: 1 },
        Undo() { }
    }
    const selection = { Characters: { Count: 0 }, Start: 0, End: 0, Text: '' }
    const s = createSandbox({
        DOMParser: DOMParser,
        XMLSerializer: XMLSerializer,
        setTimeout: setTimeout,
        clearTimeout: clearTimeout,
        GwSettings: { get() { return settings }, save(next) { return next } },
        GwApi: {
            ENUM: { informationInTable: 12, numberAllNumbers: 2 },
            getSelection() { return selection },
            getDocument() { return doc },
            getApp() { return { ScreenUpdating: true } },
            hasSelection() { return false },
            withUndo(name, action) { action() },
            withUndoAsync(name, action) { return action() },
            withBulk(name, action) { action() },
            applyPageSetup() { },
            perfLog(name, ms, detail) { perfLogs.push({ name: name, ms: ms, detail: detail }) },
            notify() { }
        },
        GwHeading: { applyToRange() { }, syncAutoNumberFont() { } },
        confirm() { return true }
    })
    loadScript(s, 'js/text.js')
    loadScript(s, 'js/docxml.js')
    loadScript(s, 'js/rules.js')
    return { sandbox: s, doc, perfLogs: perfLogs, getInserted: function () { return inserted } }
}

test('汇编 XML：篇间分页空行组合、索引修正与重复排版幂等', async () => {
    const raw = documentXml(p('文件甲标题') + p('甲正文。') + p('文件乙标题') + p('乙正文。'))
    const lines = ['文件甲标题', '甲正文。', '文件乙标题', '乙正文。']
    const afterLines = ['文件甲标题', '甲正文。', '', '文件乙标题', '乙正文。']
    const settings = {
        fonts: {
            title: { name: '方正小标宋简体', size: 22 },
            title1: { name: '黑体', size: 16 },
            title2: { name: '楷体', size: 16 },
            title3: { name: '仿宋', size: 16 },
            title4: { name: '仿宋', size: 16 },
            body: { name: '仿宋', size: 16 }
        },
        rules: [], rulesVersion: 4, rulesIncludeTables: false, rulesAutoNumber: false,
        general: { latinFont: 'Times New Roman' }
    }
    const first = compileXmlSandbox(raw, lines, afterLines, settings)
    const result = await first.sandbox.GwRules.fullFormatAsync({
        skipFontCheck: true,
        compile: { boundaries: [1, 3], skipIndexes: [], autoPageBreak: true, autoBlankLine: true, skipFrontMatter: true, tocRanges: [], resetAutoNumber: true }
    })
    assert.equal(result.viaXml, true)
    const output = first.getInserted()
    const paragraphs = output.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 5)
    assert.match(paragraphs[0], /w:eastAsia="方正小标宋简体"/)
    assert.match(paragraphs[1], /w:eastAsia="仿宋"/)
    assert.match(paragraphs[2], /<w:pageBreakBefore w:val="1"\/>/, '分页设在新增空段上')
    assert.match(paragraphs[3], /w:eastAsia="方正小标宋简体"/)
    assert.doesNotMatch(paragraphs[3], /<w:pageBreakBefore/, '分页+空行时边界标题不再重复设置分页')
    assert.match(paragraphs[4], /w:eastAsia="仿宋"/)

    // 二次排版：已有带段前分页的空段应复用，不重复插入且零变化跳过写回
    const second = compileXmlSandbox(output, afterLines, afterLines, settings)
    const result2 = await second.sandbox.GwRules.fullFormatAsync({
        skipFontCheck: true,
        compile: { boundaries: [1, 4], skipIndexes: [], autoPageBreak: true, autoBlankLine: true, skipFrontMatter: true, tocRanges: [], resetAutoNumber: true }
    })
    assert.equal(result2.viaXml, true)
    assert.equal(result2.skipped, true)
    assert.equal(second.getInserted(), '')
})

test('汇编 XML：上一篇以表格空段结尾时，篇间空段插在表格外且不写入表格', async () => {
    const raw = documentXml(
        p('文件甲标题') + p('甲正文。') +
        '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>' +
        p('文件乙标题') + p('乙正文。')
    )
    const lines = ['文件甲标题', '甲正文。', '', '', '文件乙标题', '乙正文。']
    const afterLines = ['文件甲标题', '甲正文。', '', '', '', '文件乙标题', '乙正文。']
    const settings = {
        fonts: {
            title: { name: '方正小标宋简体', size: 22 },
            title1: { name: '黑体', size: 16 },
            title2: { name: '楷体', size: 16 },
            title3: { name: '仿宋', size: 16 },
            title4: { name: '仿宋', size: 16 },
            body: { name: '仿宋', size: 16 }
        },
        rules: [], rulesVersion: 4, rulesIncludeTables: false, rulesAutoNumber: false,
        general: { latinFont: 'Times New Roman' }
    }
    const loaded = compileXmlSandbox(raw, lines, afterLines, settings)
    const result = await loaded.sandbox.GwRules.fullFormatAsync({
        skipFontCheck: true,
        compile: { boundaries: [1, 5], skipIndexes: [], autoPageBreak: true, autoBlankLine: true, skipFrontMatter: true, tocRanges: [], resetAutoNumber: true }
    })
    assert.equal(result.viaXml, true)
    const output = loaded.getInserted()
    const table = output.match(/<w:tbl>[\s\S]*?<\/w:tbl>/)
    assert.ok(table, '表格仍保留')
    assert.doesNotMatch(table[0], /pageBreakBefore|w:eastAsia="仿宋"/, '表格内空段不被改写')
    const afterTable = output.slice(output.indexOf('</w:tbl>') + '</w:tbl>'.length)
    const blank = afterTable.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/)
    assert.ok(blank, '表格后新增了篇间空段')
    assert.match(blank[0], /<w:pageBreakBefore w:val="1"\/>/, '分页落在表格外的新增空段上')
    assert.match(afterTable, /文件乙标题/)
})

test('汇编 XML：跳过列表段落保持原样且不触发布局', async () => {
    const raw = documentXml(p('文件甲标题') + p('甲正文。') + p('文件乙标题') + p('乙正文。'))
    const lines = ['文件甲标题', '甲正文。', '文件乙标题', '乙正文。']
    const settings = {
        fonts: {
            title: { name: '方正小标宋简体', size: 22 },
            title1: { name: '黑体', size: 16 },
            title2: { name: '楷体', size: 16 },
            title3: { name: '仿宋', size: 16 },
            title4: { name: '仿宋', size: 16 },
            body: { name: '仿宋', size: 16 }
        },
        rules: [], rulesVersion: 4, rulesIncludeTables: false, rulesAutoNumber: false,
        general: { latinFont: 'Times New Roman' }
    }
    const loaded = compileXmlSandbox(raw, lines, lines, settings)
    const result = await loaded.sandbox.GwRules.fullFormatAsync({
        skipFontCheck: true,
        compile: { boundaries: [1], skipIndexes: [3], autoPageBreak: false, autoBlankLine: false, skipFrontMatter: true, tocRanges: [], resetAutoNumber: true }
    })
    assert.equal(result.viaXml, true)
    const paragraphs = loaded.getInserted().match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 4)
    assert.doesNotMatch(paragraphs[2], /w:eastAsia=/, '取消勾选的标题不参与排版')
    assert.match(paragraphs[3], /w:eastAsia="仿宋"/, '后一篇正文仍按篇内正文排版')
})

test('一键排版 XML：结构化识别处理前导行、多行标题与副标题，保留原空段', async () => {
    const raw = documentXml(
        p('×应急〔2026〕5号') +
        p('XX市应急管理局') +
        p('关于进一步做好安全生产') +
        p('责任清单的通知') +
        '<w:p/>' +
        p('（送审稿）') +
        p('正文内容。')
    )
    const lines = ['×应急〔2026〕5号', 'XX市应急管理局', '关于进一步做好安全生产', '责任清单的通知', '', '（送审稿）', '正文内容。']
    const afterLines = ['×应急〔2026〕5号', 'XX市应急管理局', '关于进一步做好安全生产', '责任清单的通知', '', '（送审稿）', '', '正文内容。']
    const settings = titleBlankSettings({
        fonts: {
            title: { name: '方正小标宋简体', size: 22 },
            subTitle: { name: '楷体', size: 16 },
            title1: { name: '黑体', size: 16 },
            title2: { name: '楷体', size: 16 },
            title3: { name: '仿宋', size: 16 },
            title4: { name: '仿宋', size: 16 },
            body: { name: '仿宋', size: 16 }
        }
    })
    const loaded = compileXmlSandbox(raw, lines, afterLines, settings)
    const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const output = loaded.getInserted()
    assert.equal((output.match(/<w:p\b/g) || []).length, 8, '只在副标题之后补一个空段，不删除原空段')
    const paragraphs = output.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 7)
    assert.doesNotMatch(paragraphs[0], /w:eastAsia="方正小标宋简体"/, '文号前导行不被套成标题')
    assert.doesNotMatch(paragraphs[0], /w:outlineLvl w:val="0"/)
    assert.doesNotMatch(paragraphs[1], /w:eastAsia="方正小标宋简体"/, '机关抬头不被套成标题')
    assert.doesNotMatch(paragraphs[1], /w:eastAsia="楷体"/, '机关抬头不被套成副标题')
    assert.match(paragraphs[2], /w:eastAsia="方正小标宋简体"/)
    assert.match(paragraphs[2], /w:outlineLvl w:val="0"/, '标题首行保留大纲 1')
    assert.match(paragraphs[3], /w:eastAsia="方正小标宋简体"/, '标题续行套标题字体')
    assert.match(paragraphs[3], /w:outlineLvl w:val="9"/, '标题续行不占大纲 1，避免汇编保护误判')
    assert.match(paragraphs[4], /w:eastAsia="楷体"/, '副标题使用楷体')
    assert.match(paragraphs[4], /w:jc w:val="center"/)
    assert.match(paragraphs[4], /w:outlineLvl w:val="9"/)
    assert.match(paragraphs[5], /w:eastAsia="仿宋"/, '副标题后补的安全空段按正文格式')
    assert.match(paragraphs[5], /w:firstLineChars="0"/)
    assert.match(paragraphs[6], /w:firstLineChars="200"/)
})

test('一键排版 XML：主送机关顶格不缩进，标题下空行留在标题之后', async () => {
    const raw = documentXml(
        p('关于做好安全生产工作的通知') +
        '<w:p/>' +
        p('各单位：') +
        p('现将有关事项通知如下。')
    )
    const lines = ['关于做好安全生产工作的通知', '', '各单位：', '现将有关事项通知如下。']
    const loaded = compileXmlSandbox(raw, lines, lines, titleBlankSettings())
    const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const paragraphs = (loaded.getInserted().match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || [])
    assert.equal(paragraphs.length, 4)
    assert.match(paragraphs[0], /w:eastAsia="方正小标宋简体"/)
    assert.match(paragraphs[1], /w:firstLineChars="0"/, '标题下空行不缩进')
    assert.match(paragraphs[2], /w:eastAsia="仿宋"/)
    assert.match(paragraphs[2], /w:firstLineChars="0"/, '主送机关顶格')
    assert.match(paragraphs[2], /w:outlineLvl w:val="9"/, '主送机关不占大纲')
    assert.match(paragraphs[3], /w:firstLineChars="200"/, '正文仍首行缩进')

    const missingRaw = documentXml(
        p('关于做好安全生产工作的通知') +
        p('各单位：') +
        p('现将有关事项通知如下。')
    )
    const missingLines = ['关于做好安全生产工作的通知', '各单位：', '现将有关事项通知如下。']
    const missingAfter = ['关于做好安全生产工作的通知', '', '各单位：', '现将有关事项通知如下。']
    const missing = compileXmlSandbox(missingRaw, missingLines, missingAfter, titleBlankSettings())
    const missingResult = await missing.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(missingResult.viaXml, true)
    const inserted = (missing.getInserted().match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || [])
    assert.equal(inserted.length, 4, '标题下空行补在主送机关之前')
    assert.match(inserted[1], /w:firstLineChars="0"/)
    assert.match(inserted[2], /w:firstLineChars="0"/, '补空行后主送机关仍顶格')
})

test('区间字体：按原始文本 offset 拆分 run 并设置字体，重复施加幂等', () => {
    const raw = documentXml('<w:p><w:r><w:t>一是提高认识，二是狠抓落实。</w:t></w:r></w:p>')
    const { xml, session } = loadDoc(raw)
    const paragraph = xml.paragraphs(session, true)[0]
    const font = { name: '黑体', size: 16, bold: true, italic: false }

    assert.equal(xml.canApplyRangeFont(paragraph, 0, 6), true)
    const first = xml.applyRangeFont(paragraph, 0, 6, font, 'Times New Roman')
    assert.equal(first.reason, '')
    assert.equal(first.split, 1)
    assert.equal(first.applied, 1)
    const out = xml.serialize(session)
    assert.equal((out.match(/<w:r>/g) || []).length, 2, '拆成两个 run')
    assert.match(out, /<w:r><w:rPr>[\s\S]*?w:eastAsia="黑体"[\s\S]*?<\/w:rPr><w:t>一是提高认识<\/w:t><\/w:r>/)
    assert.match(out, /<w:t>，二是狠抓落实。<\/w:t>/)

    const before = xml.serialize(session)
    const second = xml.applyRangeFont(paragraph, 0, 6, font, 'Times New Roman')
    assert.equal(second.split, 0, '边界已对齐时不重复拆分')
    assert.equal(second.applied, 0, '格式已匹配时无变化')
    assert.equal(xml.serialize(session), before)
})

test('区间字体：段落中间区间拆分后只改中间 run', () => {
    const raw = documentXml('<w:p><w:r><w:t>甲乙丙丁戊</w:t></w:r></w:p>')
    const { xml, session } = loadDoc(raw)
    const paragraph = xml.paragraphs(session, true)[0]
    const font = { name: '黑体', size: 16, bold: true, italic: false }
    const result = xml.applyRangeFont(paragraph, 1, 3, font, 'Times New Roman')
    assert.equal(result.reason, '')
    assert.equal(result.split, 2)
    assert.equal(result.applied, 1)
    const out = xml.serialize(session)
    const runs = out.match(/<w:r>[\s\S]*?<\/w:r>/g) || []
    assert.equal(runs.length, 3)
    assert.match(runs[0], /<w:t>甲<\/w:t>/)
    assert.doesNotMatch(runs[0], /黑体/, '首段保留原格式')
    assert.match(runs[1], /w:eastAsia="黑体"[\s\S]*?<w:t>乙丙<\/w:t>/, '中间段套区间字体')
    assert.match(runs[2], /<w:t>丁戊<\/w:t>/)
    assert.doesNotMatch(runs[2], /黑体/, '后段保持原格式')
})

test('区间字体：域、修订、超链接与断点区间拒绝落地', () => {
    const field = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:t>结果</w:t></w:r></w:p>'
    const fieldLoaded = loadDoc(documentXml(field))
    const fieldP = fieldLoaded.xml.paragraphs(fieldLoaded.session, true)[0]
    assert.equal(fieldLoaded.xml.canApplyRangeFont(fieldP, 0, 1), false, '含域拒绝')
    assert.equal(fieldLoaded.xml.applyRangeFont(fieldP, 0, 1, { name: '黑体', size: 16 }).reason, 'risky-fldChar')

    const revision = '<w:p><w:ins w:id="1" w:author="a"><w:r><w:t>修订</w:t></w:r></w:ins></w:p>'
    const revLoaded = loadDoc(documentXml(revision))
    const revP = revLoaded.xml.paragraphs(revLoaded.session, true)[0]
    assert.equal(revLoaded.xml.canApplyRangeFont(revP, 0, 1), false, '含修订拒绝')

    const hyperlink = '<w:p><w:hyperlink w:anchor="x"><w:r><w:t>链接</w:t></w:r></w:hyperlink></w:p>'
    const linkLoaded = loadDoc(documentXml(hyperlink))
    const linkP = linkLoaded.xml.paragraphs(linkLoaded.session, true)[0]
    assert.equal(linkLoaded.xml.canApplyRangeFont(linkP, 0, 1), false, '含超链接拒绝')

    const tab = '<w:p><w:r><w:t>甲</w:t><w:tab/><w:t>乙</w:t></w:r></w:p>'
    const tabLoaded = loadDoc(documentXml(tab))
    const tabP = tabLoaded.xml.paragraphs(tabLoaded.session, true)[0]
    assert.equal(tabLoaded.xml.canApplyRangeFont(tabP, 0, 3), false, '跨断点/复杂 run 拒绝')
})

test('一键排版 XML：段首式标题尊重模板自定义标题字体和关闭设置', async () => {
    const lines = ['关于加强管理的通知', '一、明确责任。各单位分工落实。']
    const raw = documentXml(lines.map(text => p(text)).join(''))
    for (const enabled of [true, false]) {
        const rules = [{ id: 'title1', fontRole: 'custom', font: { name: '宋体', size: 18 } }]
        if (!enabled) rules.push({ id: 'headingPartial', enabled: false })
        const loaded = compileXmlSandbox(raw, lines, lines, titleBlankSettings({ titleAutoBlankLine: false, rules }))
        const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
        assert.equal(result.viaXml, true)
        const para = loaded.getInserted().match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g)[1]
        if (enabled) {
            assert.match(para, /w:eastAsia="宋体"[\s\S]*?<w:t>一、明确责任。<\/w:t>/)
        } else {
            assert.doesNotMatch(para, /w:eastAsia="宋体"/)
            assert.match(para, /w:eastAsia="仿宋"/)
        }
    }
})

test('一键排版 XML：落款、附件和汇编插空后按新段号同步编号字体', async () => {
    const lines = ['甲文件标题', '甲正文。', 'XX市人民政府办公室', '2026年12月23日',
        '附件：清单', '附件', '清单', '乙文件标题', '总体要求']
    const numbered = '<w:p><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr>' +
        '<w:r><w:t>总体要求</w:t></w:r></w:p>'
    const raw = documentXml(lines.slice(0, -1).map(text => p(text)).join('') + numbered)
    const after = lines.slice()
    for (const i of [7, 6, 2]) after.splice(i, 0, '')
    const loaded = compileXmlSandbox(raw, lines, after, titleBlankSettings({
        titleAutoBlankLine: false, attachmentAutoBlankLine: true, rulesAutoNumber: true
    }))
    const synced = []
    loaded.doc.Paragraphs.Item = index => ({ index, Range: { ListFormat: { ListString: '一、' } } })
    loaded.sandbox.GwHeading.syncAutoNumberFont = (para, level) => synced.push([para.index, level])
    const result = await loaded.sandbox.GwRules.fullFormatAsync({
        skipFontCheck: true, compile: { boundaries: [1, 8], autoBlankLine: true, resetAutoNumber: false }
    })
    assert.equal(result.viaXml, true)
    const { xml, session } = loadDoc(loaded.getInserted())
    assert.equal(xml.fullText(session.documentNode), after.join('\n'))
    assert.deepEqual(synced, [[after.length, 1]])
})

test('一键排版 XML：默认启用段首式标题与一是序号式标题，只套前缀局部字体', async () => {
    const raw = documentXml(
        p('关于印发安全生产责任清单的通知') +
        p('一、提高政治站位。必须认清形势，狠抓落实。') +
        p('一是加强组织领导。各部门要高度重视。') +
        p('二是强化督促检查。确保工作取得实效。')
    )
    const lines = [
        '关于印发安全生产责任清单的通知',
        '一、提高政治站位。必须认清形势，狠抓落实。',
        '一是加强组织领导。各部门要高度重视。',
        '二是强化督促检查。确保工作取得实效。'
    ]
    const loaded = compileXmlSandbox(raw, lines, lines, titleBlankSettings({
        titleAutoBlankLine: false
    }))
    const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const output = loaded.getInserted()
    const paragraphs = output.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) || []
    assert.equal(paragraphs.length, 4)
    const partialHeading = paragraphs[1]
    assert.match(partialHeading, /w:jc w:val="both"/, '段首式标题整段仍按正文段落格式')
    assert.match(partialHeading, /w:firstLineChars="200"/)
    assert.match(partialHeading, /w:eastAsia="黑体"[\s\S]*?<w:t>一、提高政治站位。<\/w:t>/, '标题前缀套黑体')
    assert.match(partialHeading, /w:eastAsia="仿宋"[\s\S]*?<w:t>必须认清形势，狠抓落实。<\/w:t>/, '后续正文保持仿宋')
    const seq1 = paragraphs[2]
    assert.match(seq1, /w:b w:val="1"[\s\S]*?<w:t>一是加强组织领导。<\/w:t>/, '一是前缀加粗')
    assert.match(seq1, /w:t>各部门要高度重视。<\/w:t>/, '后续正文不加粗')
    const seq2 = paragraphs[3]
    assert.match(seq2, /<w:t>二是强化督促检查。<\/w:t>/)
    assert.match(seq2, /w:firstLineChars="200"/)
})

test('一键排版 XML：前置稿别不占真实标题的大纲位置，首行短句按正文', async () => {
    for (const lines of [['（讨论稿）', '关于安全工作的通知', '正文。'], ['区财政局要抓好落实', '正文。']]) {
        const loaded = compileXmlSandbox(documentXml(lines.map(t => p(t)).join('')), lines, lines,
            titleBlankSettings({ titleAutoBlankLine: false }))
        const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
        assert.equal(result.viaXml, true)
        const paras = loaded.getInserted().match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)
        assert.doesNotMatch(paras[0], /w:outlineLvl w:val="0"|方正小标宋/)
        if (lines.length === 3) assert.match(paras[1], /w:outlineLvl w:val="0"/)
    }
})

test('一键排版 XML：简单域、跨段复合域和修订不套局部字体，也不触发整篇回退', async () => {
    const lines = ['关于管理的通知', '一、落实责任。正文。', '一是加强领导。正文。', '开始。',
        '一、压实责任。正文。', '结束。', '一、明确分工。正文。']
    const raw = documentXml(p(lines[0]) +
        '<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>' + lines[1] + '</w:t></w:r></w:fldSimple></w:p>' +
        '<w:p><w:ins w:id="1" w:author="甲"><w:r><w:t>' + lines[2] + '</w:t></w:r></w:ins></w:p>' +
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText>' +
        '<w:fldChar w:fldCharType="separate"/><w:t>开始。</w:t></w:r></w:p>' +
        p(lines[4]) + '<w:p><w:r><w:t>结束。</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>' + p(lines[6]))
    const loaded = compileXmlSandbox(raw, lines, lines, titleBlankSettings({ titleAutoBlankLine: false }))
    const result = await loaded.sandbox.GwRules.fullFormatAsync({ skipFontCheck: true })
    assert.equal(result.viaXml, true)
    const out = loaded.getInserted()
    assert.match(out, /<w:fldSimple/)
    assert.match(out, /<w:ins /)
    for (const i of [1, 2, 4]) assert.ok(out.includes('<w:t>' + lines[i] + '</w:t>'))
    assert.match(out, /<w:t>一、明确分工。<\/w:t>/)
})
