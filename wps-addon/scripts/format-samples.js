// 只用合成文本生成可在 WPS 中连续排版两次的 DOCX，已有样本不覆盖。
const fs = require('node:fs')
const path = require('node:path')
const JSZip = require('jszip')

const title = '关于开展年度工作检查的通知'
const body = '请按要求提交材料。'
const cases = [
    { name: '副标题与主送机关', lines: [title, '（征求意见稿）', '各有关部门：', body], insertBlankAt: 2, recipient: 3 },
    { name: '并列机关与已有空行', lines: [title, '', '各市（州）、县（市、区）人民政府：', body], recipient: 2 },
    { name: '个人称呼', lines: [title, '', '各位领导、同志们：', body], recipient: -1 },
    { name: '长文档2101段', lines: [title, '', '各单位：'].concat(
        Array.from({ length: 2098 }, (_, i) => '第' + (i + 1) + '条记录包含 WPS 文字与数字123。' + body)
    ), recipient: 2 }
]

function makeDocx(lines) {
    const zip = new JSZip()
    zip.file('[Content_Types].xml',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
    const paragraphs = lines.map(line => {
        const text = line.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
        return '<w:p><w:r><w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>'
    })
    zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        '<w:body>' + paragraphs.join('') + '<w:sectPr/></w:body></w:document>')
    return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

async function generate() {
    const folder = path.resolve(__dirname, '../../samples/format-regression')
    fs.mkdirSync(folder, { recursive: true })
    for (const item of cases) {
        const file = path.join(folder, item.name + '.docx')
        if (fs.existsSync(file)) continue
        fs.writeFileSync(file, await makeDocx(item.lines), { flag: 'wx' })
        console.log(file)
    }
}

if (require.main === module) generate().catch(error => { console.error(error.message); process.exitCode = 1 })
module.exports = { cases, makeDocx }
