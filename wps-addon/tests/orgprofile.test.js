const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function load() {
    const sandbox = createSandbox({})
    loadScript(sandbox, 'js/orgprofile.js')
    return sandbox.GwOrg
}

test('单位信息：空配置逐字回到现有占位', () => {
    const org = load()
    assert.equal(org.resolve('redHeader', {}).text, '请在此输入发文单位的名称')
    assert.equal(org.resolve('redHeader', {}).placeholder, true)
    assert.equal(org.resolve('redHeaderMulti', {}).text, '此处输入单位名称\r多个发文机关请回车')
    assert.equal(org.resolve('mark', {}).text, '文件')
    assert.equal(org.resolve('docNumber', {}).text, '××××〔20××〕×号')
    assert.equal(org.resolve('tailNote', {}).text, '（此页无正文）')
    assert.equal(org.resolve('ccLine', {}).text, '')
    assert.equal(org.resolve('printerLine', {}).text, '')
})

test('单位信息：红头按全称或简称填充，mark 支持自定义与无', () => {
    const org = load()
    assert.equal(org.resolve('redHeader', { name: 'XX市应急管理局', mark: '文件' }).text, 'XX市应急管理局文件')
    assert.equal(org.resolve('redHeader', { shortName: '市应急局', mark: '函' }).text, '市应急局函')
    assert.equal(org.resolve('redHeader', { name: 'XX市应急管理局', mark: '无' }).text, 'XX市应急管理局')
    assert.equal(org.resolve('redHeader', { name: 'XX市应急管理局', mark: '' }).text, 'XX市应急管理局文件')
    assert.equal(org.resolve('redHeader', { mark: '函' }).placeholder, true, '只填 mark 不触发填充')
})

test('单位信息：联合机关支持任意行数并去重', () => {
    const org = load()
    const resolved = org.resolve('redHeaderMulti', {
        joint: ['XX市应急管理局', 'XX市教育局', 'XX市应急管理局', 'XX市财政局']
    })
    assert.equal(resolved.placeholder, false)
    assert.deepEqual(Array.from(resolved.lines), ['XX市应急管理局', 'XX市教育局', 'XX市财政局'])
    assert.equal(resolved.text, 'XX市应急管理局\rXX市教育局\rXX市财政局')
    const joint = Array.from({ length: 14 }, (_, i) => '第' + (i + 1) + '单位')
    assert.deepEqual(Array.from(org.resolve('redHeaderMulti', { joint }).lines), joint)
})

test('单位信息：文号保留占位，年份与顺序号为空不拼出完整文号', () => {
    const org = load()
    const now = new Date(2026, 11, 25)
    assert.equal(org.resolve('docNumber', { code: '×应急' }).text, '×应急〔20××〕×号')
    assert.equal(org.resolve('docNumber', { code: '×应急', year: '2026' }).text, '×应急〔2026〕×号')
    assert.equal(org.resolve('docNumber', { code: '×应急', year: '2026', seq: '5' }).text, '×应急〔2026〕5号')
    assert.equal(org.resolve('docNumber', { code: '×应急', useCurrentDate: true }, { now: now }).text, '×应急〔2026〕×号')
    assert.equal(org.resolve('docNumber', { code: '×应急' }, { now: now }).text, '×应急〔20××〕×号', '未勾选使用当前日期不写当年')
    assert.equal(org.resolve('docNumber', { code: '×应急〔2026〕5号' }).text, '×应急〔20××〕×号', '完整文号只保留机关代字')
})

test('单位信息：版记抄送与印发文案，印发日期不自动取当天', () => {
    const org = load()
    assert.equal(org.resolve('ccLine', { cc: 'XX市委办公室\nXX市人大常委会办公室' }).text,
        '抄送：XX市委办公室、XX市人大常委会办公室。')
    assert.equal(org.resolve('ccLine', { cc: 'XX市委办公室，XX市财政局' }).text,
        '抄送：XX市委办公室、XX市财政局。')
    assert.equal(org.resolve('printerLine', { printer: 'XX市人民政府办公室' }).text,
        'XX市人民政府办公室印发')
    assert.equal(org.resolve('printerLine', { printer: 'XX市人民政府办公室', issueDate: '2026年12月25日' }).text,
        'XX市人民政府办公室 2026年12月25日印发')
    const now = new Date(2026, 11, 25)
    assert.equal(org.resolve('printerLine', { printer: 'XX市人民政府办公室', useCurrentDate: true }, { now: now }).text,
        'XX市人民政府办公室 2026年12月25日印发')
    assert.equal(org.resolve('printerLine', { printer: 'XX市人民政府办公室', issueDate: '2026年1月2日' }, { now: now }).text,
        'XX市人民政府办公室 2026年1月2日印发')
})

test('单位信息：匹配、文号正则转义与词表校验', () => {
    const org = load()
    const data = { name: 'XX市应急管理局', shortName: '市应急局', joint: ['XX市教育局'], code: '×应急' }
    assert.equal(org.matchesUnit('XX市应急管理局', data), true)
    assert.equal(org.matchesUnit('市应急局', data), true)
    assert.equal(org.matchesUnit('XX市教育局', data), true)
    assert.equal(org.matchesUnit('XX市应急管理局办公室', data), false, '不做包含匹配')
    assert.equal(org.numberPattern({ code: '' }), null, '空代字不能生成空正则')
    const pattern = org.numberPattern(data)
    assert.ok(pattern.test('×应急〔2026〕5号'))
    assert.ok(!pattern.test('×应急2026年5号'))
    assert.equal(org.validateWords({ words: { subTitle: '/（草稿）/' } }), '')
    assert.match(org.validateWords({ words: { subTitle: '/[/' } }), /正则无效/)
    const words = org.words({ words: { subTitle: '讨论稿，送审稿\n讨论稿' } })
    assert.deepEqual(Array.from(words.subTitle), ['讨论稿', '送审稿'])
})

test('单位信息：当前单位字段清洗可重复执行', () => {
    const org = load()
    const data = org.sanitize({
        name: '　XX市应急管理局　',
        code: ' ×应急〔2026〕5号 ',
        joint: 'XX市教育局\nXX市教育局\n\nXX市财政局',
        mark: '文件',
        words: { subTitle: '讨论稿，送审稿' }
    })
    assert.equal(data.name, 'XX市应急管理局')
    assert.equal(data.code, '×应急')
    assert.deepEqual(Array.from(data.joint), ['XX市教育局', 'XX市财政局'])
    assert.equal(data.words.subTitle, '讨论稿\n送审稿')
    assert.deepEqual(org.sanitize(data), data)
})

test('单位词表：量词、标点字符类和转义斜杠在清洗及校验时保留', () => {
    const org = load()
    const expr = '/（20\\d{1,2}）年[，、;；/]甲\\/乙/'
    const data = org.sanitize({ words: { subTitle: '讨论稿，' + expr + '、送审稿' } })
    assert.equal(org.validateWords(data), '')
    assert.deepEqual(Array.from(org.words(data).subTitle), ['讨论稿', expr, '送审稿'])
    assert.match(org.validateWords({ words: { subTitle: '/x{2,1}/' } }), /正则无效/)
    assert.match(org.validateWords({ words: { subTitle: '/x{1,2}' } }), /正则无效/)
})
