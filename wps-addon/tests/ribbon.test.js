const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const crypto = require('node:crypto')
const { ROOT, createSandbox, loadScript } = require('./helpers/load-addon')

const RIBBON_XML = path.join(ROOT, 'ribbon.xml')

function readControls() {
    const xml = fs.readFileSync(RIBBON_XML, 'utf8')
    const controls = []
    const re = /<(button|menu|checkBox)\b([^>]*)>/g
    let match
    while ((match = re.exec(xml))) {
        const attrs = match[2]
        const id = /\bid="([^"]+)"/.exec(attrs)
        if (id) controls.push({ tag: match[1], id: id[1], attrs: attrs })
    }
    return { xml: xml, controls: controls }
}

function loadRibbon(overrides, extraGlobals) {
    const warnings = []
    const errors = []
    const callable = new Proxy({}, {
        get() {
            return function () { }
        }
    })
    const globals = Object.assign({
        GwQuick: callable,
        GwFormat: callable,
        GwRules: callable,
        GwLayout: callable,
        GwHeading: callable,
        GwInsert: callable,
        GwSeal: callable,
        GwPageNumber: callable,
        GwObjects: callable,
        GwClean: callable,
        GwExport: callable,
        GwSecurity: callable,
        GwUpdate: callable,
        GwCompile: callable,
        GwProofread: { open() { } },
        GwQuoteFont: callable,
        GwSettings: {
            get() { return { replaceRules: [] } }
        }
    }, extraGlobals || {})
    const sandbox = createSandbox(Object.assign(globals, {
        GwApi: Object.assign({
            showError(err) { errors.push(err) },
            ribbon: null
        }, overrides && overrides.GwApi),
        console: {
            log() {},
            error() {},
            warn(message) { warnings.push(String(message)) }
        }
    }))
    loadScript(sandbox, 'js/ribbon.js')
    return { sandbox: sandbox, warnings: warnings, errors: errors }
}

test('功能区：9 个分组、控件 id 唯一且全部已注册', () => {
    const { xml, controls } = readControls()

    assert.equal((xml.match(/<group\b/g) || []).length, 9)
    assert.equal((xml.match(/<dialogBoxLauncher>/g) || []).length, 4)
    assert.ok(controls.length > 100)
    assert.ok(!xml.includes('<splitButton'), 'WPS 下 splitButton 图标失效，保持三行普通按钮布局')

    const ids = controls.map(function (item) { return item.id })
    assert.equal(new Set(ids).size, ids.length, '存在重复控件 id')

    const { sandbox, warnings, errors } = loadRibbon()
    controls.forEach(function (item) {
        if (item.tag === 'menu') return
        assert.match(item.attrs, /onAction="OnAction"/, item.id + ' 缺少 onAction')
        sandbox.OnAction({ Id: item.id })
    })
    assert.deepEqual(warnings, [], '有按钮未注册到 ACTIONS')
    assert.deepEqual(errors, [], '存在无法执行的功能区命令')

    sandbox.OnAction({ Id: 'btnNotExist' })
    assert.equal(warnings.length, 1, '未注册控件应输出警告')
})

test('公文部件：正式与调试入口分别调用简洁版红头、信函首页和单独函线', () => {
    const calls = []
    const { sandbox, errors } = loadRibbon(null, {
        GwInsert: {
            insertSimpleRedHeader() { calls.push('简洁') },
            insertLetterFormat() { calls.push('首页') },
            insertTopLetterLine() { calls.push('上') },
            insertBottomLetterLine() { calls.push('下') }
        }
    })
    for (const prefix of ['', 'gwdev_']) {
        for (const id of ['btnSimpleRedHeader', 'btnLetterFormat', 'btnTopLetterLine', 'btnBottomLetterLine']) {
            sandbox.OnAction({ Id: prefix + id })
        }
    }
    assert.deepEqual(errors, [])
    assert.deepEqual(calls, ['简洁', '首页', '上', '下', '简洁', '首页', '上', '下'])
})

test('调试功能区：使用独立前缀和调试标签，命令分发兼容前缀', () => {
    const { DEV_ID_PREFIX, toDevRibbonXml } = require('../scripts/dev-ribbon.js')
    const xml = fs.readFileSync(RIBBON_XML, 'utf8')
    const devXml = toDevRibbonXml(xml)

    assert.ok(devXml.includes('<tab id="' + DEV_ID_PREFIX + 'xklGwTab" label="公文助手（调试）">'))
    assert.ok(devXml.includes('id="' + DEV_ID_PREFIX + 'btnIndent"'))
    assert.ok(devXml.includes('idMso="FormatPainter"'), '原生 idMso 不应加调试前缀')
    assert.equal((devXml.match(/\bid="(?!gwdev_)/g) || []).length, 0)

    const { sandbox, warnings, errors } = loadRibbon()
    assert.match(sandbox.GetImage({ Id: DEV_ID_PREFIX + 'btnIndent' }), /indent-increase\.png$/)
    sandbox.OnAction({ Id: DEV_ID_PREFIX + 'btnIndent' })
    assert.deepEqual(warnings, [])
    assert.deepEqual(errors, [])
    sandbox.OnAction({ Id: DEV_ID_PREFIX + 'btnNotExist' })
    assert.equal(warnings.length, 1)
})

test('功能区：多模板为小按钮，汇编排版菜单位于其后且子项无图标', () => {
    const { xml, controls } = readControls()
    const group = xml.match(/<group id="grpFormat"[\s\S]*?<\/group>/)[0]
    const template = controls.find(function (item) { return item.id === 'btnTemplates' })
    assert.ok(template, '缺少多模板按钮')
    assert.match(template.attrs, /getImage="GetImage"/)
    assert.ok(!/size="large"/.test(template.attrs), '多模板改为小按钮')
    assert.ok(group.indexOf('id="btnTemplates"') < group.indexOf('id="mnuCompile"'))
    assert.ok(group.indexOf('id="mnuCompile"') < group.indexOf('id="btnFullFormat"'))
    const menuMatch = group.match(/<menu id="mnuCompile"[\s\S]*?<\/menu>/)
    assert.ok(menuMatch, '缺少汇编排版菜单')
    const children = menuMatch[0].match(/<button\b[^>]*>/g) || []
    assert.equal(children.length, 2)
    children.forEach(function (tag) {
        assert.match(tag, /id="compile\.(merge|current)"/)
        assert.match(tag, /onAction="OnAction"/)
        assert.ok(!/getImage=/.test(tag), '汇编菜单子项不带图标')
    })
})

test('功能区：校对与 AI 对话为同列小按钮', () => {
    const { xml, controls } = readControls()
    const group = xml.match(/<group id="grpProof"[\s\S]*?<\/group>/)[0]
    const proofread = controls.find(function (item) { return item.id === 'btnProofread' })
    const aiChat = controls.find(function (item) { return item.id === 'btnAiChat' })
    assert.ok(proofread && aiChat)
    assert.ok(!/size="large"/.test(proofread.attrs), '校对改为小按钮')
    assert.ok(!/size="large"/.test(aiChat.attrs), 'AI 对话为小按钮')
    assert.ok(group.indexOf('id="btnProofread"') < group.indexOf('id="btnAiChat"'))
})

test('功能区：格式刷使用 WPS 原生 idMso 控件', () => {
    const { xml } = readControls()
    const format = xml.match(/<group id="grpFormat"[\s\S]*?<\/group>/)[0]

    assert.match(format, /<button idMso="FormatPainter"\s*\/>/)
    assert.equal((format.match(/idMso="FormatPainter"/g) || []).length, 1)
    assert.ok(format.indexOf('id="btnAlignTop"') < format.indexOf('idMso="FormatPainter"'),
        '格式刷应位于段落顶格之后')
    assert.ok(format.indexOf('idMso="FormatPainter"') < format.indexOf('id="btnAlignRight"'),
        '格式刷应位于右对齐之前')
    assert.ok(format.indexOf('idMso="FormatPainter"') < format.indexOf('id="btnGongwenPage"'),
        '格式刷应位于公文页面之前')
    assert.ok(!xml.includes('btnFormatPainter'), '不要用自绘按钮重复实现格式刷')
})

test('功能区：居中为自绘按钮，与段落操作排在一起', () => {
    const { xml } = readControls()
    const format = xml.match(/<group id="grpFormat"[\s\S]*?<\/group>/)[0]

    assert.match(format, /<button id="btnAlignCenter"[^>]*label="居中"/)
    assert.ok(!format.includes('idMso="AlignCenter"'), '居中不再使用原生控件')
    assert.ok(format.indexOf('id="btnAlignTop"') < format.indexOf('id="btnAlignCenter"'),
        '居中应在段落顶格之后')
    assert.ok(format.indexOf('id="btnAlignRight"') < format.indexOf('id="btnAlignCenter"'),
        '居中应位于右对齐之后')
    assert.ok(format.indexOf('id="btnAlignCenter"') < format.indexOf('idMso="SelectMenu"'),
        '居中应位于选择菜单之前')
})

test('功能区：选择使用 WPS 原生 idMso 菜单，位于排版组末尾', () => {
    const { xml } = readControls()
    const format = xml.match(/<group id="grpFormat"[\s\S]*?<\/group>/)[0]
    const objects = xml.match(/<group id="grpObjects"[\s\S]*?<\/group>/)[0]

    assert.match(format, /<menu idMso="SelectMenu"\s*\/>/)
    assert.equal((format.match(/idMso="SelectMenu"/g) || []).length, 1)
    assert.ok(format.indexOf('idMso="FormatPainter"') < format.indexOf('idMso="SelectMenu"'),
        '选择菜单应位于格式刷之后')
    assert.ok(format.indexOf('idMso="SelectMenu"') < format.indexOf('id="btnGongwenPage"'),
        '原生块应位于公文页面之前')
    assert.ok(!objects.includes('idMso="SelectMenu"'), '选择不再占用选择与图片组')
    assert.ok(!xml.includes('btnSelectAll'), '全选交给原生选择菜单')
    assert.ok(!xml.includes('mnuSelect'), '不要用自绘菜单重复实现选择')
})

test('功能区：辅助菜单不再重复提供同格式文本', () => {
    const { xml } = readControls()
    const options = xml.match(/<group id="grpOptions"[\s\S]*?<\/group>/)[0]

    assert.ok(!options.includes('btnSimilar'), '同格式文本交给原生选择菜单')
    assert.ok(!options.includes('同格式文本'), '选项菜单不再出现同格式文本')
})

test('功能区：常规设置与辅助工具合并为单个选项菜单', () => {
    const { xml } = readControls()
    const options = xml.match(/<group id="grpOptions"[\s\S]*?<\/group>/)[0]
    const menu = options.match(/<menu id="mnuOptions"[\s\S]*?<\/menu>/)[0]

    assert.match(options, /<group id="grpOptions" label="选项">/)
    assert.ok(options.indexOf('<menu id="mnuOptions"') >= 0 &&
        options.indexOf('<menu id="mnuOptions"') < options.indexOf('<button'),
        '选项组内只保留一个选项菜单，不再单列按钮')
    assert.match(menu, /id="mnuOptions"[^>]*label="选项"[^>]*size="large"/)
    assert.ok(!xml.includes('grpHelp'), '不再保留单独的辅助组')
    assert.ok(!xml.includes('grpSettings'), '不再保留单独的设置组')
    assert.ok(!xml.includes('mnuHelp'), '辅助工具菜单并入选项菜单')
    const order = ['btnGeneralSettings', 'btnSpeak', 'btnSelectPage', 'btnCheckUpdate', 'btnHelp', 'btnFeedback', 'btnAbout']
    order.forEach(function (id) {
        assert.match(menu, new RegExp('id="' + id + '"'), '选项菜单缺少 ' + id)
    })
    assert.ok(menu.indexOf('id="btnCheckUpdate"') < menu.indexOf('id="btnHelp"'),
        '检查更新应位于帮助之前')
    assert.ok(menu.indexOf('id="btnGeneralSettings"') < menu.indexOf('id="sepOptions1"'),
        '常规设置应位于分隔线之前')
    assert.ok(menu.indexOf('id="sepOptions1"') < menu.indexOf('id="btnSpeak"'),
        '文档内动作应位于第二条分隔线之后')
    assert.ok(menu.indexOf('id="btnSelectPage"') < menu.indexOf('id="sepOptions2"'),
        '分隔线应位于选中当前页之后')
    assert.ok(menu.indexOf('id="sepOptions2"') < menu.indexOf('id="btnCheckUpdate"'),
        '网页入口应位于第二条分隔线之后')
    assert.ok(menu.indexOf('id="btnFeedback"') < menu.indexOf('id="btnAbout"'),
        '关于应位于最后')
    assert.match(menu, /id="btnHelp"[^>]*label="帮助"/)
    assert.match(menu, /id="btnAbout"[^>]*label="关于"/)
})

test('功能区：排版组三行小按钮位于一键排版左侧', () => {
    const { xml } = readControls()
    const format = xml.match(/<group id="grpFormat"[\s\S]*?<\/group>/)[0]
    const order = ['btnIndent', 'btnAlignTop', 'btnGongwenPage', 'btnDocStyles', 'btnFullFormat'].map(function (id) {
        return format.indexOf('id="' + id + '"')
    })

    order.forEach(function (pos, index) {
        assert.ok(pos >= 0, '缺少控件：' + index)
    })
    assert.ok(order[0] < order[4] && order[1] < order[4] && order[2] < order[4] && order[3] < order[4],
        '一键排版应位于三行小按钮右侧')
    assert.ok(format.indexOf('id="mnuChineseLatin"') < format.indexOf('id="btnDocStyles"'),
        '中英排版应位于创建样式之前')
})

test('功能区：标题按钮归组、编号修正与转换拆开、页码收进插入菜单', () => {
    const { xml } = readControls()
    const heading = xml.match(/<group id="grpHeading"[\s\S]*?<\/group>/)[0]
    const insert = xml.match(/<group id="grpInsert"[\s\S]*?<\/group>/)[0]

    assert.match(heading, /id="btnTitleFormat"/)
    assert.match(heading, /id="btnBodyFormat"/)
    assert.match(heading, /id="btnCorrectNumbers"/)
    assert.ok(heading.indexOf('id="btnNumToText"') < heading.indexOf('id="btnCorrectNumbers"'),
        '编号转文字应位于编号修正之前')
    assert.match(heading, /id="mnuNumberConvert"/)
    assert.ok(!heading.includes('id="btnDocStyles"'), '创建样式属于排版基础，应放在排版组')
    const convertMenu = heading.match(/<menu id="mnuNumberConvert"[\s\S]*?<\/menu>/)[0]
    assert.match(convertMenu, /id="quick.bracketToCircle"/)
    assert.ok(!xml.includes('mnuNumberTools'))
    assert.ok(!xml.includes('grpPageNumber'))
    assert.match(insert, /id="mnuPageNumber"/)
    const pageMenu = insert.match(/<menu id="mnuPageNumber"[\s\S]*?<\/menu>/)[0]
    assert.equal((pageMenu.match(/<button\b/g) || []).length, 4)
    assert.ok(!xml.includes('mnuPageMore'))
    assert.ok(!xml.includes('btnPageStart'))
    assert.ok(!xml.includes('btnPageHere'))
})

test('功能区：插入组用插入文件、公文部件、符号、页码四个菜单', () => {
    const { xml } = readControls()
    const text = xml.match(/<group id="grpText"[\s\S]*?<\/group>/)[0]
    const insert = xml.match(/<group id="grpInsert"[\s\S]*?<\/group>/)[0]

    assert.ok(!text.includes('id="btnBracket"'))
    assert.match(insert, /id="mnuInsertFile"[^>]*label="插入文件"/)
    assert.match(insert, /id="btnWordImport"[^>]*label="插入 Word"/)
    assert.match(insert, /id="btnPdfImport"[^>]*label="插入 PDF"/)
    assert.match(insert, /id="btnExcelImport"[^>]*label="插入 Excel"/)
    assert.match(insert, /id="mnuGongwenParts"[^>]*label="公文部件"/)
    assert.match(insert, /id="btnSimpleRedHeader"[^>]*label="简洁版红头"/)
    assert.match(insert, /id="btnLetterFormat"[^>]*label="信函格式首页"/)
    assert.match(insert, /id="btnIntervalLine"/)
    assert.match(insert, /id="btnBindLine"/)
    assert.match(insert, /id="mnuSymbols"[^>]*label="符号"/)
    assert.match(insert, /id="btnBracket"/)
    assert.match(insert, /id="btnCheckbox"/)
    assert.match(insert, /id="btnNoteMark"/)
    const symbolMenu = insert.match(/<menu id="mnuSymbols"[\s\S]*?<\/menu>/)[0]
    assert.match(symbolMenu, /label="〔〕 六角括号"/)
    assert.match(symbolMenu, /label="□ 选择框"/)
    assert.match(symbolMenu, /label="※ 特殊符号"/)
    assert.match(symbolMenu, /<menuSeparator id="sepSymbols1"\s*\/>/)
    assert.match(symbolMenu, /<button id="btnMoreSymbols" label="其他符号…" onAction="OnAction"/)
    assert.ok(symbolMenu.indexOf('id="btnMoreSymbols"') > symbolMenu.indexOf('id="btnNoteMark"'),
        '原生其他符号应放在三个常用符号之后')
    const symbolButtons = symbolMenu.match(/<button\b[^>]*>/g) || []
    assert.ok(symbolButtons.every(function (attrs) { return !attrs.includes('getImage') }), '符号二级项不应配图标')
    assert.match(insert, /id="mnuPageNumber"[^>]*label="页码"/)
    assert.ok(!xml.includes('btnBracketToYear'))
    assert.ok(!xml.includes('<checkBox'))
    assert.ok(!xml.includes('btnInsertSymbols'))
    assert.ok(!xml.includes('btnSymbolPanel'))
    assert.ok(!insert.includes('quick.bracketToYear'))
})

test('功能区：选中当前页归选项、删除浮动图形归批量清理', () => {
    const { xml } = readControls()
    const objects = xml.match(/<group id="grpObjects"[\s\S]*?<\/group>/)[0]
    const help = xml.match(/<group id="grpOptions"[\s\S]*?<\/group>/)[0]
    const clean = xml.match(/<group id="grpClean"[\s\S]*?<\/group>/)[0]
    const cleanMenu = clean.match(/<menu id="mnuClean"[\s\S]*?<\/menu>/)[0]

    assert.equal((objects.match(/<button\b/g) || []).length, 3)
    assert.ok(!objects.includes('id="btnSelectPage"'))
    assert.ok(!objects.includes('id="btnDeleteShapes"'))
    assert.match(help, /id="btnSelectPage"/)
    assert.match(cleanMenu, /id="btnDeleteShapes"/)
    assert.ok(cleanMenu.indexOf('id="btnDeleteShapes"') > cleanMenu.indexOf('id="clean.removeGraphics"'),
        '删除浮动图形应紧挨删除嵌入图片')
    assert.ok(!cleanMenu.includes('id="btnPageRemove"'), '删除页码应移到页码菜单')

    assert.match(clean, /id="btnCustomReplace"[^>]*label="自定义替换"/)
    assert.ok(!clean.includes('mnuAutoReplace'), '自定义替换不再用二级菜单')
    assert.ok(!clean.includes('btnReplaceRules'))
})

test('功能区：导出组用副本菜单统一 PDF、DOC 和图片副本', () => {
    const { xml } = readControls()
    const exportGroup = xml.match(/<group id="grpExport"[\s\S]*?<\/group>/)[0]

    const copyMenu = exportGroup.indexOf('id="mnuCopy"')
    assert.match(exportGroup, /id="mnuCopy"[^>]*label="副本导出"/)
    assert.ok(copyMenu < exportGroup.indexOf('id="btnPdf"'), 'PDF 副本应在副本菜单内')
    assert.ok(copyMenu < exportGroup.indexOf('id="btnDoc"'), 'DOC 副本应在副本菜单内')
    assert.match(exportGroup, /id="imagecopy\.png"[^>]*label="图片副本"/)
    assert.ok(!xml.includes('mnuImageCopy'), '图片副本应为一级菜单项，不再嵌套子菜单')
    assert.ok(!xml.includes('imagecopy.jpg'), '图片副本只保留一个入口')
})

test('功能区：所有控件都有悬浮提示', () => {
    const { controls } = readControls()
    controls.forEach(function (item) {
        assert.match(item.attrs, /screentip="[^"]+"/, item.id + ' 缺少 screentip')
        assert.match(item.attrs, /supertip="[^"]+"/, item.id + ' 缺少 supertip')
    })
})

test('功能区：清理菜单动作都指向已导出的 GwClean 方法', () => {
    const { controls } = readControls()
    const ids = controls
        .map(function (item) { return item.id })
        .filter(function (id) { return id.indexOf('clean.') === 0 })
    const calls = []
    const errors = []
    const sandbox = createSandbox({
        GwApi: {
            showError(err) { errors.push(err) },
            ribbon: null
        },
        GwClean: new Proxy({}, {
            get() {
                return function () { calls.push(true) }
            }
        }),
        console: { log() {}, error() {}, warn() {} }
    })
    loadScript(sandbox, 'js/ribbon.js')

    ids.forEach(function (id) { sandbox.OnAction({ Id: id }) })
    assert.equal(ids.length, 23)
    assert.equal(calls.length, ids.length)
    assert.deepEqual(errors, [])
})

test('功能区：每个 getImage 控件都有对应图标文件', () => {
    const { controls } = readControls()
    const { sandbox } = loadRibbon()
    const withImage = controls.filter(function (item) {
        return /getImage="GetImage"/.test(item.attrs)
    })

    assert.ok(withImage.length >= 80)
    withImage.forEach(function (item) {
        const relative = sandbox.GetImage({ Id: item.id })
        assert.ok(relative.startsWith('images/icons/'), item.id + ' 未映射图标')
        assert.ok(fs.existsSync(path.join(ROOT, relative)), item.id + ' 图标缺失：' + relative)
    })

    assert.equal(sandbox.GetImage({ Id: 'btnNotExist' }), '')
})

test('功能区：图标颜色设置切换蓝色与黑色套件', () => {
    let theme = 'blue'
    const { sandbox } = loadRibbon({}, {
        GwSettings: {
            get() { return { general: { iconTheme: theme }, replaceRules: [] } }
        }
    })
    assert.equal(sandbox.GetImage({ Id: 'btnFullFormat' }), 'images/icons/wand-sparkles.png')
    theme = 'black'
    assert.equal(sandbox.GetImage({ Id: 'btnFullFormat' }), 'images/icons/black/wand-sparkles.png')
    const blackDir = path.join(ROOT, 'images/icons/black')
    const source = fs.readFileSync(path.join(ROOT, 'js/ribbon.js'), 'utf8')
    const body = source.match(/const IMAGE_MAP = \{([\s\S]*?)\n    \}/)[1]
    const re = /'?([^:'\s]+)'?\s*:\s*'([^']+)'/g
    let match
    while ((match = re.exec(body))) {
        assert.ok(fs.existsSync(path.join(blackDir, match[2] + '.png')), '黑色图标缺失：' + match[2])
    }
})

test('功能区：图标映射无历史残留，图标文件无未使用', () => {
    const source = fs.readFileSync(path.join(ROOT, 'js/ribbon.js'), 'utf8')
    const body = source.match(/const IMAGE_MAP = \{([\s\S]*?)\n    \}/)[1]
    const pairs = []
    const re = /'?([^:'\s]+)'?\s*:\s*'([^']+)'/g
    let match
    while ((match = re.exec(body))) pairs.push({ key: match[1], icon: match[2] })

    const { controls } = readControls()
    const byId = new Map(controls.map(function (item) { return [item.id, item] }))
    pairs.forEach(function (item) {
        const control = byId.get(item.key)
        assert.ok(control, '图标映射残留：' + item.key)
        assert.match(control.attrs, /getImage="GetImage"/, '图标映射未生效：' + item.key)
        assert.ok(fs.existsSync(path.join(ROOT, 'images/icons/' + item.icon + '.png')),
            '映射图标缺失：' + item.icon)
    })

    const used = new Set(pairs.map(function (item) { return item.icon }))
    const iconDir = path.join(ROOT, 'images/icons')
    fs.readdirSync(iconDir)
        .filter(function (name) { return name.endsWith('.png') })
        .forEach(function (name) {
            assert.ok(used.has(name.slice(0, -4)), '图标文件未被使用：' + name)
        })
})

test('功能区：同一菜单内的图标策略一致', () => {
    const { xml } = readControls()
    // 原生菜单是自闭合标签，不能让它吞掉后面菜单的内容
    const menuRe = /<menu\b([^>]*[^/\s])\s*>([\s\S]*?)<\/menu>/g
    let menu
    while ((menu = menuRe.exec(xml))) {
        const id = /\bid="([^"]+)"/.exec(menu[1])
        if (!id) continue
        const buttons = menu[2].match(/<button\b[^>]*>/g) || []
        if (!buttons.length) continue
        const withImage = buttons.filter(function (attrs) {
            return /getImage="GetImage"/.test(attrs)
        })
        assert.ok(withImage.length === 0 || withImage.length === buttons.length,
            '菜单内图标配置不一致：' + id[1])
    }
})

test('功能区：图标文件统一为 32×32 且内容不重复', () => {
    const iconDir = path.join(ROOT, 'images/icons')
    const seen = new Map()
    fs.readdirSync(iconDir)
        .filter(function (name) { return name.endsWith('.png') })
        .forEach(function (name) {
            const file = path.join(iconDir, name)
            const buffer = fs.readFileSync(file)
            assert.equal(buffer.readUInt32BE(16), 32, name + ' 宽度不是 32')
            assert.equal(buffer.readUInt32BE(20), 32, name + ' 高度不是 32')
            const hash = crypto.createHash('md5').update(buffer).digest('hex')
            assert.ok(!seen.has(hash), name + ' 与 ' + seen.get(hash) + ' 内容相同')
            seen.set(hash, name)
        })
})

test('功能区：GetEnabled 只按保存状态禁用复制菜单，不查页数', () => {
    let computed = 0
    const doc = {
        Path: '',
        Name: '未命名',
        ComputeStatistics() { computed += 1; return 1 }
    }
    const { sandbox } = loadRibbon({
        GwApi: {
            getDocument() { return doc }
        }
    })

    assert.equal(sandbox.GetEnabled({ Id: 'mnuCopy' }), false)
    doc.Path = 'C:\\a.docx'
    assert.equal(sandbox.GetEnabled({ Id: 'mnuCopy' }), true)
    assert.equal(sandbox.GetEnabled({ Id: 'btnPageOutside' }), true)
    assert.equal(sandbox.GetEnabled({ Id: 'btnUnknown' }), true)
    assert.equal(computed, 0, 'GetEnabled 不能同步调用 ComputeStatistics')
    const ribbonXml = fs.readFileSync(path.join(ROOT, 'ribbon.xml'), 'utf8')
    assert.ok(!/id="btnPageOutside"[^>]*getEnabled=/.test(ribbonXml), '外侧页码按钮不能再挂 getEnabled')
})

test('功能区：确认框停留时间不计入命令耗时', () => {
    let now = 1000
    let context = null
    const usage = []
    const perf = []
    const layout = {
        convertNumbersToText() {
            context.confirm('测试确认框')
            now += 40
        }
    }
    const loaded = loadRibbon({
        GwApi: {
            usageLog(id, ms, status, extra) { usage.push({ id: id, ms: ms, status: status, extra: extra }) },
            perfLog() { perf.push(Array.prototype.slice.call(arguments)) },
            getDocument() { return { Paragraphs: { Count: 6 } } }
        }
    }, {
        Date: { now: function () { return now } },
        GwLayout: layout
    })
    context = loaded.sandbox
    context.confirm = function () {
        now += 5000
        return true
    }

    context.OnAction({ Id: 'btnNumToText' })

    assert.equal(usage.length, 1)
    assert.equal(usage[0].ms, 40, '确认框等待不应计入执行耗时')
    assert.match(usage[0].extra, /wait=5000/)
    assert.deepEqual(perf, [], '40ms 动作不应进入慢操作日志')
})

test('功能区：原生模态命令不记录用户停留时间', () => {
    let now = 1000
    const usage = []
    const perf = []
    const loaded = loadRibbon({
        GwApi: {
            usageLog(id, ms, status, extra) { usage.push({ id: id, ms: ms, status: status, extra: extra }) },
            perfLog() { perf.push(Array.prototype.slice.call(arguments)) },
            getDocument() { return { Paragraphs: { Count: 6 } } }
        }
    }, {
        Date: { now: function () { return now } },
        GwInsert: {
            openSymbolsDialog() { now += 9000 }
        }
    })

    loaded.sandbox.OnAction({ Id: 'btnMoreSymbols' })

    assert.equal(usage.length, 1)
    assert.equal(usage[0].ms, 0, '原生模态窗口停留不应计入执行耗时')
    assert.match(usage[0].extra, /modal=native/)
    assert.deepEqual(perf, [], '原生模态命令不应进入慢操作日志')
})
