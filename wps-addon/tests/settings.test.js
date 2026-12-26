const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

const KEY = 'xkl-gw-settings-v1'

function createStore(initial) {
    const data = new Map()
    if (initial) data.set(KEY, JSON.stringify(initial))
    return {
        data: data,
        getItem(key) { return data.has(key) ? data.get(key) : null },
        setItem(key, value) { data.set(key, String(value)) },
        removeItem(key) { data.delete(key) }
    }
}

function loadSettings(initial, store) {
    const localStorage = store || createStore(initial)
    const sandbox = createSandbox({ localStorage: localStorage })
    loadScript(sandbox, 'js/settings.js')
    return sandbox.GwSettings
}

test('替换规则：新安装默认包含内置 4 条', () => {
    const settings = loadSettings(null)
    const rules = settings.get().replaceRules
    assert.equal(rules.length, 4)
    assert.deepEqual(rules, settings.BUILTIN_REPLACE_RULES)
})

test('替换规则迁移：旧内置开关打开时并入内置 4 条并保留自定义', () => {
    const settings = loadSettings({
        replaceRules: ['公司 => 单位'],
        replaceBuiltinEnabled: true
    })
    const rules = settings.get().replaceRules
    assert.equal(rules.length, 5)
    assert.deepEqual(rules.slice(0, 4), settings.BUILTIN_REPLACE_RULES)
    assert.equal(rules[4], '公司 => 单位')
    assert.equal(settings.get().replaceBuiltinEnabled, undefined)
})

test('替换规则迁移：旧内置开关关闭时只保留自定义', () => {
    const settings = loadSettings({
        replaceRules: ['公司 => 单位'],
        replaceBuiltinEnabled: false
    })
    const rules = settings.get().replaceRules
    assert.equal(rules.length, 1)
    assert.equal(rules[0], '公司 => 单位')
})

test('字体迁移：旧版 Arial 西文改回 Times New Roman', () => {
    const settings = loadSettings({
        version: 2,
        general: { latinFont: 'Arial', numberFont: 'Arial' }
    })
    assert.equal(settings.get().general.latinFont, 'Times New Roman')
    assert.equal(settings.get().general.numberFont, 'Times New Roman')
    assert.equal(settings.get().version, 7)
})

test('字体迁移：旧版空西文补默认值，自选字体保持不动', () => {
    const empty = loadSettings({ version: 2, general: { latinFont: '', numberFont: '' } })
    assert.equal(empty.get().general.latinFont, 'Times New Roman')
    assert.equal(empty.get().general.numberFont, 'Times New Roman')

    const custom = loadSettings({ version: 2, general: { latinFont: '仿宋', numberFont: '仿宋' } })
    assert.equal(custom.get().general.latinFont, '仿宋')
    assert.equal(custom.get().general.numberFont, '仿宋')
})

test('附件迁移：旧版关闭状态升级后恢复默认开启', () => {
    const store = createStore({
        version: 3,
        activeTemplateId: 'tpl-old',
        templates: [{
            id: 'tpl-old',
            name: '公文',
            attachmentAutoPageBreak: false,
            attachmentAutoBlankLine: false
        }],
        attachmentAutoPageBreak: false,
        attachmentAutoBlankLine: false
    })
    const settings = loadSettings(null, store)
    assert.equal(settings.get().version, 7)
    assert.equal(settings.get().attachmentAutoPageBreak, true)
    assert.equal(settings.get().attachmentAutoBlankLine, true)
    assert.equal(settings.get().templates[0].attachmentAutoPageBreak, true)
    assert.equal(settings.get().templates[0].attachmentAutoBlankLine, true)
    assert.equal(settings.get().titleAutoBlankLine, true, '新增的文件标题下自动空行按默认开启补齐')
    assert.equal(settings.get().templates[0].titleAutoBlankLine, true)
})

test('字体默认值：新安装西文和数字都是 Times New Roman', () => {
    const settings = loadSettings(null)
    assert.equal(settings.get().general.latinFont, 'Times New Roman')
    assert.equal(settings.get().general.numberFont, 'Times New Roman')
})

test('更新检查：默认开启，旧设置自动补默认值，显式关闭会保留', () => {
    assert.equal(loadSettings(null).get().general.autoCheckUpdate, true)
    assert.equal(loadSettings({ version: 3, general: { latinFont: '仿宋' } }).get().general.autoCheckUpdate, true)
    assert.equal(loadSettings({ version: 3, general: { autoCheckUpdate: false } }).get().general.autoCheckUpdate, false)
})

test('字体预设：按公文标准核对字体与字号', () => {
    const fonts = loadSettings(null).get().fonts
    const expected = {
        title: ['方正小标宋简体', 22],
        title1: ['黑体', 16],
        title2: ['楷体', 16],
        title3: ['仿宋', 16],
        title4: ['仿宋', 16],
        body: ['仿宋', 16],
        caption: ['仿宋', 12],
        attachmentLabel: ['黑体', 16],
        attachmentTitle: ['方正小标宋简体', 22],
        head: ['黑体', 16],
        name: ['楷体', 16],
        foot: ['仿宋', 14],
        pageNumber: ['宋体', 14]
    }
    Object.keys(expected).forEach(function (key) {
        assert.equal(fonts[key].name, expected[key][0], key + ' 字体')
        assert.equal(fonts[key].size, expected[key][1], key + ' 字号')
        assert.equal(fonts[key].bold, false, key + ' 不应默认加粗')
        assert.equal(fonts[key].italic, false, key + ' 不应默认斜体')
    })
})

test('校对：默认开启基础规则，文字规范和 AI 默认关闭', () => {
    const settings = loadSettings(null)
    const proofread = settings.get().proofread
    assert.equal(proofread.base.typo, true)
    assert.equal(proofread.base.punct, true)
    assert.equal(proofread.base.format, true)
    assert.equal(proofread.base.spacing, false)
    assert.equal(proofread.includeTables, false)
    assert.equal(proofread.applyMode, 'direct')
    assert.equal(proofread.ai.enabledByDefault, false)
    assert.equal(proofread.ai.noticeAccepted, false)
    assert.equal(proofread.ai.providerId, 'siliconflow')
    assert.equal(proofread.chat.applyMode, 'direct')
    assert.equal(proofread.chat.preview, true)
    assert.equal(proofread.chat.maxParagraphs, 30)
    assert.equal(proofread.chat.maxChars, 3000)
})

test('校对：旧设置缺少校对字段时自动合并默认值', () => {
    const settings = loadSettings({ version: 3, proofread: { applyMode: 'revision' } })
    const proofread = settings.get().proofread
    assert.equal(proofread.applyMode, 'revision')
    assert.equal(proofread.base.typo, true)
    assert.equal(proofread.chat.preview, true)
    assert.equal(proofread.ai.prompts.proofread, '')
    assert.equal(proofread.ai.prompts.rewrite, '')
    assert.equal(proofread.ai.prompts.chat, '')
})

test('校对：校对设置不写入模板快照', () => {
    const settings = loadSettings(null)
    const current = settings.get()
    current.proofread.applyMode = 'comment'
    current.proofread.base.spacing = true
    settings.save(current)
    const template = settings.get().templates[0]
    assert.equal(template.proofread, undefined)
    assert.equal(settings.get().proofread.applyMode, 'comment')
})

test('模板：新安装自动创建「公文」模板并设为当前', () => {
    const settings = loadSettings(null)
    const list = settings.getTemplates()

    assert.equal(list.length, 1)
    assert.equal(list[0].name, '公文')
    assert.equal(settings.getActiveTemplateId(), list[0].id)
    assert.equal(settings.getActiveTemplateName(), '公文')
    assert.equal(settings.get().templates[0].page.top, 37)
})

test('模板：旧设置升级后首个模板沿用当前页面、字体和规则', () => {
    const store = createStore({
        version: 3,
        page: { top: 40 },
        fonts: { body: { name: '宋体', size: 14 } },
        rules: [{ id: 'body', name: '旧正文' }]
    })
    const settings = loadSettings(null, store)
    const template = settings.get().templates[0]

    assert.equal(template.name, '公文')
    assert.equal(template.page.top, 40)
    assert.equal(template.fonts.body.name, '宋体')
    assert.equal(template.rules[0].name, '旧正文')
    assert.equal(settings.get().page.top, 40)

    const saved = JSON.parse(store.data.get(KEY))
    assert.equal(saved.templates.length, 1)
    assert.equal(saved.activeTemplateId, saved.templates[0].id)
})

test('模板：保存设置会同步到当前模板', () => {
    const settings = loadSettings(null)
    const current = settings.get()
    current.page.top = 30
    current.fonts.body.name = '方正仿宋'
    current.general.latinFont = '仿宋'
    settings.save(current)

    const template = settings.get().templates[0]
    assert.equal(template.page.top, 30)
    assert.equal(template.fonts.body.name, '方正仿宋')
    assert.equal(template.latinFont, '仿宋')
})

test('段首式标题：旧模板缺少规则时默认开启，手动关闭后切换模板与重载仍保留', () => {
    const localStorage = createStore({ rules: [{ id: 'body' }], rulesVersion: 4 })
    function open() {
        const sandbox = createSandbox({ localStorage, GwApi: {} })
        loadScript(sandbox, 'js/settings.js')
        loadScript(sandbox, 'js/rules.js')
        return sandbox
    }
    const { GwSettings, GwRules } = open()
    const firstId = GwSettings.getActiveTemplateId()
    const second = GwSettings.createTemplate('简报')
    const partial = rule => rule.id === 'headingPartial'
    const rules = GwRules.getRules()
    assert.equal(rules.find(partial).enabled, true)
    assert.ok(GwSettings.get().templates.every(t => t.rules.find(partial).enabled))
    rules.find(partial).enabled = false
    GwRules.saveRules(rules, {}, { activeTemplateId: second.id, revision: GwSettings.revision() })
    assert.equal(GwRules.getRules().find(partial).enabled, false)
    assert.equal(GwSettings.switchTemplate(firstId), true)
    assert.equal(GwRules.getRules().find(partial).enabled, true)
    assert.equal(GwSettings.switchTemplate(second.id), true)
    assert.equal(open().GwRules.getRules().find(partial).enabled, false)
    GwRules.saveRules(GwRules.DEFAULT_RULES, {}, { activeTemplateId: second.id })
    assert.equal(open().GwRules.getRules().find(partial).enabled, true)
})

test('模板：新建复制当前模板并切换，互不影响', () => {
    const settings = loadSettings(null)
    const firstId = settings.getActiveTemplateId()
    const created = settings.createTemplate('方案')

    assert.equal(created.name, '方案')
    assert.equal(settings.getActiveTemplateId(), created.id)

    const current = settings.get()
    current.page.top = 20
    current.rules = [{ id: 'body', name: '方案正文' }]
    settings.save(current)

    assert.equal(settings.switchTemplate(firstId), true)
    assert.equal(settings.get().page.top, 37)
    assert.equal(settings.get().rules.length, 0)

    assert.equal(settings.switchTemplate(created.id), true)
    assert.equal(settings.get().page.top, 20)
    assert.equal(settings.get().rules[0].name, '方案正文')
    assert.equal(settings.getTemplates().length, 2)
})

test('模板：新建重名自动加序号，重命名不允许重名', () => {
    const settings = loadSettings(null)
    const first = settings.createTemplate('方案')
    const second = settings.createTemplate('方案')

    assert.equal(first.name, '方案')
    assert.equal(second.name, '方案 2')
    assert.equal(settings.renameTemplate(first.id, '方案 2'), false)
    assert.equal(settings.renameTemplate(first.id, '方案乙'), true)
    assert.equal(settings.getActiveTemplateName(), '方案 2')
})

test('模板：删除当前模板后切回剩余模板，最后一套不能删除', () => {
    const settings = loadSettings(null)
    const firstId = settings.getActiveTemplateId()
    const created = settings.createTemplate('方案')

    assert.equal(settings.removeTemplate(created.id), true)
    assert.equal(settings.getActiveTemplateId(), firstId)
    assert.equal(settings.getTemplates().length, 1)
    assert.equal(settings.removeTemplate(firstId), false)
})

test('设置合并：设置页保存页面与字体，不覆盖并发写入的校对和模板', () => {
    const store = createStore()
    const windowA = loadSettings(null, store)
    const windowB = loadSettings(null, store)
    const stale = JSON.parse(JSON.stringify(windowA.get()))
    const activeTemplateId = windowA.getActiveTemplateId()

    windowB.createTemplate('方案')
    windowB.switchTemplate(activeTemplateId)
    const b = windowB.get()
    b.proofread.applyMode = 'comment'
    b.proofread.ai.providers = [{ id: 'local', name: '本地' }]
    b.general.speakRate = 1.6
    windowB.save(b)

    stale.page.top = 30
    stale.fonts.body.name = '方正仿宋'
    stale.general.latinFont = '仿宋'
    windowA.patch({
        page: stale.page,
        fonts: stale.fonts,
        general: { latinFont: stale.general.latinFont, numberFont: stale.general.numberFont }
    })

    const merged = windowA.get()
    assert.equal(merged.page.top, 30)
    assert.equal(merged.fonts.body.name, '方正仿宋')
    assert.equal(merged.general.latinFont, '仿宋')
    assert.equal(merged.proofread.applyMode, 'comment')
    assert.deepEqual(JSON.parse(JSON.stringify(merged.proofread.ai.providers)), [{ id: 'local', name: '本地' }])
    assert.equal(merged.general.speakRate, 1.6)
    assert.equal(merged.templates.length, 2)
    assert.equal(merged.activeTemplateId, activeTemplateId)
    assert.equal(merged.templates[0].page.top, 30)
    assert.equal(merged.templates[0].fonts.body.name, '方正仿宋')
    assert.equal(merged.templates[0].latinFont, '仿宋')
})

test('设置合并：常规页保存只写自身字段，保留并发字体与校对设置', () => {
    const store = createStore()
    const windowA = loadSettings(null, store)
    const windowB = loadSettings(null, store)

    windowB.patch({
        general: { latinFont: '楷体', numberFont: '楷体' },
        proofread: { applyMode: 'comment' }
    })
    windowA.patch({
        general: {
            speakRate: 1.5,
            speakVoice: 'Microsoft Huihui',
            imageScale: 0.5,
            imageFormat: 'jpg',
            redHeaderNumber: false,
            autoCheckUpdate: false
        },
        rulesIncludeTables: true
    })

    const merged = windowA.get()
    assert.equal(merged.general.speakRate, 1.5)
    assert.equal(merged.general.speakVoice, 'Microsoft Huihui')
    assert.equal(merged.general.imageScale, 0.5)
    assert.equal(merged.general.imageFormat, 'jpg')
    assert.equal(merged.general.redHeaderNumber, false)
    assert.equal(merged.general.autoCheckUpdate, false)
    assert.equal(merged.general.latinFont, '楷体')
    assert.equal(merged.general.numberFont, '楷体')
    assert.equal(merged.general.iconTheme, 'blue')
    assert.equal(merged.proofread.applyMode, 'comment')
    assert.equal(merged.rulesIncludeTables, true)
    assert.equal(merged.templates[0].latinFont, '楷体')
    assert.equal(merged.templates[0].rulesIncludeTables, true)
})

test('图标颜色：默认蓝色，可按常规设置切换为黑色', () => {
    const store = createStore()
    const settings = loadSettings(null, store)
    assert.equal(settings.get().general.iconTheme, 'blue')
    settings.patch({ general: { iconTheme: 'black' } })
    const loaded = loadSettings(null, store)
    assert.equal(loaded.get().general.iconTheme, 'black')
})

test('设置合并：替换规则页保存只写规则，保留并发校对设置与模板', () => {
    const store = createStore()
    const windowA = loadSettings(null, store)
    const windowB = loadSettings(null, store)

    windowB.patch({ proofread: { whitelist: ['保留项'] } })
    windowB.createTemplate('方案')
    const templatesBefore = windowB.getTemplates()

    windowA.patch({ replaceRules: ['甲 => 乙'], replaceRulesMigrated: true })

    const merged = windowA.get()
    assert.deepEqual(JSON.parse(JSON.stringify(merged.replaceRules)), ['甲 => 乙'])
    assert.equal(merged.replaceRulesMigrated, true)
    assert.deepEqual(JSON.parse(JSON.stringify(merged.proofread.whitelist)), ['保留项'])
    assert.equal(merged.templates.length, 2)
    assert.deepEqual(JSON.parse(JSON.stringify(windowA.getTemplates())), JSON.parse(JSON.stringify(templatesBefore)))
})

test('设置合并：patch 切换当前模板后按新模板回填顶层字段', () => {
    const store = createStore()
    const windowA = loadSettings(null, store)
    const firstId = windowA.getActiveTemplateId()
    const created = windowA.createTemplate('方案')
    windowA.patch({ page: { top: 25 } })

    windowA.patch({ activeTemplateId: firstId })

    assert.equal(windowA.get().activeTemplateId, firstId)
    assert.equal(windowA.get().page.top, 37)
    assert.equal(windowA.getTemplates().length, 2)
    assert.equal(created.name, '方案')
    const templates = windowA.get().templates
    assert.equal(templates[1].page.top, 25)
})

test('设置合并：活动模板已切换时拒绝写入模板字段，新模板保持原样', () => {
    const store = createStore()
    const windowA = loadSettings(null, store)
    const expected = windowA.getActiveTemplateId()
    const windowB = loadSettings(null, store)
    const created = windowB.createTemplate('方案')

    assert.throws(function () {
        windowA.patch({ page: { top: 20 }, fonts: { body: { name: '黑体' } } }, { activeTemplateId: expected })
    }, /模板已切换/)

    const merged = windowB.get()
    assert.equal(merged.activeTemplateId, created.id)
    assert.equal(merged.page.top, 37)
    assert.equal(merged.fonts.body.name, '仿宋')
    const stored = JSON.parse(store.data.get(KEY))
    assert.equal(stored.templates[1].page.top, 37)
    assert.equal(stored.templates[1].fonts.body.name, '仿宋')
    assert.equal(stored.templates[0].page.top, 37)
})

test('设置合并：活动模板未变时允许写入模板字段', () => {
    const store = createStore()
    const windowA = loadSettings(null, store)
    const expected = windowA.getActiveTemplateId()

    windowA.patch({ page: { top: 30 } }, { activeTemplateId: expected })

    assert.equal(windowA.get().page.top, 30)
    assert.equal(windowA.get().templates[0].page.top, 30)
})

test('汇编设置：全局 compile 与模板自动插入字段默认值', () => {
    const settings = loadSettings(null).get()
    assert.deepEqual(JSON.parse(JSON.stringify(settings.compile)), {
        appendToCurrent: true,
        autoPageBreak: false,
        autoBlankLine: false,
        autoToc: false
    })
    assert.equal(settings.attachmentAutoPageBreak, true)
    assert.equal(settings.attachmentAutoBlankLine, true)
    assert.equal(settings.titleAutoBlankLine, true)
    assert.equal(settings.templates[0].attachmentAutoPageBreak, true)
    assert.equal(settings.templates[0].attachmentAutoBlankLine, true)
    assert.equal(settings.templates[0].titleAutoBlankLine, true)
})

test('汇编设置：patch 全局编译字段不影响模板字段，模板快照独立保存自动插入开关', () => {
    const settings = loadSettings(null)
    const firstId = settings.getActiveTemplateId()
    settings.patch({ compile: { appendToCurrent: false, autoToc: true } })
    assert.equal(settings.get().compile.appendToCurrent, false)
    assert.equal(settings.get().compile.autoToc, true)
    assert.equal(settings.get().attachmentAutoPageBreak, true)

    settings.patch({ attachmentAutoPageBreak: true, attachmentAutoBlankLine: true, titleAutoBlankLine: true, signatureAutoBlankLine: true }, { activeTemplateId: firstId })
    const created = settings.createTemplate('方案')
    settings.patch({ attachmentAutoPageBreak: false, attachmentAutoBlankLine: false, titleAutoBlankLine: false, signatureAutoBlankLine: false }, { activeTemplateId: created.id })
    settings.patch({ activeTemplateId: firstId })

    const current = settings.get()
    assert.equal(current.compile.autoToc, true)
    assert.equal(current.compile.appendToCurrent, false)
    assert.equal(current.attachmentAutoPageBreak, true)
    assert.equal(current.attachmentAutoBlankLine, true)
    assert.equal(current.titleAutoBlankLine, true)
    assert.equal(settings.get().templates[1].attachmentAutoPageBreak, false)
    assert.equal(settings.get().templates[1].attachmentAutoBlankLine, false)
    assert.equal(settings.get().templates[1].titleAutoBlankLine, false)
})

test('单位信息：org 默认值完整、patch 合并、旧配置自动补齐且不随模板切换', () => {
    const settings = loadSettings(null)
    const org = settings.get().org
    assert.equal(org.name, '')
    assert.equal(org.mark, '文件')
    assert.deepEqual(Array.from(org.joint), [])
    assert.equal(org.useCurrentDate, false)
    assert.equal(org.words.subTitle, '')

    settings.patch({ org: { name: 'XX市应急管理局', joint: ['XX市教育局', 'XX市财政局'], words: { subTitle: '讨论稿' } } })
    settings.patch({ org: { code: '×应急', words: { position: '局长' } } })
    const merged = settings.get().org
    assert.equal(merged.name, 'XX市应急管理局')
    assert.equal(merged.code, '×应急')
    assert.deepEqual(Array.from(merged.joint), ['XX市教育局', 'XX市财政局'])
    assert.equal(merged.words.subTitle, '讨论稿')
    assert.equal(merged.words.position, '局长')
    assert.equal(merged.words.orgSuffix, '', '子键缺省由默认值补齐')

    const old = loadSettings({ version: 5, fonts: {}, rules: [] })
    assert.equal(old.get().org.mark, '文件', '旧配置自动补 org 默认')
    assert.equal(old.get().fonts.subTitle.name, '楷体')

    const templates = loadSettings(null)
    const created = templates.createTemplate('方案')
    templates.patch({ org: { name: 'XX市教育局' } })
    templates.switchTemplate(templates.get().templates[0].id)
    assert.equal(templates.get().org.name, 'XX市教育局', '切换模板后 org 保留')
    assert.equal(templates.get().templates.find(function (t) { return t.id === created.id }).org, undefined,
        'org 不进模板快照')
})

test('设置存储：写入失败返回结构化错误并保留内存副本', () => {
    const store = createStore()
    const settings = loadSettings(null, store)
    store.setItem = function () { throw new Error('QuotaExceeded') }
    settings.patch({ org: { name: 'XX市应急管理局' } })
    const err = settings.getLastError()
    assert.ok(err)
    assert.equal(err.code, 'storage-write-failed')
    assert.match(err.message, /QuotaExceeded/)
    assert.equal(settings.get().org.name, 'XX市应急管理局', '内存副本保留本次修改')
})

test('设置存储：patch 可带 revision 守卫，变更后拒绝旧快照写入', () => {
    const settings = loadSettings(null)
    const rev = settings.revision()
    settings.patch({ general: { speakRate: 1.5 } }, { revision: rev })
    assert.throws(function () {
        settings.patch({ general: { speakRate: 2 } }, { revision: rev })
    }, /设置已在其他窗口被修改/)
})

test('多单位配置：默认一套、新建复制、切换、重命名与删除', () => {
    const settings = loadSettings(null)
    const initial = settings.getOrgProfiles()
    assert.equal(initial.length, 1)
    assert.equal(initial[0].name, '默认单位')
    assert.equal(settings.getActiveOrgProfileId(), initial[0].id)

    settings.patch({ org: { name: 'XX市应急管理局', code: '×应急', mark: '文件' } })
    assert.equal(settings.get().orgProfiles[0].name, 'XX市应急管理局', '保存单位信息写入当前配置')
    assert.equal(settings.getOrgProfiles()[0].name, '默认单位', '配置名称与机关名称分开保存')

    const second = settings.createOrgProfile('市教育局')
    assert.equal(settings.getOrgProfiles().length, 2)
    assert.equal(settings.getActiveOrgProfileId(), second.id)
    assert.equal(settings.get().org.name, 'XX市应急管理局', '新建配置复制当前内容')
    settings.patch({ org: { name: 'XX市教育局', code: '×教' } })
    assert.equal(settings.get().org.name, 'XX市教育局')

    assert.equal(settings.switchOrgProfile(initial[0].id), true)
    assert.equal(settings.get().org.name, 'XX市应急管理局')
    assert.equal(settings.get().org.code, '×应急')
    assert.equal(settings.switchOrgProfile(second.id), true)
    assert.equal(settings.get().org.name, 'XX市教育局')

    assert.equal(settings.renameOrgProfile(second.id, '市教育局配置'), true)
    assert.equal(settings.renameOrgProfile(second.id, '默认单位'), false, '不允许重名')
    assert.equal(settings.getOrgProfiles().find(function (item) { return item.id === second.id }).name, '市教育局配置')

    assert.equal(settings.removeOrgProfile(second.id), true)
    assert.equal(settings.getOrgProfiles().length, 1)
    assert.equal(settings.get().org.name, 'XX市应急管理局', '删除当前配置后回退到剩余配置')
    assert.equal(settings.removeOrgProfile(initial[0].id), false, '至少保留一套')
})

test('多单位配置：旧版平铺 org 迁移为默认配置，切换模板不影响配置', () => {
    const settings = loadSettings({ version: 6, org: { name: 'XX市财政局', mark: '函' }, fonts: {}, rules: [] })
    const profiles = settings.getOrgProfiles()
    assert.equal(profiles.length, 1)
    assert.equal(profiles[0].name, 'XX市财政局')
    assert.equal(settings.get().org.mark, '函')
    const created = settings.createTemplate('方案')
    settings.patch({ org: { name: 'XX市审计局' } })
    settings.switchTemplate(settings.get().templates[0].id)
    assert.equal(settings.get().org.name, 'XX市审计局', '单位配置不随模板切换')
    assert.equal(settings.getOrgProfiles().length, 1)
    assert.equal(settings.get().templates.find(function (t) { return t.id === created.id }).orgProfiles, undefined)
})
