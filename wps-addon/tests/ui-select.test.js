const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const { ROOT } = require('./helpers/load-addon')

function read(relativePath) {
    return fs.readFileSync(path.join(ROOT, relativePath), 'utf8')
}

test('自定义下拉：含原生 select 的页面都加载 ui-select.js', () => {
    const uiDir = path.join(ROOT, 'ui')
    fs.readdirSync(uiDir).filter(function (name) {
        return /\.html$/i.test(name)
    }).forEach(function (name) {
        const html = fs.readFileSync(path.join(uiDir, name), 'utf8')
        if (!/<select[\s>]/i.test(html)) return
        assert.ok(html.indexOf('ui-select.js') >= 0, name + ' 含原生 select，但未加载 ui-select.js')
    })
    const proofread = read('ui/proofread.html')
    assert.ok(proofread.indexOf('ui-select.js') >= 0, 'proofread.html 动态生成的下拉框需要 ui-select.js')
})

test('自定义下拉：脚本具备键盘操作与原生值同步能力', () => {
    const source = read('ui/ui-select.js')
    assert.match(source, /global\.GwSelect\s*=/)
    assert.match(source, /ArrowDown/)
    assert.match(source, /Escape/)
    assert.match(source, /MutationObserver/)
    assert.match(source, /ui-select-native/)
})

test('自定义下拉：全局样式统一隐藏原生 select 并提供浮层样式', () => {
    const css = read('ui/base.css')
    assert.match(css, /select\.ui-select-native\s*\{/)
    assert.match(css, /\.ui-select-menu\s*\{/)
    assert.match(css, /\.ui-select-option\s*\{/)
})

test('校对对话：输入区提供上下文与思考强度，消息支持右键复制', () => {
    const html = read('ui/proofread.html')
    const css = read('ui/proofread.css')
    const script = read('ui/proofread.js')
    assert.match(html, /id="btnChatContext"/)
    assert.match(html, /id="btnChatReasoning"/)
    assert.match(html, /id="chatContextValue"/)
    assert.match(html, /id="chatReasoningValue"/)
    assert.equal(html.indexOf('chatHint'), -1)
    assert.match(css, /user-select:\s*text/)
    assert.match(css, /\.pr-context-menu/)
    assert.match(script, /openChatCopyMenu/)
    assert.match(script, /reasoningEffort:\s*chatOptions\.reasoning/)
    assert.match(script, /getChatContextLimits/)
    assert.match(html, /chatReasoningValue[^>]*>关闭</)
    assert.match(script, /label: '最大'/)
})

test('汇编收尾区：自动生成目录开关与一键排版使用独立卡片样式', () => {
    const html = read('ui/compile.html')
    const css = read('ui/compile.css')
    assert.match(html, /class="cp-option-row"/)
    assert.match(html, /class="cp-option-track"/)
    assert.match(html, /cp-btn-cancel/)
    assert.match(css, /\.cp-option-track/)
    assert.match(css, /\.cp-footer\s*\{[\s\S]*?align-items:\s*stretch/)
})

test('排版规则：自定义下拉不暴露内置识别类型', () => {
    const select = read('ui/rules.html').match(/<select id="matchType"[\s\S]*?<\/select>/)[0]
    assert.match(select, /value="regex"/)
    assert.doesNotMatch(select, /value="(?:recognizer|partial|context)"/)
})

test('汇编侧栏：在排版入口之前加载结构化识别与计划模块', () => {
    const html = read('ui/compile.html')
    const scripts = Array.from(html.matchAll(/<script src="\.\.\/js\/([^"]+)"/g), m => m[1])
    const rules = scripts.indexOf('rules.js')
    assert.ok(rules > 0)
    for (const name of ['platform', 'paragraph', 'orgprofile', 'recognizer', 'formatplan']) {
        assert.ok(scripts.slice(0, rules).includes(name + '.js'), name)
    }
})
