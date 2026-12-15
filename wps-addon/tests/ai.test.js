const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function loadAi() {
    const sandbox = createSandbox({
        fetch() { throw new Error('测试必须注入 transport') },
        AbortController: global.AbortController,
        setTimeout: setTimeout,
        clearTimeout: clearTimeout,
        setInterval: setInterval,
        clearInterval: clearInterval
    })
    loadScript(sandbox, 'js/ai.js')
    return sandbox.GwAi
}

function response(status, data) {
    return {
        status: status,
        ok: status >= 200 && status < 300,
        text() { return Promise.resolve(JSON.stringify(data)) }
    }
}

function chatProvider(ai) {
    return ai.normalizeProvider({
        id: 'deepseek',
        protocol: 'openai-chat',
        baseUrl: 'https://api.deepseek.com/v1/',
        model: 'deepseek-chat',
        apiKey: 'key-1'
    })
}

test('AI：渠道预设补齐地址并去尾斜杠，Anthropic 自动补 /v1', () => {
    const ai = loadAi()
    const providers = ai.resolveProviders([])
    assert.ok(providers.length >= 6)
    const deepseek = ai.getProvider(providers, 'deepseek')
    assert.equal(deepseek.baseUrl, 'https://api.deepseek.com/v1')
    assert.equal(ai.endpoint(deepseek, '/chat/completions'), 'https://api.deepseek.com/v1/chat/completions')

    const anthropic = ai.normalizeProvider({ id: 'anthropic', baseUrl: 'https://api.anthropic.com', model: 'claude-sonnet-4-5', apiKey: 'k' })
    assert.equal(ai.endpoint(anthropic, '/models'), 'https://api.anthropic.com/v1/models')
})

test('AI：OpenAI Chat 请求带系统提示与鉴权，响应解析文本和用量', async () => {
    const ai = loadAi()
    const provider = chatProvider(ai)
    let captured = null
    ai.setTransport(function (url, init) {
        captured = { url: url, init: init }
        return Promise.resolve(response(200, {
            choices: [{ message: { content: 'ok' }, finish_reason: 'stop' }],
            usage: { prompt_tokens: 12, completion_tokens: 3 }
        }))
    })
    const result = await ai.chat(provider, { temperature: 0, timeout: 10 }, {
        system: '系统提示',
        messages: [{ role: 'user', content: '你好' }],
        expectText: true
    })
    assert.equal(result.text, 'ok')
    assert.equal(result.usage.input, 12)
    assert.equal(captured.url, 'https://api.deepseek.com/v1/chat/completions')
    assert.equal(captured.init.headers.Authorization, 'Bearer key-1')
    const body = JSON.parse(captured.init.body)
    assert.equal(body.messages[0].role, 'system')
    assert.equal(body.messages[0].content, '系统提示')
    assert.equal(body.model, 'deepseek-chat')
})

test('AI：Anthropic 使用 x-api-key 与必填 max_tokens', async () => {
    const ai = loadAi()
    const provider = ai.normalizeProvider({
        id: 'anthropic',
        protocol: 'anthropic',
        baseUrl: 'https://api.anthropic.com/v1',
        model: 'claude-sonnet-4-5',
        apiKey: 'key-a'
    })
    let captured = null
    ai.setTransport(function (url, init) {
        captured = { url: url, init: init }
        return Promise.resolve(response(200, {
            content: [{ type: 'text', text: '好的' }],
            stop_reason: 'end_turn',
            usage: { input_tokens: 5, output_tokens: 2 }
        }))
    })
    const result = await ai.chat(provider, { maxTokens: 0, timeout: 10 }, {
        messages: [{ role: 'user', content: '你好' }],
        expectText: true
    })
    assert.equal(result.text, '好的')
    assert.equal(captured.url, 'https://api.anthropic.com/v1/messages')
    assert.equal(captured.init.headers['x-api-key'], 'key-a')
    const body = JSON.parse(captured.init.body)
    assert.ok(body.max_tokens >= 1)
})

test('AI：Responses 协议读取 output_text 与 message 内容', async () => {
    const ai = loadAi()
    const provider = ai.normalizeProvider({
        id: 'openai',
        protocol: 'openai-responses',
        baseUrl: 'https://api.openai.com/v1',
        model: 'gpt-5',
        apiKey: 'key-o'
    })
    ai.setTransport(function () {
        return Promise.resolve(response(200, {
            status: 'completed',
            output: [{ type: 'message', content: [{ type: 'output_text', text: '结果' }] }],
            usage: { input_tokens: 8, output_tokens: 4 }
        }))
    })
    const result = await ai.chat(provider, { timeout: 10 }, {
        messages: [{ role: 'user', content: '你好' }],
        expectText: true
    })
    assert.equal(result.text, '结果')
    assert.equal(result.finish, 'stop')
})

test('AI：服务端错误重试一次后成功', async () => {
    const ai = loadAi()
    const provider = chatProvider(ai)
    let count = 0
    ai.setTransport(function () {
        count++
        if (count === 1) return Promise.resolve(response(500, { error: { message: '挂了' } }))
        return Promise.resolve(response(200, {
            choices: [{ message: { content: '恢复了' }, finish_reason: 'stop' }]
        }))
    })
    const result = await ai.chat(provider, { retries: 1, timeout: 10, retryBaseMs: 1 }, {
        messages: [{ role: 'user', content: 'ping' }],
        expectText: true
    })
    assert.equal(count, 2)
    assert.equal(result.text, '恢复了')
})

test('AI：错误分类与模型列表解析', async () => {
    const ai = loadAi()
    assert.equal(ai.classifyHttpError(401, {}, '').kind, 'auth')
    assert.equal(ai.classifyHttpError(404, {}, '').kind, 'notfound')
    assert.equal(ai.classifyHttpError(429, {}, '').kind, 'ratelimit')
    assert.equal(ai.normalizeError(Object.assign(new Error('Failed to fetch'), { name: 'TypeError' })).kind, 'network')

    const provider = chatProvider(ai)
    ai.setTransport(function () {
        return Promise.resolve(response(200, { data: [{ id: 'model-b' }, { id: 'model-a' }, { id: 'model-a' }] }))
    })
    const models = await ai.listModels(provider, { timeout: 10 })
    assert.equal(models.join(','), 'model-a,model-b')
})
