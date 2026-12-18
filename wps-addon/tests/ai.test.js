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
    assert.ok(providers.length >= 13)
    const deepseek = ai.getProvider(providers, 'deepseek')
    assert.equal(deepseek.baseUrl, 'https://api.deepseek.com/v1')
    assert.equal(ai.endpoint(deepseek, '/chat/completions'), 'https://api.deepseek.com/v1/chat/completions')

    const anthropic = ai.normalizeProvider({ id: 'anthropic', baseUrl: 'https://api.anthropic.com', model: 'claude-sonnet-4-5', apiKey: 'k' })
    assert.equal(ai.endpoint(anthropic, '/models'), 'https://api.anthropic.com/v1/models')
})

test('AI：内置国产渠道预设带地址、协议与默认模型', () => {
    const ai = loadAi()
    const providers = ai.resolveProviders([])
    const expected = {
        modelscope: ['openai-chat', 'https://api-inference.modelscope.cn/v1', 'Qwen/Qwen3.8-Flash-Next'],
        zhipu: ['openai-responses', 'https://open.bigmodel.cn/api/v1', 'glm-5.3'],
        volcengine: ['openai-chat', 'https://ark.cn-beijing.volces.com/api/v3', 'doubao-seed-2-1-pro-260915'],
        baidu: ['openai-chat', 'https://qianfan.baidubce.com/v2', 'deepseek-v4-flash'],
        kimi: ['openai-chat', 'https://api.moonshot.cn/v1', 'kimi-k3.1-pro'],
        qwen: ['openai-chat', 'https://dashscope.aliyuncs.com/compatible-mode/v1', 'qwen3.8-max'],
        minimax: ['openai-chat', 'https://api.minimax.cn/v1', 'MiniMax-M4'],
        stepfun: ['openai-chat', 'https://api.stepfun.com/v1', 'step-3.7-flash'],
        openrouter: ['openai-chat', 'https://openrouter.ai/api/v1', 'openrouter/free']
    }
    Object.keys(expected).forEach(function (id) {
        const provider = ai.getProvider(providers, id)
        assert.ok(provider, '缺少预设 ' + id)
        assert.equal(provider.protocol, expected[id][0], id + ' 协议')
        assert.equal(provider.baseUrl, expected[id][1], id + ' 地址')
        assert.equal(provider.model, expected[id][2], id + ' 默认模型')
        assert.equal(provider.requiresKey, true, id + ' 需要 Key')
    })
    const zhipu = ai.getProvider(providers, 'zhipu')
    assert.equal(ai.endpoint(zhipu, '/responses'), 'https://open.bigmodel.cn/api/v1/responses')
    assert.ok(zhipu.models.indexOf('glm-5.3') >= 0)
    const modelscope = ai.getProvider(providers, 'modelscope')
    assert.ok(modelscope.models.indexOf('ZhipuAI/GLM-4.7-Flash') >= 0)
    assert.ok(modelscope.models.indexOf('deepseek-ai/DeepSeek-V4.1-Flash-1214') >= 0)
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

test('AI：思考强度按协议写入请求，关闭档不改变原有参数', () => {
    const ai = loadAi()
    const chat = chatProvider(ai)
    const messages = [{ role: 'user', content: '你好' }]
    const chatBody = ai.buildRequest(chat, { temperature: 0, maxTokens: 1000 }, {
        messages: messages,
        reasoningEffort: 'medium'
    }).body
    assert.equal(chatBody.reasoning_effort, 'medium')
    assert.equal('temperature' in chatBody, false)
    assert.equal(ai.buildRequest(chat, { temperature: 0, maxTokens: 1000 }, {
        messages: messages,
        reasoningEffort: 'off'
    }).body.temperature, 0)
    assert.equal(ai.normalizeReasoningEffort('auto'), '')
    assert.equal(ai.normalizeReasoningEffort('off'), '')
    assert.equal(ai.normalizeReasoningEffort('max'), 'max')
    assert.equal(ai.buildRequest(chat, { temperature: 0, maxTokens: 1000 }, {
        messages: messages,
        reasoningEffort: 'max'
    }).body.reasoning_effort, 'high')

    const responses = ai.normalizeProvider({
        id: 'openai',
        protocol: 'openai-responses',
        baseUrl: 'https://api.openai.com/v1',
        model: 'gpt-5',
        apiKey: 'key-o'
    })
    const responsesBody = ai.buildRequest(responses, { maxTokens: 2048 }, {
        messages: messages,
        reasoningEffort: 'high'
    }).body
    assert.equal(responsesBody.reasoning.effort, 'high')
    assert.equal(responsesBody.max_output_tokens, 5120)
    assert.equal('temperature' in responsesBody, false)
    const responsesMax = ai.buildRequest(responses, { maxTokens: 2048 }, {
        messages: messages,
        reasoningEffort: 'max'
    }).body
    assert.equal(responsesMax.max_output_tokens, 9216)

    const anthropic = ai.normalizeProvider({
        id: 'anthropic',
        protocol: 'anthropic',
        baseUrl: 'https://api.anthropic.com/v1',
        model: 'claude-sonnet-4-5',
        apiKey: 'key-a'
    })
    const anthropicBody = ai.buildRequest(anthropic, { maxTokens: 2048 }, {
        messages: messages,
        reasoningEffort: 'medium'
    }).body
    assert.equal(anthropicBody.thinking.type, 'enabled')
    assert.equal(anthropicBody.thinking.budget_tokens, 2048)
    assert.equal(anthropicBody.max_tokens, 4096)
    assert.equal('temperature' in anthropicBody, false)
    const anthropicMax = ai.buildRequest(anthropic, { maxTokens: 2048 }, {
        messages: messages,
        reasoningEffort: 'max'
    }).body
    assert.equal(anthropicMax.thinking.budget_tokens, 8192)
    assert.equal(anthropicMax.max_tokens, 10240)
    assert.equal(ai.normalizeReasoningEffort('unknown'), '')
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

test('AI：模型列表地址按版本段、完整接口地址与兼容子路径给出候选', () => {
    const ai = loadAi()
    // 沙箱里的数组原型与测试环境不同，统一用字符串比较
    const urls = function (baseUrl, protocol) {
        return ai.modelEndpoints({ baseUrl: baseUrl, protocol: protocol || 'openai-chat' }).map(function (item) { return item.url }).join(',')
    }
    assert.equal(urls('https://api.example.com/v1'), 'https://api.example.com/v1/models')
    assert.equal(urls('https://api.example.com'), 'https://api.example.com/v1/models,https://api.example.com/models')
    assert.equal(urls('https://api.example.com/v1/chat/completions'), 'https://api.example.com/v1/models')
    assert.equal(urls('https://open.bigmodel.cn/api/coding/paas/v4'), [
        'https://open.bigmodel.cn/api/coding/paas/v4/models',
        'https://open.bigmodel.cn/api/coding/paas/v4/v1/models'
    ].join(','))
    assert.equal(urls('https://api.deepseek.com/anthropic', 'anthropic'), [
        'https://api.deepseek.com/anthropic/v1/models',
        'https://api.deepseek.com/anthropic/models',
        'https://api.deepseek.com/v1/models',
        'https://api.deepseek.com/models'
    ].join(','))
    assert.equal(urls('  '), '')
})

test('AI：模型列表解析兼容 data/models/顶层数组与 slug、models/ 前缀', () => {
    const ai = loadAi()
    const ids = function (data) { return ai.parseModelList(data).join(',') }
    assert.equal(ids({ data: [{ id: 'model-b' }, { id: 'model-a' }, { id: 'model-a' }, 'model-c'] }), 'model-a,model-b,model-c')
    assert.equal(ids({ models: [{ slug: 'glm-4.7' }, { name: 'models/gemini-2.0' }, { model: 'x' }, {}, { id: '' }] }), 'gemini-2.0,glm-4.7,x')
    assert.equal(ids(['m2', 'm1']), 'm1,m2')
    assert.equal(ids(null), '')
})

test('AI：模型列表遇 404 换候选地址，全部没有时提示手动填写', async () => {
    const ai = loadAi()
    const provider = ai.normalizeProvider({
        id: 'custom',
        protocol: 'anthropic',
        baseUrl: 'https://api.deepseek.com/anthropic',
        apiKey: 'key-1'
    })
    const seen = []
    ai.setTransport(function (url, init) {
        seen.push({ url: url, bearer: init.headers.Authorization || '', apiKey: init.headers['x-api-key'] || '' })
        if (url === 'https://api.deepseek.com/v1/models') return Promise.resolve(response(200, { data: [{ id: 'deepseek-chat' }] }))
        return Promise.resolve(response(404, { error: { message: 'not found' } }))
    })
    const models = await ai.listModels(provider, { timeout: 10 })
    assert.equal(models.join(','), 'deepseek-chat')
    assert.equal(seen.length, 3)
    assert.equal(seen[0].apiKey, 'key-1')
    assert.equal(seen[2].bearer, 'Bearer key-1')

    const ai2 = loadAi()
    ai2.setTransport(function () { return Promise.resolve(response(405, {})) })
    await assert.rejects(ai2.listModels(chatProvider(ai2), { timeout: 10 }), function (err) {
        assert.equal(err.kind, 'notfound')
        assert.match(err.message, /手动填写/)
        return true
    })

    const ai3 = loadAi()
    ai3.setTransport(function () { return Promise.resolve(response(401, {})) })
    await assert.rejects(ai3.listModels(chatProvider(ai3), { timeout: 10 }), function (err) {
        assert.equal(err.kind, 'auth')
        return true
    })
})

test('AI：模型列表请求被跨域拦截时探测主机可达并提示 CORS，主机不可达仍报网络错误', async () => {
    const ai = loadAi()
    let probeInit = null
    ai.setTransport(function (url, init) {
        if (init && init.mode === 'no-cors') {
            probeInit = init
            return Promise.resolve({ status: 0, ok: false, type: 'opaque' })
        }
        return Promise.reject(Object.assign(new TypeError('Failed to fetch'), { name: 'TypeError' }))
    })
    await assert.rejects(ai.listModels(chatProvider(ai), { timeout: 10 }), function (err) {
        assert.equal(err.kind, 'cors')
        assert.match(err.message, /跨域/)
        assert.match(err.message, /手动填写/)
        return true
    })
    assert.equal(probeInit.method, 'GET')
    assert.equal(probeInit.headers, undefined)

    const ai2 = loadAi()
    ai2.setTransport(function () { return Promise.reject(Object.assign(new TypeError('Failed to fetch'), { name: 'TypeError' })) })
    await assert.rejects(ai2.listModels(chatProvider(ai2), { timeout: 10 }), function (err) {
        assert.equal(err.kind, 'network')
        assert.match(err.message, /网络请求失败/)
        return true
    })
})

test('AI 请求：body 读取期间超时归类为 timeout', async () => {
    const ai = loadAi()
    const provider = chatProvider(ai)
    ai.setTransport(function (url, init) {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return new Promise(function (resolve, reject) {
                    const fail = function () {
                        reject(Object.assign(new Error('aborted'), { name: 'AbortError' }))
                    }
                    if (init.signal.aborted) fail()
                    else init.signal.addEventListener('abort', fail)
                })
            }
        })
    })
    await assert.rejects(ai.chat(provider, { timeoutMs: 20, retries: 0 }, {
        messages: [{ role: 'user', content: 'ping' }]
    }), function (err) {
        assert.equal(err.kind, 'timeout')
        assert.match(err.message, /超时/)
        return true
    })
})

test('AI 请求：body 读取期间取消归类为 canceled，读取异常归类为 network', async () => {
    const ai = loadAi()
    const provider = chatProvider(ai)
    ai.setTransport(function (url, init) {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return new Promise(function (resolve, reject) {
                    const fail = function () {
                        reject(Object.assign(new Error('aborted'), { name: 'AbortError' }))
                    }
                    if (init.signal.aborted) fail()
                    else init.signal.addEventListener('abort', fail)
                })
            }
        })
    })
    const controller = new AbortController()
    setTimeout(function () { controller.abort() }, 10)
    await assert.rejects(ai.chat(provider, { timeoutMs: 5000, retries: 0 }, {
        messages: [{ role: 'user', content: 'ping' }],
        signal: controller.signal
    }), function (err) {
        assert.equal(err.kind, 'canceled')
        assert.equal(err.message, '已取消请求。')
        return true
    })

    const ai2 = loadAi()
    ai2.setTransport(function () {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() { return Promise.reject(new Error('socket hang up')) }
        })
    })
    await assert.rejects(ai2.chat(chatProvider(ai2), { timeoutMs: 1000, retries: 0 }, {
        messages: [{ role: 'user', content: 'ping' }]
    }), function (err) {
        assert.equal(err.kind, 'network')
        return true
    })
})

test('AI 请求：429 按 Retry-After 退避后重试', async () => {
    const ai = loadAi()
    const provider = chatProvider(ai)
    let count = 0
    const started = Date.now()
    ai.setTransport(function () {
        count++
        if (count === 1) {
            return Promise.resolve({
                status: 429,
                ok: false,
                headers: {
                    get(name) { return String(name).toLowerCase() === 'retry-after' ? '0.02' : null }
                },
                text() { return Promise.resolve(JSON.stringify({ error: { message: '慢点' } })) }
            })
        }
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return Promise.resolve(JSON.stringify({
                    choices: [{ message: { content: '好了' }, finish_reason: 'stop' }]
                }))
            }
        })
    })
    const result = await ai.chat(provider, { retries: 1, timeout: 1000, retryBaseMs: 1 }, {
        messages: [{ role: 'user', content: 'ping' }],
        expectText: true
    })
    assert.equal(count, 2)
    assert.equal(result.text, '好了')
    assert.ok(Date.now() - started >= 15)
})

test('AI 截断：finish 判定覆盖 chat length 与 Responses incomplete，默认 max_tokens 提高', async () => {
    const ai = loadAi()
    assert.equal(ai.isTruncatedFinish('length'), true)
    assert.equal(ai.isTruncatedFinish('max_tokens'), true)
    assert.equal(ai.isTruncatedFinish('max_output_tokens'), true)
    assert.equal(ai.isTruncatedFinish('incomplete'), true)
    assert.equal(ai.isTruncatedFinish('stop'), false)

    const provider = chatProvider(ai)
    ai.setTransport(function () {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return Promise.resolve(JSON.stringify({
                    choices: [{ message: { content: '' }, finish_reason: 'length' }]
                }))
            }
        })
    })
    const result = await ai.chat(provider, { timeoutMs: 1000 }, {
        messages: [{ role: 'user', content: 'ping' }],
        expectText: true
    })
    assert.equal(result.finish, 'length')
    assert.equal(result.text, '')

    const responsesProvider = ai.normalizeProvider({
        id: 'openai',
        protocol: 'openai-responses',
        baseUrl: 'https://api.openai.com/v1',
        model: 'gpt-5',
        apiKey: 'k'
    })
    ai.setTransport(function () {
        return Promise.resolve({
            status: 200,
            ok: true,
            text() {
                return Promise.resolve(JSON.stringify({
                    status: 'incomplete',
                    incomplete_details: { reason: 'max_output_tokens' },
                    output: []
                }))
            }
        })
    })
    const incomplete = await ai.chat(responsesProvider, { timeoutMs: 1000 }, {
        messages: [{ role: 'user', content: 'ping' }],
        expectText: true
    })
    assert.equal(incomplete.finish, 'max_output_tokens')
    assert.equal(ai.isTruncatedFinish(incomplete.finish), true)

    const request = ai.buildRequest(provider, { batchChars: 1500 }, { messages: [{ role: 'user', content: 'ping' }] })
    assert.equal(request.body.max_tokens, 6000)
})
