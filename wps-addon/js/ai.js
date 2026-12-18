(function (global) {
    const PRESETS = [
        {
            id: 'deepseek', name: 'DeepSeek', protocol: 'openai-chat',
            baseUrl: 'https://api.deepseek.com/v1', model: '', requiresKey: true
        },
        {
            id: 'siliconflow', name: '硅基流动', protocol: 'openai-chat',
            baseUrl: 'https://api.siliconflow.cn/v1', model: '', requiresKey: true
        },
        {
            id: 'modelscope', name: '魔搭 ModelScope', protocol: 'openai-chat',
            baseUrl: 'https://api-inference.modelscope.cn/v1', model: 'Qwen/Qwen3.8-Flash-Next',
            models: ['Qwen/Qwen3.8-Flash-Next', 'ZhipuAI/GLM-4.7-Flash', 'deepseek-ai/DeepSeek-V4.1-Flash-1214', 'moonshotai/Kimi-K3.1-Pro'], requiresKey: true
        },
        {
            id: 'zhipu', name: '智谱 GLM', protocol: 'openai-responses',
            baseUrl: 'https://open.bigmodel.cn/api/v1', model: 'glm-5.3',
            models: ['glm-5.3', 'glm-5.3-flash', 'glm-5-turbo'], requiresKey: true
        },
        {
            id: 'volcengine', name: '火山方舟', protocol: 'openai-chat',
            baseUrl: 'https://ark.cn-beijing.volces.com/api/v3', model: 'doubao-seed-2-1-pro-260915',
            models: ['doubao-seed-2-1-pro-260915'], requiresKey: true
        },
        {
            id: 'baidu', name: '百度千帆', protocol: 'openai-chat',
            baseUrl: 'https://qianfan.baidubce.com/v2', model: 'deepseek-v4-flash',
            models: ['deepseek-v4-flash'], requiresKey: true
        },
        {
            id: 'kimi', name: 'Kimi', protocol: 'openai-chat',
            baseUrl: 'https://api.moonshot.cn/v1', model: 'kimi-k3.1-pro',
            models: ['kimi-k3.1-pro', 'kimi-k3.1-pro-highspeed', 'kimi-k3'], requiresKey: true
        },
        {
            id: 'qwen', name: '通义千问', protocol: 'openai-chat',
            baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1', model: 'qwen3.8-max',
            models: ['qwen3.8-max', 'qwen3.8-flash', 'qwen3.7-plus'], requiresKey: true
        },
        {
            id: 'minimax', name: 'MiniMax', protocol: 'openai-chat',
            baseUrl: 'https://api.minimax.cn/v1', model: 'MiniMax-M4',
            models: ['MiniMax-M4', 'MiniMax-M3.1-Flash'], requiresKey: true
        },
        {
            id: 'stepfun', name: '阶跃星辰', protocol: 'openai-chat',
            baseUrl: 'https://api.stepfun.com/v1', model: 'step-3.7-flash',
            models: ['step-3.7-flash', 'step-3.5-flash-2603', 'step-3.5-flash'], requiresKey: true
        },
        {
            id: 'openrouter', name: 'OpenRouter', protocol: 'openai-chat',
            baseUrl: 'https://openrouter.ai/api/v1', model: 'openrouter/free',
            models: ['openrouter/free', 'z-ai/glm-5.3:free'], requiresKey: true
        },
        {
            id: 'openai', name: 'OpenAI', protocol: 'openai-responses',
            baseUrl: 'https://api.openai.com/v1', model: '', requiresKey: true
        },
        {
            id: 'anthropic', name: 'Claude', protocol: 'anthropic',
            baseUrl: 'https://api.anthropic.com/v1', model: '', requiresKey: true
        },
        {
            id: 'local', name: '本地', protocol: 'openai-chat',
            baseUrl: 'http://127.0.0.1:11434/v1', model: '', requiresKey: false
        },
        {
            id: 'custom', name: '自定义', protocol: 'openai-chat',
            baseUrl: '', model: '', requiresKey: true
        }
    ]

    const PROTOCOLS = [
        { id: 'openai-chat', label: 'OpenAI Chat Completions' },
        { id: 'openai-responses', label: 'OpenAI Responses' },
        { id: 'anthropic', label: 'Anthropic Messages' }
    ]

    let transport = null

    function setTransport(fn) {
        transport = typeof fn === 'function' ? fn : null
    }

    function defaultTransport(url, init) {
        if (typeof global.fetch !== 'function') {
            const err = new Error('当前环境不支持网络请求')
            err.kind = 'network'
            throw err
        }
        return global.fetch(url, init)
    }

    function normalizeBaseUrl(url) {
        return String(url == null ? '' : url).trim().replace(/\/+$/, '')
    }

    function normalizeProvider(input) {
        const item = input || {}
        let preset = null
        for (let i = 0; i < PRESETS.length; i++) {
            if (PRESETS[i].id === item.id) { preset = PRESETS[i]; break }
        }
        const base = preset || {}
        const id = item.id || base.id || 'custom'
        const protocol = item.protocol || base.protocol || 'openai-chat'
        const rawBaseUrl = item.baseUrl != null && item.baseUrl !== '' ? item.baseUrl : (base.baseUrl || '')
        const requiresKey = item.requiresKey != null ? !!item.requiresKey
            : (id === 'local' ? false : (base.requiresKey != null ? base.requiresKey : true))
        const model = item.model != null && item.model !== '' ? String(item.model) : (base.model || '')
        const headers = item.headers && typeof item.headers === 'object' && !Array.isArray(item.headers)
            ? item.headers : {}
        return {
            id: id,
            name: item.name || base.name || '自定义',
            protocol: protocol,
            baseUrl: normalizeBaseUrl(rawBaseUrl),
            apiKey: typeof item.apiKey === 'string' ? item.apiKey : '',
            model: model,
            lastModel: item.lastModel != null ? String(item.lastModel) : model,
            models: Array.isArray(item.models) ? item.models.slice() : [],
            headers: headers,
            requiresKey: requiresKey,
            temperature: typeof item.temperature === 'number' ? item.temperature : undefined,
            maxTokens: typeof item.maxTokens === 'number' ? item.maxTokens : undefined,
            extraBody: item.extraBody && typeof item.extraBody === 'object' ? item.extraBody : {}
        }
    }

    function resolveProviders(savedList) {
        const saved = Array.isArray(savedList) ? savedList : []
        const byId = {}
        for (let i = 0; i < saved.length; i++) {
            if (saved[i] && saved[i].id) byId[saved[i].id] = saved[i]
        }
        const result = []
        const used = {}
        for (let i = 0; i < PRESETS.length; i++) {
            const preset = PRESETS[i]
            result.push(normalizeProvider(Object.assign({}, preset, byId[preset.id] || {})))
            used[preset.id] = true
        }
        for (let i = 0; i < saved.length; i++) {
            const item = saved[i]
            if (item && item.id && !used[item.id]) {
                result.push(normalizeProvider(item))
                used[item.id] = true
            }
        }
        return result
    }

    function getProvider(providers, id) {
        const list = Array.isArray(providers) ? providers : []
        for (let i = 0; i < list.length; i++) {
            if (list[i].id === id) return list[i]
        }
        return list[0] || null
    }

    function needsApiKey(provider) {
        if (!provider) return true
        if (provider.requiresKey === false) return false
        return provider.id !== 'local'
    }

    function isConfigured(provider) {
        if (!provider) return false
        if (!provider.baseUrl || !provider.model) return false
        if (needsApiKey(provider) && !provider.apiKey) return false
        return true
    }

    function endpoint(provider, path) {
        let base = normalizeBaseUrl(provider.baseUrl)
        if (!base) return ''
        if (provider.protocol === 'anthropic' && !/\/v1$/.test(base)) base += '/v1'
        return base + path
    }

    function buildHeaders(provider, aiSettings) {
        const settings = aiSettings || {}
        const headers = { 'Content-Type': 'application/json' }
        const extras = [provider.headers, settings.headers]
        for (let i = 0; i < extras.length; i++) {
            const extra = extras[i] || {}
            for (let key in extra) {
                if (Object.prototype.hasOwnProperty.call(extra, key)) headers[key] = String(extra[key])
            }
        }
        if (provider.protocol === 'anthropic') {
            if (provider.apiKey) headers['x-api-key'] = provider.apiKey
            headers['anthropic-version'] = headers['anthropic-version'] || '2023-06-01'
            headers['anthropic-dangerous-direct-browser-access'] = 'true'
        } else if (provider.apiKey) {
            headers['Authorization'] = 'Bearer ' + provider.apiKey
        }
        return headers
    }

    const REASONING_BUDGETS = { low: 1024, medium: 2048, high: 4096, max: 8192 }
    // OpenAI 兼容接口的 effort 最高公开值为 high，max 档在思考预算上继续加码
    const REASONING_EFFORTS = { low: 'low', medium: 'medium', high: 'high', max: 'high' }

    function normalizeReasoningEffort(value) {
        const key = String(value == null ? '' : value).trim().toLowerCase()
        return Object.prototype.hasOwnProperty.call(REASONING_BUDGETS, key) ? key : ''
    }

    function buildRequest(provider, aiSettings, options) {
        const opts = options || {}
        const settings = aiSettings || {}
        const messages = Array.isArray(opts.messages) ? opts.messages.slice() : []
        const reasoningEffort = normalizeReasoningEffort(opts.reasoningEffort != null
            ? opts.reasoningEffort : settings.reasoningEffort)
        const temperature = opts.temperature != null ? opts.temperature
            : (provider.temperature != null ? provider.temperature
                : (settings.temperature != null ? settings.temperature : 0))
        function autoMaxTokens() {
            const batchChars = Number(settings.batchChars) > 0 ? Number(settings.batchChars) : 1500
            return Math.min(8192, Math.max(2048, batchChars * 4))
        }
        const maxTokens = opts.maxTokens != null ? opts.maxTokens
            : (provider.maxTokens != null ? provider.maxTokens
                : (Number(settings.maxTokens) > 0 ? Number(settings.maxTokens) : autoMaxTokens()))
        let path = '/chat/completions'
        let body = {}
        if (provider.protocol === 'openai-responses') {
            path = '/responses'
            body = {
                model: provider.model,
                input: messages.map(function (message) {
                    return { role: message.role, content: message.content }
                })
            }
            if (opts.system) body.instructions = opts.system
            if (maxTokens > 0) body.max_output_tokens = maxTokens
            if (reasoningEffort) {
                body.reasoning = { effort: REASONING_EFFORTS[reasoningEffort] }
                const room = 1024 + REASONING_BUDGETS[reasoningEffort]
                body.max_output_tokens = Math.max(Number(body.max_output_tokens) || 0, room)
            } else {
                body.temperature = temperature
            }
        } else if (provider.protocol === 'anthropic') {
            path = '/messages'
            const chatMessages = messages.filter(function (message) {
                return message.role === 'user' || message.role === 'assistant'
            }).map(function (message) {
                return { role: message.role, content: message.content }
            })
            body = {
                model: provider.model,
                max_tokens: maxTokens > 0 ? maxTokens : 2048,
                messages: chatMessages
            }
            if (opts.system) body.system = opts.system
            if (reasoningEffort) {
                const budget = REASONING_BUDGETS[reasoningEffort]
                body.thinking = { type: 'enabled', budget_tokens: budget }
                body.max_tokens = Math.max(1, body.max_tokens) + budget
            } else {
                body.temperature = temperature
            }
        } else {
            path = '/chat/completions'
            const chatMessages = []
            if (opts.system) chatMessages.push({ role: 'system', content: opts.system })
            for (let i = 0; i < messages.length; i++) {
                chatMessages.push({ role: messages[i].role, content: messages[i].content })
            }
            body = {
                model: provider.model,
                messages: chatMessages
            }
            if (reasoningEffort) body.reasoning_effort = REASONING_EFFORTS[reasoningEffort]
            else body.temperature = temperature
            if (maxTokens > 0) body.max_tokens = maxTokens
        }
        const bodies = [settings.extraBody, provider.extraBody]
        for (let i = 0; i < bodies.length; i++) {
            const extraBody = bodies[i] || {}
            for (let key in extraBody) {
                if (Object.prototype.hasOwnProperty.call(extraBody, key)) body[key] = extraBody[key]
            }
        }
        if (opts.stream) body.stream = true
        const request = {
            url: endpoint(provider, path),
            method: 'POST',
            headers: buildHeaders(provider, settings),
            body: body
        }
        if (provider.protocol === 'openai-chat' || provider.protocol === 'openai-responses') {
            // 默认不显式发送 stream=false，部分服务商不识别该字段
        }
        return request
    }

    function parseResponse(provider, data) {
        const payload = data || {}
        if (provider.protocol === 'anthropic') {
            let text = ''
            const content = Array.isArray(payload.content) ? payload.content : []
            for (let i = 0; i < content.length; i++) {
                if (content[i] && content[i].type === 'text' && typeof content[i].text === 'string') {
                    text += content[i].text
                }
            }
            const usage = payload.usage || {}
            return {
                text: text,
                finish: payload.stop_reason || '',
                usage: { input: usage.input_tokens || 0, output: usage.output_tokens || 0 }
            }
        }
        if (provider.protocol === 'openai-responses') {
            let text = typeof payload.output_text === 'string' ? payload.output_text : ''
            if (!text && Array.isArray(payload.output)) {
                for (let i = 0; i < payload.output.length; i++) {
                    const item = payload.output[i]
                    if (!item || item.type !== 'message' || !Array.isArray(item.content)) continue
                    for (let j = 0; j < item.content.length; j++) {
                        const part = item.content[j]
                        if (part && part.type === 'output_text' && typeof part.text === 'string') {
                            text += part.text
                        }
                    }
                }
            }
            const usage = payload.usage || {}
            let finish = payload.status || ''
            if (payload.incomplete_details && payload.incomplete_details.reason) finish = payload.incomplete_details.reason
            return {
                text: text,
                finish: finish === 'completed' ? 'stop' : finish,
                usage: { input: usage.input_tokens || 0, output: usage.output_tokens || 0 }
            }
        }
        const choice = Array.isArray(payload.choices) && payload.choices[0] ? payload.choices[0] : {}
        const message = choice.message || {}
        let content = message.content
        let text = ''
        if (typeof content === 'string') text = content
        else if (Array.isArray(content)) {
            for (let i = 0; i < content.length; i++) {
                if (content[i] && typeof content[i].text === 'string') text += content[i].text
            }
        }
        const usage = payload.usage || {}
        return {
            text: text,
            finish: choice.finish_reason || '',
            usage: { input: usage.prompt_tokens || 0, output: usage.completion_tokens || 0 }
        }
    }

    function isTruncatedFinish(finish) {
        const value = String(finish || '').toLowerCase()
        return value === 'length' || value === 'max_tokens' || value === 'max_output_tokens' || value === 'incomplete'
    }

    function makeError(kind, message, status) {
        const err = new Error(message)
        err.kind = kind
        if (status != null) err.status = status
        return err
    }

    function extractErrorDetail(data, rawText) {
        if (data && data.error) {
            if (typeof data.error === 'string') return data.error
            if (typeof data.error.message === 'string') return data.error.message
        }
        if (data && typeof data.message === 'string') return data.message
        if (typeof rawText === 'string' && rawText.length && rawText.length < 300) return rawText.trim()
        return ''
    }

    function classifyHttpError(status, data, rawText) {
        const detail = extractErrorDetail(data, rawText)
        const suffix = detail ? '（' + detail + '）' : ''
        if (status === 401 || status === 403) {
            return makeError('auth', 'API Key 无效、已过期或无权限，请到设置中检查密钥。' + suffix, status)
        }
        if (status === 404) {
            return makeError('notfound', '接口或模型不存在，请检查渠道地址与模型名。' + suffix, status)
        }
        if (status === 429) {
            return makeError('ratelimit', '请求过于频繁或额度不足，请稍后重试。' + suffix, status)
        }
        if (status === 400 || status === 422) {
            return makeError('badrequest', '请求被服务商拒绝。' + suffix, status)
        }
        if (status >= 500) {
            return makeError('server', '服务商暂时不可用（HTTP ' + status + '），请稍后重试。' + suffix, status)
        }
        return makeError('http', '请求失败（HTTP ' + status + '）。' + suffix, status)
    }

    function normalizeError(err) {
        if (!err) return makeError('unknown', '请求失败，请稍后重试。')
        if (err.kind) {
            const kept = makeError(err.kind, err.message || '请求失败', err.status)
            return kept
        }
        const name = err.name || ''
        const message = String(err.message || '')
        if (/insecure|mixed content/i.test(message)) {
            return makeError('mixed-content', '当前页面为 HTTPS，无法请求 HTTP 地址，请改用 HTTPS 渠道或本地调试。')
        }
        if (/cors|cross-origin/i.test(message)) {
            return makeError('cors', '请求被浏览器跨域策略拦截，请确认服务商允许浏览器直连或检查地址。')
        }
        if (name === 'AbortError' || /aborted|abort/i.test(message)) {
            return makeError('timeout', '请求超时或已取消，可在设置中调大超时时间后重试。')
        }
        if (/Failed to fetch|NetworkError|Load failed|fetch failed/i.test(message)) {
            return makeError('network', '网络请求失败，可能是网络不可达、跨域限制（CORS）或服务商不允许浏览器直连。')
        }
        return makeError('unknown', message || '请求失败，请稍后重试。')
    }

    function parseBody(rawText) {
        if (typeof rawText !== 'string' || !rawText) return { data: null, text: '' }
        try {
            return { data: JSON.parse(rawText), text: rawText }
        } catch (e) {
            return { data: null, text: rawText }
        }
    }

    function timeoutMsOf(settings, fallbackSeconds) {
        const s = settings || {}
        if (Number(s.timeout) > 0) return Number(s.timeout) * 1000
        if (Number(s.timeoutMs) > 0) return Number(s.timeoutMs)
        return fallbackSeconds * 1000
    }

    function isRetryable(err) {
        if (!err) return false
        return err.kind === 'network' || err.kind === 'timeout' || err.kind === 'server' || err.kind === 'ratelimit'
    }

    function retryAfterMsOf(response) {
        try {
            if (!response || !response.headers || typeof response.headers.get !== 'function') return 0
            const raw = response.headers.get('Retry-After') || response.headers.get('retry-after')
            if (!raw) return 0
            const seconds = Number(raw)
            if (!isNaN(seconds) && seconds >= 0) return Math.min(10000, seconds * 1000)
            const when = Date.parse(raw)
            if (!isNaN(when)) return Math.max(0, Math.min(10000, when - Date.now()))
        } catch (e) { }
        return 0
    }

    function waitBeforeRetry(ms, signal) {
        return new Promise(function (resolve, reject) {
            if (signal && signal.aborted) {
                reject(makeError('canceled', '已取消请求。'))
                return
            }
            let timer = null
            let onAbort = null
            const cleanup = function () {
                if (timer) clearTimeout(timer)
                if (onAbort && signal) signal.removeEventListener('abort', onAbort)
            }
            timer = setTimeout(function () { cleanup(); resolve() }, ms)
            if (signal) {
                onAbort = function () { cleanup(); reject(makeError('canceled', '已取消请求。')) }
                signal.addEventListener('abort', onAbort)
            }
        })
    }

    async function request(provider, aiSettings, options) {
        if (!provider || !isConfigured(provider)) {
            throw makeError('config', '尚未配置 AI 渠道，请先在设置中填写渠道地址、模型和 API Key。')
        }
        const settings = aiSettings || {}
        const opts = options || {}
        const retries = Math.max(0, Math.min(3, Number(settings.retries) || 0))
        const baseMs = Number(settings.retryBaseMs) > 0 ? Number(settings.retryBaseMs) : 500
        for (let attempt = 0; ; attempt++) {
            try {
                return await requestOnce(provider, settings, opts)
            } catch (err) {
                const canceled = opts.signal && opts.signal.aborted
                if (canceled || attempt >= retries || !isRetryable(err)) throw err
                // 指数退避；服务商给出 Retry-After 时取两者较大值，最长 10 秒
                let delay = Math.min(10000, baseMs * Math.pow(2, attempt))
                if (Number(err && err.retryAfterMs) > 0) {
                    delay = Math.max(delay, Math.min(10000, Number(err.retryAfterMs)))
                }
                await waitBeforeRetry(delay, opts.signal)
            }
        }
    }

    async function requestOnce(provider, aiSettings, options) {
        const settings = aiSettings || {}
        const req = buildRequest(provider, settings, options)
        if (!req.url) throw makeError('config', '渠道地址为空，请先在设置中填写 Base URL。')
        const timeout = timeoutMsOf(settings, 60)
        const controller = typeof AbortController === 'function' ? new AbortController() : null
        let timer = null
        let timedOut = false
        let externalAbort = null
        if (controller) {
            timer = setTimeout(function () { timedOut = true; controller.abort() }, timeout)
            if (options && options.signal) {
                if (options.signal.aborted) controller.abort()
                else {
                    externalAbort = function () { controller.abort() }
                    options.signal.addEventListener('abort', externalAbort)
                }
            }
        }
        const init = {
            method: req.method,
            headers: req.headers,
            body: JSON.stringify(req.body)
        }
        if (controller) init.signal = controller.signal
        const doFetch = transport || defaultTransport
        const classifyThrown = function (err) {
            const normalized = normalizeError(err)
            if (options && options.signal && options.signal.aborted) {
                normalized.kind = 'canceled'
                normalized.message = '已取消请求。'
            } else if (timedOut) {
                normalized.kind = 'timeout'
                normalized.message = '请求超时，可在设置中调大超时时间后重试。'
            } else if (normalized.kind === 'unknown') {
                normalized.kind = 'network'
                normalized.message = '请求失败或响应中断，请检查网络后重试：' + ((err && err.message) || '未知错误')
            }
            return normalized
        }
        try {
            let response
            try {
                response = await doFetch(req.url, init)
            } catch (err) {
                throw classifyThrown(err)
            }
            const status = response && typeof response.status === 'number' ? response.status : 0
            let rawText = ''
            try {
                rawText = typeof response.text === 'function' ? await response.text() : ''
            } catch (err) {
                throw classifyThrown(err)
            }
            const parsedBody = parseBody(rawText)
            const ok = response && typeof response.ok === 'boolean' ? response.ok : (status >= 200 && status < 300)
            if (!ok) {
                const httpError = classifyHttpError(status, parsedBody.data, parsedBody.text)
                const retryAfter = retryAfterMsOf(response)
                if (retryAfter > 0) httpError.retryAfterMs = retryAfter
                throw httpError
            }
            if (!parsedBody.data) {
                throw makeError('badjson', '服务商返回内容无法解析为 JSON。')
            }
            const result = parseResponse(provider, parsedBody.data)
            if (options && options.expectText && !result.text && !isTruncatedFinish(result.finish)) {
                throw makeError('badjson', '模型没有返回文本内容。')
            }
            return result
        } finally {
            if (timer) clearTimeout(timer)
            if (externalAbort && options && options.signal) options.signal.removeEventListener('abort', externalAbort)
        }
    }

    async function chat(provider, aiSettings, options) {
        return request(provider, aiSettings, options)
    }

    // 渠道地址以这些兼容子路径结尾时（如 Anthropic 协议挂在子路径上），再试剥离后的根地址
    const MODEL_COMPAT_SUFFIXES = [
        '/api/claudecode', '/api/anthropic', '/apps/anthropic', '/api/coding',
        '/claudecode', '/anthropic', '/step_plan', '/coding', '/claude'
    ]

    // 模型列表接口的候选地址，按顺序尝试；root 表示剥离兼容子路径后的根地址
    function modelEndpoints(provider) {
        let base = normalizeBaseUrl(provider && provider.baseUrl)
        // 粘贴了完整接口地址时，先剥掉接口路径
        base = base.replace(/\/(chat\/completions|completions|responses|messages|models)$/, '')
        if (!base) return []
        const candidates = []
        const push = function (url, root) {
            for (let i = 0; i < candidates.length; i++) {
                if (candidates[i].url === url) return
            }
            candidates.push({ url: url, root: !!root })
        }
        if (/\/v\d+$/.test(base)) {
            // 版本段已在地址里：智谱 /api/coding/paas/v4 这类只能拼 /models
            push(base + '/models', false)
            if (!/\/v1$/.test(base)) push(base + '/v1/models', false)
        } else {
            push(base + '/v1/models', false)
            push(base + '/models', false)
        }
        for (let i = 0; i < MODEL_COMPAT_SUFFIXES.length; i++) {
            const suffix = MODEL_COMPAT_SUFFIXES[i]
            if (base.length <= suffix.length || base.slice(-suffix.length) !== suffix) continue
            const root = base.slice(0, base.length - suffix.length)
            if (/^https?:\/\/[^/]+/.test(root)) {
                push(root + '/v1/models', true)
                push(root + '/models', true)
            }
            break
        }
        return candidates
    }

    // 兼容 OpenAI / Anthropic 的 data[]、目录式 models[] 与顶层数组
    function parseModelList(data) {
        let rows = []
        if (data && Array.isArray(data.data)) rows = data.data
        else if (data && Array.isArray(data.models)) rows = data.models
        else if (Array.isArray(data)) rows = data
        const pick = function (value) {
            return typeof value === 'string' || typeof value === 'number' ? String(value) : ''
        }
        const models = []
        for (let i = 0; i < rows.length; i++) {
            const row = rows[i]
            let id = ''
            if (typeof row === 'string') id = row
            else if (row && typeof row === 'object') {
                id = pick(row.id) || pick(row.slug) || pick(row.model) || pick(row.name)
            }
            // Google 风格目录写成 models/<id>
            id = id.replace(/^models\//, '').trim()
            if (id && models.indexOf(id) < 0) models.push(id)
        }
        models.sort()
        return models
    }

    // 浏览器把跨域拦截和网络不可达都报成同一种 TypeError；再用 no-cors 请求探一次，能拿到响应（哪怕是不透明响应）就说明主机可达
    async function probeHost(doFetch, url) {
        const controller = typeof AbortController === 'function' ? new AbortController() : null
        let timer = null
        if (controller) timer = setTimeout(function () { controller.abort() }, 3000)
        try {
            const init = { method: 'GET', mode: 'no-cors', cache: 'no-store' }
            if (controller) init.signal = controller.signal
            await doFetch(url, init)
            return true
        } catch (e) {
            return false
        } finally {
            if (timer) clearTimeout(timer)
        }
    }

    async function listModels(provider, aiSettings) {
        const candidates = modelEndpoints(provider)
        if (!candidates.length) {
            throw makeError('config', '请先填写渠道地址（Base URL）。')
        }
        const settings = aiSettings || {}
        const headers = buildHeaders(provider, settings)
        delete headers['Content-Type']
        // 根地址按 OpenAI 惯例鉴权，Anthropic 兼容子路径上的 x-api-key 在那里不被识别
        const rootHeaders = Object.assign({}, headers)
        if (provider.protocol === 'anthropic' && provider.apiKey) {
            delete rootHeaders['x-api-key']
            rootHeaders.Authorization = 'Bearer ' + provider.apiKey
        }
        const timeout = timeoutMsOf(settings, 30)
        const controller = typeof AbortController === 'function' ? new AbortController() : null
        let timer = null
        let timedOut = false
        if (controller) timer = setTimeout(function () { timedOut = true; controller.abort() }, timeout)
        const doFetch = transport || defaultTransport
        const timeoutError = function () {
            return makeError('timeout', '请求超时，可在设置中调大超时时间后重试。')
        }
        try {
            for (let i = 0; i < candidates.length; i++) {
                const candidate = candidates[i]
                const init = { method: 'GET', headers: candidate.root ? rootHeaders : headers }
                if (controller) init.signal = controller.signal
                let response
                try {
                    response = await doFetch(candidate.url, init)
                } catch (err) {
                    if (timedOut) throw timeoutError()
                    const normalized = normalizeError(err)
                    if (normalized.kind === 'network' && await probeHost(doFetch, candidate.url)) {
                        if (timedOut) throw timeoutError()
                        throw makeError('cors', '接口可以访问，但被跨域策略（CORS）拦截，WPS 侧栏读不到返回内容；请让服务端或网关允许跨域访问，或手动填写模型名。')
                    }
                    throw normalized
                }
                const status = response && typeof response.status === 'number' ? response.status : 0
                let rawText = ''
                try {
                    rawText = typeof response.text === 'function' ? await response.text() : ''
                } catch (err) {
                    if (timedOut) throw timeoutError()
                    const normalized = normalizeError(err)
                    if (normalized.kind === 'unknown') normalized.kind = 'network'
                    throw normalized
                }
                const parsedBody = parseBody(rawText)
                const ok = response && typeof response.ok === 'boolean' ? response.ok : (status >= 200 && status < 300)
                if (ok) return parseModelList(parsedBody.data)
                // 404/405 说明这个地址没有模型列表，继续试下一个候选地址
                if (status !== 404 && status !== 405) throw classifyHttpError(status, parsedBody.data, parsedBody.text)
            }
            throw makeError('notfound', '该渠道未提供模型列表接口，请手动填写模型名。', 404)
        } finally {
            if (timer) clearTimeout(timer)
        }
    }

    async function testConnection(provider, aiSettings) {
        const result = await request(provider, aiSettings, {
            system: '你是连通性测试助手，只回复 ok。',
            messages: [{ role: 'user', content: 'ping' }],
            maxTokens: 16,
            expectText: true
        })
        return {
            ok: true,
            text: String(result.text || '').trim().slice(0, 40),
            usage: result.usage
        }
    }

    const api = {
        PRESETS: PRESETS,
        PROTOCOLS: PROTOCOLS,
        setTransport: setTransport,
        normalizeReasoningEffort: normalizeReasoningEffort,
        normalizeBaseUrl: normalizeBaseUrl,
        normalizeProvider: normalizeProvider,
        resolveProviders: resolveProviders,
        getProvider: getProvider,
        needsApiKey: needsApiKey,
        isConfigured: isConfigured,
        endpoint: endpoint,
        buildHeaders: buildHeaders,
        buildRequest: buildRequest,
        parseResponse: parseResponse,
        isTruncatedFinish: isTruncatedFinish,
        classifyHttpError: classifyHttpError,
        normalizeError: normalizeError,
        request: request,
        chat: chat,
        modelEndpoints: modelEndpoints,
        parseModelList: parseModelList,
        listModels: listModels,
        testConnection: testConnection
    }

    global.GwAi = api
})(window)
