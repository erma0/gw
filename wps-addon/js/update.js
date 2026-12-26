(function (global) {
    const OWNER = 'erma0'
    const REPO = 'gw'
    const API_URL = 'https://api.github.com/repos/' + OWNER + '/' + REPO + '/releases/latest'
    const RELEASES_URL = 'https://github.com/' + OWNER + '/' + REPO + '/releases'
    // 安装网页：能识别本机已装版本，「离线版」可直接更新，兼顾安装与版本信息
    const PAGE_URL = 'https://erma0.github.io/gw/'
    // 与 package.json 的 version 保持一致，测试会做校验。
    const CURRENT_VERSION = '1.4.1'
    const CHECK_KEY = 'gwUpdateCheck:v1'
    const SKIP_KEY = 'gwUpdateSkip:v1'
    const CHECK_INTERVAL = 24 * 60 * 60 * 1000
    const RETRY_INTERVAL = 6 * 60 * 60 * 1000
    const START_DELAY = 8000
    const REQUEST_TIMEOUT = 8000

    // localStorage 跨进程持久化，PluginStorage 不能；读取时取较新、较完整的记录
    function getStorages() {
        const list = []
        try {
            if (global.localStorage) list.push(global.localStorage)
        } catch (e) { }
        try {
            const storage = global.wps && global.wps.PluginStorage
            if (storage && typeof storage.getItem === 'function' && typeof storage.setItem === 'function') {
                list.push(storage)
            }
        } catch (e) { }
        return list
    }

    function readJson(key) {
        const storages = getStorages()
        let best = null
        let bestTime = 0
        for (let i = 0; i < storages.length; i++) {
            try {
                const raw = storages[i].getItem(key)
                if (!raw) continue
                const data = JSON.parse(raw)
                if (!data || typeof data !== 'object') continue
                const time = Number(data.time)
                const stamp = Number.isFinite(time) ? time : 0
                if (!best || stamp > bestTime ||
                    (stamp === bestTime && Object.keys(data).length > Object.keys(best).length)) {
                    best = data
                    bestTime = stamp
                }
            } catch (e) { }
        }
        return best
    }

    function writeJson(key, value) {
        const storages = getStorages()
        if (!storages.length) return false
        const text = JSON.stringify(value)
        let written = false
        for (let i = 0; i < storages.length; i++) {
            try {
                storages[i].setItem(key, text)
                written = true
            } catch (e) { }
        }
        return written
    }

    function parseVersion(value) {
        const text = String(value == null ? '' : value).trim().replace(/^v/i, '')
        const match = /^(\d+)(?:\.(\d+))?(?:\.(\d+))?(?:-([0-9A-Za-z.-]+))?(?:\+[0-9A-Za-z.-]+)?$/.exec(text)
        if (!match) return null
        return {
            parts: [Number(match[1]), Number(match[2] || 0), Number(match[3] || 0)],
            pre: match[4] || ''
        }
    }

    // 返回 1 表示 left 更新，-1 表示 right 更新，0 表示相同或无法比较。
    function compareVersions(left, right) {
        const a = parseVersion(left)
        const b = parseVersion(right)
        if (!a || !b) return 0
        for (let i = 0; i < a.parts.length; i++) {
            if (a.parts[i] > b.parts[i]) return 1
            if (a.parts[i] < b.parts[i]) return -1
        }
        if (!a.pre && !b.pre) return 0
        if (!a.pre) return 1
        if (!b.pre) return -1

        const aPre = a.pre.split('.')
        const bPre = b.pre.split('.')
        const length = Math.max(aPre.length, bPre.length)
        for (let i = 0; i < length; i++) {
            const x = aPre[i]
            const y = bPre[i]
            if (x === undefined) return -1
            if (y === undefined) return 1
            const xNumeric = /^\d+$/.test(x)
            const yNumeric = /^\d+$/.test(y)
            if (xNumeric && yNumeric) {
                if (Number(x) > Number(y)) return 1
                if (Number(x) < Number(y)) return -1
            } else if (xNumeric !== yNumeric) {
                return xNumeric ? -1 : 1
            } else if (x > y) {
                return 1
            } else if (x < y) {
                return -1
            }
        }
        return 0
    }

    function requestJson(url, timeout) {
        const ms = typeof timeout === 'number' ? timeout : REQUEST_TIMEOUT
        return new Promise(function (resolve, reject) {
            if (typeof global.XMLHttpRequest === 'function') {
                let xhr
                try {
                    xhr = new global.XMLHttpRequest()
                    xhr.open('GET', url, true)
                } catch (e) {
                    reject(e)
                    return
                }

                let settled = false
                let timer = null
                function finish(callback, value) {
                    if (settled) return
                    settled = true
                    if (timer !== null) {
                        clearTimeout(timer)
                        timer = null
                    }
                    callback(value)
                }

                xhr.onreadystatechange = function () {
                    if (xhr.readyState !== 4) return
                    if (xhr.status >= 200 && xhr.status < 300) {
                        try {
                            finish(resolve, JSON.parse(xhr.responseText))
                        } catch (e) {
                            finish(reject, new Error('GitHub 返回内容不是有效 JSON'))
                        }
                        return
                    }
                    const error = new Error('HTTP ' + xhr.status)
                    error.status = xhr.status
                    finish(reject, error)
                }
                xhr.onerror = function () {
                    finish(reject, new Error('网络连接失败'))
                }
                if ('timeout' in xhr) {
                    xhr.ontimeout = function () {
                        finish(reject, new Error('请求超时'))
                    }
                    try { xhr.timeout = ms } catch (e) { }
                }
                timer = setTimeout(function () {
                    try { xhr.abort() } catch (e) { }
                    finish(reject, new Error('请求超时'))
                }, ms + 500)
                try {
                    xhr.send()
                } catch (e) {
                    finish(reject, e)
                }
                return
            }

            if (typeof global.fetch === 'function') {
                let settled = false
                let timer = null
                let controller = null
                function finish(callback, value) {
                    if (settled) return
                    settled = true
                    if (timer !== null) {
                        clearTimeout(timer)
                        timer = null
                    }
                    callback(value)
                }
                if (typeof global.AbortController === 'function') {
                    controller = new global.AbortController()
                }
                timer = setTimeout(function () {
                    if (controller) {
                        try { controller.abort() } catch (e) { }
                    }
                    finish(reject, new Error('请求超时'))
                }, ms)
                const options = { method: 'GET' }
                if (controller) options.signal = controller.signal
                global.fetch(url, options).then(function (response) {
                    if (!response.ok) {
                        const error = new Error('HTTP ' + response.status)
                        error.status = response.status
                        throw error
                    }
                    return response.json()
                }).then(function (data) {
                    finish(resolve, data)
                }, function (error) {
                    finish(reject, error)
                })
                return
            }

            reject(new Error('当前环境不支持网络请求'))
        })
    }

    function markSkipped(version) {
        writeJson(SKIP_KEY, { version: version, time: Date.now() })
    }

    function isSkipped(version) {
        const data = readJson(SKIP_KEY)
        return !!data && data.version === version
    }

    function isLinux() {
        try {
            if (global.GwPlatform && typeof global.GwPlatform.detect === 'function') {
                return global.GwPlatform.detect().linux === true
            }
        } catch (e) { }
        return false
    }

    function promptUpdate(info) {
        let message = '发现新版本 ' + info.version + '（当前 ' + CURRENT_VERSION + '）。'
        if (info.notes) message += '\n\n更新内容：\n' + info.notes
        if (isLinux()) {
            message += '\n\nLinux 为实验支持。若网页无法连接 WPS，请在安装页下载 Linux 离线包。'
        }
        message += '\n\n是否打开网页安装页？'
        let open = false
        try {
            open = global.confirm(message)
        } catch (e) { }
        // 同一个版本只提醒一次，避免每次启动都弹窗。
        markSkipped(info.version)
        if (!open) return
        const api = global.GwApi
        if (api && typeof api.openUrl === 'function') api.openUrl(PAGE_URL)
    }

    function friendlyError(error) {
        if (error && error.status === 404) return 'GitHub 上还没有可用的 Release。'
        if (error && error.status === 403) return 'GitHub 请求次数受限，请稍后再试。'
        return (error && error.message) ? error.message : String(error)
    }

    const NOTE_MAX_LINES = 12
    const NOTE_MAX_LINE_CHARS = 120

    function stripMarkdown(text) {
        return String(text == null ? '' : text)
            .replace(/`([^`]+)`/g, '$1')
            .replace(/\*\*([^*]+)\*\*/g, '$1')
            .trim()
    }

    function clipNoteLine(text) {
        return text.length > NOTE_MAX_LINE_CHARS ? text.slice(0, NOTE_MAX_LINE_CHARS - 1) + '…' : text
    }

    // 从 Release 正文中取「更新内容」段，转成原生提示框可读的纯文本。
    function releaseNotes(body) {
        const lines = String(body || '').replace(/\r\n?/g, '\n').split('\n')
        let started = false
        const notes = []
        for (let i = 0; i < lines.length; i++) {
            const line = lines[i].trim()
            if (!started) {
                if (/^###\s+更新内容\s*$/.test(line)) started = true
                continue
            }
            if (/^<!--\s*\/?\s*changelog-end\s*-->/i.test(line)) break
            if (/^###\s+推荐方式/.test(line)) break
            if (!line || /^-{3,}$/.test(line)) continue
            const heading = /^#{3,4}\s+(.+)$/.exec(line)
            if (heading) {
                notes.push('【' + stripMarkdown(heading[1]) + '】')
                continue
            }
            const bullet = /^[-*]\s+(.+)$/.exec(line)
            if (bullet) {
                notes.push('· ' + clipNoteLine(stripMarkdown(bullet[1])))
                continue
            }
            notes.push(clipNoteLine(stripMarkdown(line)))
        }
        if (!notes.length) return ''
        if (notes.length > NOTE_MAX_LINES) {
            return notes.slice(0, NOTE_MAX_LINES).join('\n') + '\n…'
        }
        return notes.join('\n')
    }

    function check(options) {
        const opts = options || {}
        const manual = opts.manual === true
        const now = Date.now()

        if (!manual) {
            const last = readJson(CHECK_KEY)
            if (last && last.retryAt && now < Number(last.retryAt)) {
                return Promise.resolve({ state: 'throttled' })
            }
            if (last && last.time && now - Number(last.time) < CHECK_INTERVAL) {
                return Promise.resolve({ state: 'throttled' })
            }
        }

        return requestJson(API_URL, REQUEST_TIMEOUT).then(function (data) {
            const tag = String((data && data.tag_name) || '').trim()
            const version = tag.replace(/^v/i, '')
            if (!version || !parseVersion(version)) {
                throw new Error('GitHub Release 缺少有效版本号')
            }
            const notes = releaseNotes(data && data.body)
            const info = {
                version: version,
                tag: tag,
                name: String((data && data.name) || ''),
                url: String((data && data.html_url) || RELEASES_URL),
                notes: notes
            }
            writeJson(CHECK_KEY, { time: Date.now(), latest: version, url: info.url })

            if (compareVersions(version, CURRENT_VERSION) > 0) {
                if (manual || !isSkipped(version)) promptUpdate(info)
                return { state: 'update', latest: version, url: info.url, notes: notes }
            }

            if (manual) {
                let message = '当前已是最新版本（' + CURRENT_VERSION + '）。'
                if (notes) message += '\n\n更新内容：\n' + notes
                global.alert(message)
            }
            return { state: 'latest', latest: version, notes: notes }
        }).catch(function (error) {
            const message = (error && error.message) ? error.message : String(error)
            const failedAt = Date.now()
            writeJson(CHECK_KEY, {
                time: failedAt,
                error: message,
                retryAt: failedAt + RETRY_INTERVAL
            })
            if (manual) global.alert('检查更新失败（当前 ' + CURRENT_VERSION + '）：' + friendlyError(error))
            else {
                try {
                    if (global.GwPlatform && typeof global.GwPlatform.recordFailure === 'function') {
                        global.GwPlatform.recordFailure('update', message)
                    }
                } catch (e) { }
                try {
                    if (global.GwApi && typeof global.GwApi.notify === 'function') {
                        global.GwApi.notify('启动检查更新失败：' + friendlyError(error), 3000)
                    }
                } catch (e) { }
            }
            return { state: 'error', error: message }
        })
    }

    function schedule() {
        if (!global.GW_MAIN_PAGE || typeof setTimeout !== 'function') return
        try {
            const settings = global.GwSettings && global.GwSettings.get()
            if (settings && settings.general && settings.general.autoCheckUpdate === false) return
        } catch (e) { }
        const timer = setTimeout(function () {
            check({ manual: false })
        }, START_DELAY)
        if (timer && typeof timer.unref === 'function') timer.unref()
    }

    global.GwUpdate = {
        version: CURRENT_VERSION,
        repo: OWNER + '/' + REPO,
        apiUrl: API_URL,
        releasesUrl: RELEASES_URL,
        pageUrl: PAGE_URL,
        compareVersions: compareVersions,
        check: check,
        schedule: schedule
    }
})(window)
