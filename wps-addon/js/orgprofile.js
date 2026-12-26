(function (global) {
    // 单位信息（公文要素）：纯函数模块，不碰 WPS 对象模型。
    // GwSettings 维护 orgProfiles 和 activeOrgProfileId，settings.org 是当前单位的字段快照。
    // 没有任何配置时，resolve 返回的文案必须与现有占位逐字一致。
    const PLACEHOLDERS = {
        redHeader: '请在此输入发文单位的名称',
        redHeaderMulti: '此处输入单位名称\r多个发文机关请回车',
        mark: '文件',
        docNumber: '××××〔20××〕×号',
        tailNote: '（此页无正文）'
    }
    const MAX_FIELD = 80

    const DEFAULTS = {
        name: '',
        shortName: '',
        code: '',
        mark: '文件',
        joint: [],
        year: '',
        seq: '',
        issueDate: '',
        printer: '',
        cc: '',
        tailNote: '',
        useCurrentDate: false,
        words: {
            orgSuffix: '',
            position: '',
            docType: '',
            subTitle: ''
        }
    }

    function trimText(value) {
        return String(value == null ? '' : value)
            .replace(/[\u3000\u00a0]/g, ' ')
            .replace(/\r\n?/g, '\n')
            .trim()
    }

    function clip(value, max) {
        const text = trimText(value)
        return text.length > max ? text.slice(0, max) : text
    }

    function splitLines(value) {
        return trimText(value).split(/[\n]+/).map(function (line) {
            return line.replace(/\s+/g, ' ').trim()
        }).filter(Boolean)
    }

    function sanitizeCode(value) {
        let code = clip(value, 20).replace(/\s+/g, '')
        // 有用户把完整文号填进机关代字时，只留代字部分
        const full = /^(.+?)[〔\[［(（【]\s*[0-9０-９]{2,4}\s*[〕\]］)）】]\s*第?\s*[0-9０-９X×]{0,4}\s*号$/.exec(code)
        if (full) code = full[1]
        return code
    }

    function sanitizeOrg(source) {
        const data = source && typeof source === 'object' ? source : {}
        const words = data.words && typeof data.words === 'object' ? data.words : {}
        const joint = new Set()
        const rawJoint = Array.isArray(data.joint) ? data.joint : splitLines(data.joint)
        rawJoint.forEach(function (item) {
            const line = clip(item, MAX_FIELD)
            if (line) joint.add(line)
        })
        const mark = clip(data.mark == null ? '' : data.mark, 8)
        const year = clip(data.year, 4).replace(/[^0-9０-９]/g, '')
        const seq = clip(data.seq, 6).replace(/[^0-9０-９X×]/g, '')
        return {
            name: clip(data.name, MAX_FIELD),
            shortName: clip(data.shortName, MAX_FIELD),
            code: sanitizeCode(data.code),
            mark: mark,
            joint: Array.from(joint),
            year: year,
            seq: seq,
            issueDate: clip(data.issueDate, 20),
            printer: clip(data.printer, MAX_FIELD),
            cc: clip(data.cc, 200),
            tailNote: clip(data.tailNote, 60),
            useCurrentDate: data.useCurrentDate === true,
            words: {
                orgSuffix: splitWordsText(words.orgSuffix),
                position: splitWordsText(words.position),
                docType: splitWordsText(words.docType),
                subTitle: splitWordsText(words.subTitle)
            }
        }
    }

    // 普通词可以共用一行。/正则/ 内的量词、字符类和转义斜杠必须原样保留。
    function splitWordsText(value) {
        const tokens = []
        trimText(value).split('\n').forEach(function (line) {
            let start = 0
            let regex = false
            let inClass = false
            for (let i = 0; i <= line.length; i++) {
                const ch = line[i]
                if (i === line.length || (!regex && /[,，、;；]/.test(ch))) {
                    const item = line.slice(start, i).trim()
                    if (item) tokens.push(item)
                    start = i + 1
                } else if (regex) {
                    if (ch === '\\') i++
                    else if (ch === '[') inClass = true
                    else if (ch === ']') inClass = false
                    else if (ch === '/' && !inClass) regex = false
                } else if (ch === '/' && !line.slice(start, i).trim()) {
                    regex = true
                }
            }
        })
        return tokens.join('\n')
    }

    function wordsOf(org) {
        const data = org && org.words ? org.words : {}
        function tokens(value) {
            const list = []
            splitWordsText(value).split('\n').forEach(function (item) {
                if (item && list.indexOf(item) < 0) list.push(item)
            })
            return list
        }
        return {
            orgSuffix: tokens(data.orgSuffix),
            position: tokens(data.position),
            docType: tokens(data.docType),
            subTitle: tokens(data.subTitle)
        }
    }

    function validateWords(org) {
        const words = wordsOf(org)
        for (let i = 0; i < words.subTitle.length; i++) {
            const token = words.subTitle[i]
            if (token.charAt(0) === '/') {
                if (token.length < 3 || !token.endsWith('/')) return '副标题自定义正则无效：' + token
                try {
                    new RegExp(token.slice(1, -1))
                } catch (e) {
                    return '副标题自定义正则无效：' + token
                }
            }
        }
        return ''
    }

    function isEmptyOrg(org) {
        const data = sanitizeOrg(org)
        return !data.name && !data.shortName && !data.code && !data.joint.length &&
            !data.year && !data.seq && !data.issueDate && !data.printer && !data.cc
    }

    function escapeRegExp(text) {
        return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    }

    function matchesUnit(text, org) {
        const value = trimText(text)
        if (!value) return false
        const data = sanitizeOrg(org)
        if (data.name && value === data.name) return true
        if (data.shortName && value === data.shortName) return true
        for (let i = 0; i < data.joint.length; i++) {
            if (value === data.joint[i]) return true
        }
        return false
    }

    function numberPattern(org) {
        const data = sanitizeOrg(org)
        if (!data.code) return null
        try {
            return new RegExp('^' + escapeRegExp(data.code) + '\\s*[〔\\[［(（【]\\s*[0-9]{2,4}\\s*[〕\\]］)）】]\\s*第?\\s*[0-9]{0,4}\\s*号$')
        } catch (e) {
            return null
        }
    }

    function formatDate(date) {
        // 允许宿主/测试框架传入其他 realm 的 Date 对象，不能只依赖 instanceof。
        const value = date && typeof date.getFullYear === 'function' ? date : new Date()
        return value.getFullYear() + '年' + (value.getMonth() + 1) + '月' + value.getDate() + '日'
    }

    function resolveYear(data, options) {
        if (data.year) return data.year
        if (data.useCurrentDate || (options && options.useCurrentDate)) {
            const now = options && options.now && typeof options.now.getFullYear === 'function'
                ? options.now : new Date()
            return String(now.getFullYear())
        }
        return ''
    }

    function resolveIssueDate(data, options) {
        if (data.issueDate) return data.issueDate
        if (data.useCurrentDate || (options && options.useCurrentDate)) {
            const now = options && options.now && typeof options.now.getFullYear === 'function'
                ? options.now : new Date()
            return formatDate(now)
        }
        return ''
    }

    // 返回 { text, lines, placeholder }；无配置时逐字回到现有占位
    function resolve(part, org, options) {
        const data = sanitizeOrg(org)
        const opts = options || {}
        if (part === 'redHeader') {
            const unit = data.name || data.shortName
            if (!unit) return { text: PLACEHOLDERS.redHeader, placeholder: true }
            const mark = data.mark === '无' ? '' : (data.mark || PLACEHOLDERS.mark)
            return { text: unit + mark, placeholder: false }
        }
        if (part === 'redHeaderMulti') {
            if (!data.joint.length) return { text: PLACEHOLDERS.redHeaderMulti, lines: [], placeholder: true }
            return { text: data.joint.join('\r'), lines: data.joint.slice(), placeholder: false }
        }
        if (part === 'mark') {
            // mark 默认“文件”不单独触发填充；选择“无”时返回空串
            if (data.mark === '无') return { text: '', placeholder: false }
            return { text: data.mark || PLACEHOLDERS.mark, placeholder: !data.mark }
        }
        if (part === 'docNumber') {
            const year = resolveYear(data, opts)
            const seq = data.seq
            const code = data.code
            if (!code && !year && !seq) {
                return { text: PLACEHOLDERS.docNumber, placeholder: true }
            }
            // 顺序号或年份缺失时保留占位符，不拼出看似正式的完整文号
            const text = (code || '××××') + '〔' + (year || '20××') + '〕' + (seq || '×') + '号'
            return { text: text, placeholder: !code || !year || !seq }
        }
        if (part === 'ccLine') {
            const names = splitLines(data.cc).reduce(function (list, line) {
                line.split(/[、,，;；]+/).forEach(function (item) {
                    const name = item.replace(/[。\s]+$/g, '').replace(/^抄送[：:]\s*/, '').trim()
                    if (name && list.indexOf(name) < 0) list.push(name)
                })
                return list
            }, [])
            if (!names.length) return { text: '', placeholder: true }
            return { text: '抄送：' + names.join('、') + '。', placeholder: false }
        }
        if (part === 'printerLine') {
            if (!data.printer) return { text: '', placeholder: true }
            const date = resolveIssueDate(data, opts)
            return {
                text: data.printer + (date ? ' ' + date : '') + '印发',
                date: date,
                placeholder: false
            }
        }
        if (part === 'tailNote') {
            return { text: data.tailNote || PLACEHOLDERS.tailNote, placeholder: !data.tailNote }
        }
        return { text: '', placeholder: true }
    }

    global.GwOrg = {
        DEFAULTS: DEFAULTS,
        PLACEHOLDERS: PLACEHOLDERS,
        sanitize: sanitizeOrg,
        resolve: resolve,
        words: wordsOf,
        validateWords: validateWords,
        isEmptyOrg: isEmptyOrg,
        matchesUnit: matchesUnit,
        numberPattern: numberPattern,
        splitWordsText: splitWordsText,
        formatDate: formatDate
    }
})(window)
