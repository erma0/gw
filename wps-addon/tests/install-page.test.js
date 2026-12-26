const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const vm = require('node:vm')
const { ROOT, createSandbox } = require('./helpers/load-addon')

const html = fs.readFileSync(path.join(ROOT, 'pages/index.html'), 'utf8')
const script = html.match(/<script>([\s\S]*?)<\/script>/)[1]
const base = 'https://example.invalid/gw/'
const flush = () => new Promise(resolve => setImmediate(resolve))

// 只模拟页面实际用到的 DOM、站点元数据和本机服务，不连接用户的 WPS。
async function openPage({ mobile, denied, missing, installed = [] } = {}) {
    const calls = []
    const requests = []
    const elements = {}
    function element() {
        return {
            children: [],
            addEventListener(name, listener) { this[name] = listener },
            appendChild(child) { this.children.push(child) },
            querySelectorAll() { return [] }
        }
    }
    for (const [, id] of html.matchAll(/\bid="([^"]+)"/g)) elements[id] = element()
    const sandbox = createSandbox({
        URL, TextEncoder, btoa,
        location: { href: base + '#install' },
        navigator: {
            userAgent: mobile ? 'Android' : 'X11 Linux',
            permissions: { query: async () => ({ state: denied ? 'denied' : 'granted' }) }
        },
        addEventListener() {},
        document: {
            getElementById: id => elements[id],
            querySelector: element,
            createElement: element,
            addEventListener() {}
        },
        setTimeout() { return 1 },
        clearTimeout() {},
        fetch: async url => ({
            ok: !missing,
            json: async () => url === base + 'addon/offline.json'
                ? { file: 'pkg.7z', version: '2.1.0' }
                : { tag_name: 'v2.0.0', assets: [{
                    name: 'xkl-gongwen-wps-v2.0.0.exe', browser_download_url: base + 'release.exe'
                }] }
        }),
        XMLHttpRequest: class {
            open(method, url) { this.path = new URL(url).pathname }
            setRequestHeader() {}
            send(body) {
                requests.push(this.path)
                if (denied) return this.onerror()
                this.status = 200
                this.responseText = 'OK'
                if (this.path === '/publishlist') this.responseText = JSON.stringify(installed)
                if (this.path === '/deployaddons/runParams') {
                    const data = JSON.parse(Buffer.from(body, 'base64').toString())
                    calls.push(data)
                    installed = data.cmd === 'disable' ? [] : [data]
                }
                this.onload()
            }
        }
    })
    vm.runInContext(script, sandbox)
    await flush()
    return { elements, calls, requests, location: sandbox.location }
}

test('安装页：站点离线包与 Release 独立显示，按实际附件提供下载', async () => {
    const { elements: el } = await openPage()
    assert.match(el.offlineVersion.textContent, /v2\.1\.0/)
    assert.match(el.latestRelease.textContent, /v2\.0\.0/)
    assert.deepEqual(el.downloads.children.map(item => item.href), [base + 'release.exe'])
    assert.match(html, /href="\.\/publish\.html"/)
    for (const [, icon] of html.matchAll(/\.\/addon\/(images\/icons\/[\w-]+\.png)/g)) {
        assert.ok(fs.existsSync(path.join(ROOT, icon)), icon)
    }
})

test('安装页：Linux 网页离线更新、切换在线版和卸载保留部署参数', async () => {
    const { elements: el, calls } = await openPage({ installed: [{
        name: 'xkl-gw-wps', addonType: 'wps', online: 'false', version: '1.0.0'
    }] })
    assert.equal(el.installOfflineBtn.textContent, '更新到 v2.1.0')
    el.installOfflineBtn.click()
    await flush()
    assert.equal(calls[0].url, base + 'addon/pkg.7z')
    assert.equal(calls[0].version, '2.1.0')
    el.installOnlineBtn.click()
    await flush()
    assert.equal(calls[1].version, '2.1.0')
    assert.equal(calls[2].url, base + 'addon/')
    assert.ok(!('version' in calls[2]))
    el.uninstall.click()
    await flush()
    assert.deepEqual(calls.map(item => [item.cmd, item.online]), [
        ['enable', 'false'], ['disable', 'false'], ['enable', 'true'], ['disable', 'true']
    ])
})

test('安装页：元数据不可用时仍可在线安装和访问发布页', async () => {
    const { elements: el } = await openPage({ missing: true })
    assert.equal(el.installOfflineBtn.disabled, true)
    assert.match(el.installOfflineBtn.textContent, /不可用/)
    assert.equal(el.installOnlineBtn.disabled, false)
    assert.match(html, /id="downloads">\s*<a [^>]+releases\/latest"/)
})

test('安装页：拒绝本地网络访问时给出提示且不唤起 WPS', async () => {
    const { elements, location } = await openPage({ denied: true })
    assert.equal(elements.statusText.textContent, '权限被拒')
    assert.match(elements.message.textContent, /本地网络/)
    assert.equal(location.href, base + '#install')
})

test('安装页：手机不探测桌面服务，剪贴板不可用时显示可复制的链接', async () => {
    const { elements, requests } = await openPage({ mobile: true })
    assert.equal(elements.desktopInstall.hidden, true)
    await elements.copyLink.click()
    assert.ok(elements.copyResult.textContent.endsWith(base))
    assert.deepEqual(requests, [])
})
