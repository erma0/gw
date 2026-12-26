const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const { spawnSync } = require('node:child_process')
const { DOMParser } = require('@xmldom/xmldom')

const ROOT = path.resolve(__dirname, '..')

test('Linux 离线包：安装卸载脚本保留占位符并使用 LF 换行', () => {
    ;['install.sh', 'uninstall.sh'].forEach(function (name) {
        const text = fs.readFileSync(path.join(ROOT, 'scripts', 'linux', name), 'utf8')
        assert.ok(text.indexOf('__NAME__') >= 0, name + ' 缺少 __NAME__ 占位符')
        if (name === 'install.sh') assert.ok(text.indexOf('__VERSION__') >= 0, name + ' 缺少 __VERSION__ 占位符')
        assert.ok(text.indexOf('\r\n') < 0, name + ' 不能包含 CRLF')
        assert.match(text, /^#!\/bin\/sh/)
        assert.match(text, /WPS_JSADDONS_DIR/)
    })
})

test('Linux 离线包：构建脚本与 npm 命令存在，Windows 发布脚本保持不变', () => {
    const pkg = JSON.parse(fs.readFileSync(path.join(ROOT, 'package.json'), 'utf8'))
    assert.ok(pkg.scripts['build:linux'])
    assert.ok(pkg.scripts['build:exe'])
    const builder = fs.readFileSync(path.join(ROOT, 'scripts', 'build-linux-package.js'), 'utf8')
    assert.match(builder, /install\.sh/)
    assert.match(builder, /uninstall\.sh/)
    assert.match(builder, /publish\.sh/)
    assert.match(builder, /tar\.gz/)
    const win = fs.readFileSync(path.join(ROOT, 'scripts', 'build-exe.js'), 'utf8')
    assert.match(win, /offline\.json/)
    assert.match(win, /7zSD\.sfx/)
})

test('Linux 登记：Node 备用路径保留其他加载项，拒绝损坏或未知格式的 XML', t => {
    const helper = fs.readFileSync(path.join(ROOT, 'scripts', 'linux', 'publish.sh'), 'utf8')
    const source = helper.split("<<'JS'\n")[1].split('\nJS\n')[0]
    const dir = fs.mkdtempSync(path.join(require('node:os').tmpdir(), 'gw-publish-'))
    const xml = path.join(dir, 'publish.xml')
    t.after(() => {
        fs.unlinkSync(xml)
        fs.rmdirSync(dir)
    })
    function run(mode, input) {
        fs.writeFileSync(xml, input)
        const result = spawnSync(process.execPath, ['-', xml, mode, 'xkl-gw-wps', 'xkl-gw-wps_1.0', '1.0',
            require.resolve('@xmldom/xmldom')], { input: source, encoding: 'utf8' })
        assert.ifError(result.error)
        assert.equal(fs.readFileSync(xml, 'utf8'), input, '解析过程中不能直接改写登记文件')
        return result
    }
    for (const invalid of ['<jsplugins><jsplugin>', '<unknown/>', '']) {
        for (const mode of ['install', 'uninstall']) assert.notEqual(run(mode, invalid).status, 0)
    }
    const input = "<jsplugins><jspluginonline name='xkl-gw-wps'/><jsplugin name='xkl-gw-wps'/>" +
        "<jsplugin name='xkl-gw-wps-dev'/><jsplugin name='other'/></jsplugins>"
    const install = run('install', input)
    assert.equal(install.status, 0, install.stderr)
    function names(text) {
        const doc = new DOMParser().parseFromString(text, 'application/xml')
        return Array.from(doc.documentElement.childNodes).map(node => node.getAttribute('name'))
    }
    assert.deepEqual(names(install.stdout), ['xkl-gw-wps-dev', 'other', 'xkl-gw-wps'])
    const remove = run('uninstall', install.stdout)
    assert.equal(remove.status, 0, remove.stderr)
    assert.deepEqual(names(remove.stdout), ['xkl-gw-wps-dev', 'other'])
})
