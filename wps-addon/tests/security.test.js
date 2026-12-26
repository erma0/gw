const test = require('node:test')
const assert = require('node:assert/strict')
const { createSandbox, loadScript } = require('./helpers/load-addon')

function loadSecurity(doc) {
    const notices = []
    const api = {
        getDocument() { return doc },
        notify(message) { notices.push(message) },
        showError() { }
    }
    const sandbox = createSandbox({ GwApi: api, alert() { }, confirm() { return true } })
    loadScript(sandbox, 'js/commands/security.js')
    return { security: sandbox.GwSecurity, notices }
}

test('安全：限制编辑后可用正确密码取消', () => {
    let password = ''
    const doc = {
        ProtectionType: -1,
        Protect(type, noReset, pwd) { this.ProtectionType = type; password = pwd || '' },
        Unprotect(pwd) { if (pwd === password) this.ProtectionType = -1 }
    }
    const { security, notices } = loadSecurity(doc)
    security.apply('protect', '1234')
    assert.equal(doc.ProtectionType, 3)
    security.apply('unprotect', '1234')
    assert.equal(doc.ProtectionType, -1)
    assert.equal(notices[notices.length - 1], '已取消文档保护')
})

test('安全：取消限制时密码错误不提示成功', () => {
    const doc = {
        ProtectionType: 3,
        Unprotect() { /* WPS 对错误密码不抛异常，保护状态保持不变 */ }
    }
    const { security, notices } = loadSecurity(doc)
    assert.throws(function () { security.apply('unprotect', 'wrong') }, /密码不正确/)
    assert.equal(doc.ProtectionType, 3)
    assert.deepEqual(notices, [])
})