const fs = require('node:fs')
const path = require('node:path')
const vm = require('node:vm')

const ROOT = path.resolve(__dirname, '..', '..')

function createSandbox(overrides) {
    const sandbox = Object.assign({
        console: { log() {}, warn() {}, error() {} },
        alert() {},
        confirm: () => true,
        prompt: () => null
    }, overrides)
    sandbox.window = sandbox
    if (sandbox.GwApi && typeof sandbox.GwApi.notify !== 'function') {
        sandbox.GwApi.notify = function (message) {
            try {
                if (typeof sandbox.GwApi.getApp === 'function') {
                    sandbox.GwApi.getApp().StatusBar = message
                }
            } catch (e) { }
            return message
        }
    }
    vm.createContext(sandbox)
    return sandbox
}

function loadScript(sandbox, relativePath) {
    if (relativePath === 'js/commands/insert.js' && !sandbox.GwOrg) {
        loadScript(sandbox, 'js/orgprofile.js')
    }
    const file = path.join(ROOT, relativePath)
    vm.runInContext(fs.readFileSync(file, 'utf8'), sandbox, { filename: file })
    return sandbox
}

module.exports = { ROOT, createSandbox, loadScript }
