const { execFileSync } = require('node:child_process')
const fs = require('node:fs')
const path = require('node:path')

const ROOT = path.resolve(__dirname, '..')
const files = []

function walk(dir) {
    fs.readdirSync(dir, { withFileTypes: true }).forEach(function (entry) {
        const full = path.join(dir, entry.name)
        if (entry.isDirectory()) walk(full)
        else if (entry.name.endsWith('.js')) files.push(full)
    })
}

;['js', 'ui', 'tests', 'scripts'].forEach(function (dir) {
    const full = path.join(ROOT, dir)
    if (fs.existsSync(full)) walk(full)
})
;['main.js', 'vite.config.mjs'].forEach(function (file) {
    const full = path.join(ROOT, file)
    if (fs.existsSync(full)) files.push(full)
})

files.forEach(function (file) {
    execFileSync(process.execPath, ['--check', file], { stdio: 'inherit' })
})

console.log('语法检查通过：' + files.length + ' 个 JS 文件')
