// 只读取指定的实机记录。分别列出每轮命令和端到端耗时，不合并预热轮和首次运行。
const fs = require('node:fs')
const path = require('node:path')

function inspect(record) {
    if (!record || !Array.isArray(record.results) || !record.results.length) throw Error('缺少实测用例')
    const rows = []
    for (const item of record.results) {
        if (!item.id || !Array.isArray(item.rounds) || !item.rounds.length) throw Error('缺少命令或测试轮次')
        item.rounds.forEach((round, i) => {
            rows.push({
                id: item.id, round: i + 1, ok: round.ok === true && !!round.verify && round.verify.ok === true,
                ms: Number.isFinite(round.ms) ? round.ms : null,
                wall: Number.isFinite(round.wall) ? round.wall : null
            })
        })
    }
    return rows
}

if (require.main === module) {
    const files = process.argv.slice(2)
    if (!files.length) {
        console.error('用法  node scripts/check-perf-results.js <group-*.json 文件路径> [...]')
        process.exitCode = 1
    }
    for (const file of files) {
        try {
            const data = JSON.parse(fs.readFileSync(file, 'utf8').replace(/^\uFEFF/, ''))
            const rows = inspect(data)
            const failed = rows.filter(row => !row.ok)
            console.log(path.basename(file), data.results.length + ' 条用例，' + rows.length + ' 轮，失败 ' + failed.length + ' 轮')
            console.table(rows)
            if (failed.length) process.exitCode = 1
        } catch (error) {
            console.error(path.basename(file), error.message)
            process.exitCode = 1
        }
    }
}

module.exports = { inspect }
