const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const { PNG } = require('pngjs')

const ICON_DIR = path.join(__dirname, '..', 'images', 'icons')
const SIZE = 32
const MAX_SOLID = Math.round(SIZE * SIZE * 0.6)

function readIcon(file, dir) {
    return PNG.sync.read(fs.readFileSync(path.join(dir || ICON_DIR, file)))
}

test('图标：黑色套件与蓝色套件一一对应，32px 透明底且为深色', () => {
    const blue = fs.readdirSync(ICON_DIR).filter(function (name) {
        return name.endsWith('.png') && fs.statSync(path.join(ICON_DIR, name)).isFile()
    })
    const blackDir = path.join(ICON_DIR, 'black')
    const black = fs.readdirSync(blackDir).filter(function (name) { return name.endsWith('.png') })
    assert.deepEqual(black.sort(), blue.sort(), '黑色图标套件与蓝色套件文件不一致')

    black.forEach(function (file) {
        const png = readIcon(file, blackDir)
        assert.equal(png.width, SIZE, file + ' 宽度不是 32px')
        assert.equal(png.height, SIZE, file + ' 高度不是 32px')
        let solid = 0
        for (let i = 0; i < png.data.length; i += 4) {
            const r = png.data[i]
            const g = png.data[i + 1]
            const b = png.data[i + 2]
            const a = png.data[i + 3]
            if (a <= 200) continue
            solid++
            assert.ok(Math.abs(r - 31) <= 12 && Math.abs(g - 35) <= 12 && Math.abs(b - 41) <= 12,
                file + ' 颜色偏离黑色 #1F2329')
        }
        assert.ok(solid >= 50, file + ' 描边过细，16px 下会看不清')
        assert.ok(solid <= MAX_SOLID, file + ' 实心面积过大，疑似带了底色')
        ;[3, (SIZE - 1) * 4 + 3, (SIZE * (SIZE - 1)) * 4 + 3, (SIZE * SIZE - 1) * 4 + 3]
            .forEach(function (index) { assert.ok(png.data[index] < 10, file + ' 四角不透明') })
    })
})

test('图标：32px 透明底、统一颜色且描边足够粗', () => {
    const files = fs.readdirSync(ICON_DIR).filter(function (name) {
        return name.endsWith('.png') && fs.statSync(path.join(ICON_DIR, name)).isFile()
    })
    assert.ok(files.length > 0, '图标目录为空')

    files.forEach(function (file) {
        const png = readIcon(file)
        assert.equal(png.width, SIZE, file + ' 宽度不是 32px')
        assert.equal(png.height, SIZE, file + ' 高度不是 32px')
        assert.equal(png.data.length, SIZE * SIZE * 4, file + ' 不是 RGBA')

        let solid = 0
        for (let i = 0; i < png.data.length; i += 4) {
            const r = png.data[i]
            const g = png.data[i + 1]
            const b = png.data[i + 2]
            const a = png.data[i + 3]
            if (a <= 200) continue
            solid++
            assert.ok(Math.abs(r - 31) <= 12 && Math.abs(g - 95) <= 12 && Math.abs(b - 191) <= 12,
                file + ' 颜色偏离 #1F5FBF')
        }

        assert.ok(solid >= 50, file + ' 描边过细，16px 下会看不清（实心像素 ' + solid + '）')
        assert.ok(solid <= MAX_SOLID, file + ' 实心面积过大，疑似带了底色')

        const corners = [
            png.data[3],
            png.data[(SIZE - 1) * 4 + 3],
            png.data[(SIZE * (SIZE - 1)) * 4 + 3],
            png.data[(SIZE * SIZE - 1) * 4 + 3]
        ]
        corners.forEach(function (alpha) {
            assert.ok(alpha < 10, file + ' 四角不透明，图标应透明底')
        })
    })
})
