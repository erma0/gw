const DEV_ID_PREFIX = 'gwdev_'

function toDevRibbonXml(xml) {
    return xml
        .replace(/\bid="([^"]+)"/g, function (match, id) {
            return 'id="' + DEV_ID_PREFIX + id + '"'
        })
        .replace(
            '<tab id="' + DEV_ID_PREFIX + 'xklGwTab" label="公文助手">',
            '<tab id="' + DEV_ID_PREFIX + 'xklGwTab" label="公文助手（调试）">'
        )
}

module.exports = { DEV_ID_PREFIX, toDevRibbonXml }