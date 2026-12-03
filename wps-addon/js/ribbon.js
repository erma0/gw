let ribbonUI = null
let refreshPending = false

const TITLE_MENUS = {
    mnuTitle1: {
        level: 1,
        label: function (i) { return '标题' + CHINESE_NUMBERS[i] + '、' }
    },
    mnuTitle2: {
        level: 2,
        label: function (i) { return '标题（' + CHINESE_NUMBERS[i] + '）' }
    },
    mnuTitle3: {
        level: 3,
        label: function (i) { return '标题' + i + '.' }
    },
    mnuTitle4: {
        level: 4,
        label: function (i) { return '标题（' + i + '）' }
    }
}

const CHINESE_NUMBERS = ['', '一', '二', '三', '四', '五', '六', '七', '八', '九', '十',
    '十一', '十二', '十三', '十四', '十五', '十六', '十七', '十八', '十九', '二十']

function OnAddinLoad(ui) {
    ribbonUI = ui
    window.Application.ribbonUI = ui

    try {
        window.Application.ApiEvent.AddApiEventListener('WindowSelectionChange', OnSelectionChange)
    } catch (e) {
        console.error('注册选区事件失败', e)
    }
    return true
}

function OnAction(control) {
    const id = control.Id
    try {
        switch (id) {
            case 'btnPaper':
                GwLayout.openSettings('page')
                break
            case 'btnInsert2':
                GwLayout.indentFirstLine()
                break
            case 'btnLeft':
                GwLayout.alignTop()
                break
            case 'btnHeadNoLine':
                GwLayout.removeHeaderLine()
                break
            case 'btnInsertPaper':
                GwLayout.insertLandscapePage()
                break
            case 'btnNum2Txt':
                GwLayout.convertNumbersToText()
                break
            case 'btnNormal':
                GwFormat.setBodyFormat()
                break
            case 'btnTitleHei':
                GwFormat.setTitleFormat()
                break
            case 'btnHead':
                GwFormat.setHeadFormat()
                break
            case 'btnName':
                GwFormat.setNameFormat()
                break
            case 'btnFoot':
                GwFormat.setFootFormat()
                break
            case 'btnUnderDot':
                GwFormat.toggleEmphasisMark()
                break
            case 'btnHideFont':
                GwFormat.toggleHidden()
                break
            case 'btnFontSettings':
                GwLayout.openSettings('fonts')
                break
            case 'btnFontChangeDialog':
                GwFormat.openFontChangeDialog()
                break
            case 'btnDate':
                GwInsert.insertDate()
                break
            case 'btnLine1':
                GwInsert.insertRedLine()
                break
            case 'btnFootSingle':
                GwInsert.insertSingleFootTable()
                break
            case 'btnFootDouble':
                GwInsert.insertDoubleFootTable()
                break
            case 'btnSaveAsPDF':
                GwExport.savePdfCopy()
                break
            case 'btnAbout':
                alert('小恐龙公文排版助手 WPS 加载项 v2.0.0\n依据 GB/T 9704—2012 公文格式标准')
                break
            case 'btnXkonglong':
                GwApi.openUrl('https://gw.xkonglong.com')
                break
            default:
                console.warn('未处理的按钮：' + id)
        }
    } catch (e) {
        console.error(e)
        GwApi.showError(e, '执行失败')
    }
    return true
}

function OnTitleItemAction(control) {
    const parts = String(control.Tag || '').split(':')
    const level = Number(parts[0])
    const startAt = Number(parts[1])
    if (!level || !startAt) return true

    try {
        GwFormat.setTitleWithLevel(level, startAt)
    } catch (e) {
        console.error(e)
        GwApi.showError(e, '设置标题失败')
    }
    return true
}

function GetTitleMenuContent(control) {
    const config = TITLE_MENUS[control.Id]
    if (!config) return ''

    const items = []
    for (let i = 1; i <= 20; i++) {
        items.push('<button id="' + control.Id + '_item_' + i + '" label="' + config.label(i) +
            '" tag="' + config.level + ':' + i + '" onAction="OnTitleItemAction" showImage="false"/>')
    }
    return '<menu xmlns="http://schemas.microsoft.com/office/2006/01/customui">' + items.join('') + '</menu>'
}

function OnSelectionChange() {
    if (refreshPending || !ribbonUI) return
    refreshPending = true
    setTimeout(function () {
        refreshPending = false
        try {
            ribbonUI.InvalidateControl('btnUnderDot')
            ribbonUI.InvalidateControl('btnHideFont')
        } catch (e) {
            console.warn('刷新功能区失败', e)
        }
    }, 80)
}

function OnGetPressed(control) {
    switch (control.Id) {
        case 'btnUnderDot':
            return GwFormat.isEmphasisMarkPressed()
        case 'btnHideFont':
            return GwFormat.isHiddenPressed()
        default:
            return false
    }
}

function OnGetEnabled() {
    return true
}

function OnGetVisible() {
    return true
}

function GetImage(control) {
    switch (control.Id) {
        case 'btnPaper':
            return 'images/page-setup.png'
        case 'btnInsert2':
            return 'images/indent.png'
        case 'btnLeft':
            return 'images/align-top.png'
        case 'btnHeadNoLine':
            return 'images/header-line.png'
        case 'btnInsertPaper':
            return 'images/landscape.png'
        case 'btnNormal':
            return 'images/body.png'
        case 'btnTitleHei':
            return 'images/title.png'
        case 'btnHead':
            return 'images/head.png'
        case 'btnName':
            return 'images/name.png'
        case 'btnFoot':
            return 'images/foot-format.png'
        case 'btnUnderDot':
            return 'images/emphasis.png'
        case 'btnHideFont':
            return 'images/hidden.png'
        case 'btnFontSettings':
            return 'images/font-settings.png'
        case 'btnFontChangeDialog':
            return 'images/font-change.png'
        case 'btnNum2Txt':
            return 'images/num2txt.png'
        case 'btnDate':
            return 'images/date.png'
        case 'btnLine1':
            return 'images/line.png'
        case 'btnFootSingle':
        case 'btnFootDouble':
            return 'images/foot.png'
        case 'btnSaveAsPDF':
            return 'images/pdf.png'
        case 'mnuTitle1':
            return 'images/title1.png'
        case 'mnuTitle2':
            return 'images/title2.png'
        case 'mnuTitle3':
            return 'images/title3.png'
        case 'mnuTitle4':
            return 'images/title4.png'
        case 'btnAbout':
        case 'btnXkonglong':
            return 'images/help.png'
        default:
            return 'images/help.png'
    }
}
