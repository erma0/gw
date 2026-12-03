let ribbonUI = null
let refreshPending = false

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
                GwLayout.applyDefaultPageSetup()
                break
            case 'btnInsert2':
                GwLayout.indentFirstLine()
                break
            case 'btnLeft':
                GwLayout.alignTop()
                break
            case 'btnInsertPaper':
                GwLayout.insertLandscapePage()
                break
            case 'btnNormal':
                GwFormat.setBodyFormat()
                break
            case 'btnTitleHei':
                GwFormat.setTitleFormat()
                break
            case 'btnUnderDot':
                GwFormat.toggleEmphasisMark()
                break
            case 'btnHideFont':
                GwFormat.toggleHidden()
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
        case 'btnInsertPaper':
            return 'images/landscape.png'
        case 'btnNormal':
            return 'images/body.png'
        case 'btnTitleHei':
            return 'images/title.png'
        case 'btnUnderDot':
            return 'images/emphasis.png'
        case 'btnHideFont':
            return 'images/hidden.png'
        case 'btnDate':
            return 'images/date.png'
        case 'btnLine1':
            return 'images/line.png'
        case 'btnFootSingle':
        case 'btnFootDouble':
            return 'images/foot.png'
        case 'btnSaveAsPDF':
            return 'images/pdf.png'
        case 'btnAbout':
        case 'btnXkonglong':
            return 'images/help.png'
        default:
            return 'images/help.png'
    }
}
