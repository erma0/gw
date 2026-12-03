let ribbonUI = null

function OnAddinLoad(ui) {
    ribbonUI = ui
    window.Application.ribbonUI = ui
    return true
}

function OnAction(control) {
    const id = control.Id
    try {
        switch (id) {
            case 'btnOpenPanel':
                GwQuick.toggleTaskPane()
                break
            case 'btnSettings':
            case 'btnPaper':
                GwLayout.openSettings('page')
                break
            case 'btnFullFormat':
                GwQuick.fullFormat()
                break
            case 'btnRemoveBlankPage':
                GwQuick.removeTrailingBlankPage()
                break
            case 'btnRemoveGhost':
                GwQuick.removeGhostChars()
                break
            case 'btnH1':
                GwHeading.setLevel(1)
                break
            case 'btnH2':
                GwHeading.setLevel(2)
                break
            case 'btnH3':
                GwHeading.setLevel(3)
                break
            case 'btnH4':
                GwHeading.setLevel(4)
                break
            case 'btnHUp':
                GwHeading.promote()
                break
            case 'btnHDown':
                GwHeading.demote()
                break
            case 'btnRules':
                GwRules.openEditor()
                break
            case 'btnNormal':
                GwFormat.setBodyFormat()
                break
            case 'btnTitleHei':
                GwFormat.setTitleFormat()
                break
            case 'btnSeal':
                GwSeal.openDialog()
                break
            case 'btnProtect':
                GwSecurity.protectDocument()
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

function OnGetEnabled() {
    return true
}

function OnGetVisible() {
    return true
}

function GetImage(control) {
    switch (control.Id) {
        case 'btnOpenPanel':
            return 'images/body.png'
        case 'btnSettings':
            return 'images/font-settings.png'
        case 'btnFullFormat':
            return 'images/title.png'
        case 'btnRemoveBlankPage':
            return 'images/header-line.png'
        case 'btnRemoveGhost':
            return 'images/hidden.png'
        case 'btnH1':
            return 'images/title1.png'
        case 'btnH2':
            return 'images/title2.png'
        case 'btnH3':
            return 'images/title3.png'
        case 'btnH4':
            return 'images/title4.png'
        case 'btnHUp':
            return 'images/align-top.png'
        case 'btnHDown':
            return 'images/indent.png'
        case 'btnRules':
            return 'images/font-settings.png'
        case 'btnPaper':
            return 'images/page-setup.png'
        case 'btnNormal':
            return 'images/body.png'
        case 'btnTitleHei':
            return 'images/title.png'
        case 'btnSeal':
            return 'images/help.png'
        case 'btnProtect':
            return 'images/hidden.png'
        case 'btnSaveAsPDF':
            return 'images/pdf.png'
        case 'btnAbout':
        case 'btnXkonglong':
            return 'images/help.png'
        default:
            return 'images/help.png'
    }
}
