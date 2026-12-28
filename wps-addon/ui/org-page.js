(function () {
    const $ = function (id) { return document.getElementById(id) }
    let revision = GwSettings.revision ? GwSettings.revision() : ''
    let org = GwOrg.sanitize((GwSettings.get() || {}).org || {})
    let dirty = false
    let editMode = ''

    function showError(message) {
        $('error').textContent = message || ''
    }

    function reloadProfiles() {
        const select = $('profileSelect')
        const profiles = GwSettings.getOrgProfiles ? GwSettings.getOrgProfiles() : []
        const activeId = GwSettings.getActiveOrgProfileId ? GwSettings.getActiveOrgProfileId() : ''
        select.innerHTML = ''
        profiles.forEach(function (profile) {
            const option = document.createElement('option')
            option.value = profile.id
            option.textContent = profile.name
            select.appendChild(option)
        })
        if (activeId) select.value = activeId
        const onlyOne = profiles.length <= 1
        $('profileRemove').disabled = onlyOne
        $('profileRemove').title = onlyOne ? '至少保留一套单位配置' : '删除当前单位配置（至少保留一套）'
    }

    function reloadOrg() {
        org = GwOrg.sanitize((GwSettings.get() || {}).org || {})
        revision = GwSettings.revision ? GwSettings.revision() : ''
        fill()
    }

    function fill() {
        $('name').value = org.name || ''
        $('shortName').value = org.shortName || ''
        $('code').value = org.code || ''
        $('mark').value = org.mark || ''
        $('joint').value = (org.joint || []).join('\n')
        $('year').value = org.year || ''
        $('seq').value = org.seq || ''
        $('useCurrentDate').checked = org.useCurrentDate === true
        $('cc').value = org.cc || ''
        $('printer').value = org.printer || ''
        $('issueDate').value = org.issueDate || ''
        $('tailNote').value = org.tailNote || ''
        const words = org.words || {}
        $('wordsOrgSuffix').value = words.orgSuffix || ''
        $('wordsPosition').value = words.position || ''
        $('wordsDocType').value = words.docType || ''
        $('wordsSubTitle').value = words.subTitle || ''
        refreshPreview()
    }

    function setPreview(id, result) {
        const el = $(id)
        el.textContent = result.text
        el.classList.toggle('is-placeholder', !!result.placeholder)
    }

    function refreshPreview() {
        const data = GwOrg.sanitize(collect())
        setPreview('redPreview', GwOrg.resolve('redHeader', data))
        setPreview('docPreview', GwOrg.resolve('docNumber', data))
    }

    function collect() {
        return {
            name: $('name').value,
            shortName: $('shortName').value,
            code: $('code').value,
            mark: $('mark').value,
            joint: $('joint').value.split(/\r?\n/),
            year: $('year').value,
            seq: $('seq').value,
            issueDate: $('issueDate').value,
            printer: $('printer').value,
            cc: $('cc').value,
            tailNote: $('tailNote').value,
            useCurrentDate: $('useCurrentDate').checked,
            words: {
                orgSuffix: $('wordsOrgSuffix').value,
                position: $('wordsPosition').value,
                docType: $('wordsDocType').value,
                subTitle: $('wordsSubTitle').value
            }
        }
    }

    function save() {
        if (editMode) return
        const next = GwOrg.sanitize(collect())
        const wordError = GwOrg.validateWords(next)
        if (wordError) {
            showError(wordError)
            const subTitle = $('wordsSubTitle')
            const fold = subTitle.closest ? subTitle.closest('details') : null
            if (fold) fold.open = true
            subTitle.focus()
            return
        }
        showError('')
        try {
            GwSettings.patch({ org: next }, { revision: revision })
        } catch (e) {
            if (e && (e.code === 'revision-changed' || e.code === 'template-changed')) {
                showError(e.message)
                return
            }
            throw e
        }
        const lastError = GwSettings.getLastError ? GwSettings.getLastError() : null
        if (lastError) {
            showError('保存失败：' + lastError.message)
            return
        }
        dirty = false
        revision = GwSettings.revision ? GwSettings.revision() : ''
        window.close()
    }

    function switchProfile() {
        const select = $('profileSelect')
        if (dirty && !confirm('切换单位配置会丢弃未保存的修改，继续？')) {
            select.value = GwSettings.getActiveOrgProfileId()
            return
        }
        if (!GwSettings.switchOrgProfile(select.value)) {
            showError('切换单位配置失败')
            return
        }
        hideProfileEdit()
        dirty = false
        showError('')
        reloadOrg()
    }

    function hideProfileEdit() {
        $('save').disabled = false
        editMode = ''
        $('profileEditRow').hidden = true
        $('profileNameInput').value = ''
    }

    function beginProfileEdit(mode) {
        const activeId = GwSettings.getActiveOrgProfileId ? GwSettings.getActiveOrgProfileId() : ''
        const current = (GwSettings.getOrgProfiles() || []).find(function (item) { return item.id === activeId })
        $('save').disabled = true
        editMode = mode
        const input = $('profileNameInput')
        input.value = mode === 'rename' && current ? current.name : ''
        input.placeholder = mode === 'rename' ? '新的配置名称' : '新配置名称'
        $('profileEditRow').hidden = false
        showError('')
        input.focus()
        input.select()
    }

    function commitProfileEdit() {
        if (!editMode) return
        if (GwSettings.revision && GwSettings.revision() !== revision) {
            showError('设置已在其他窗口修改，请重新打开单位信息')
            return
        }
        const input = $('profileNameInput')
        if (editMode === 'add') {
            if (dirty && !confirm('新建单位配置会丢弃未保存的修改，继续？')) return
            const created = GwSettings.createOrgProfile(input.value)
            if (!created) {
                showError('新建单位配置失败')
                return
            }
            hideProfileEdit()
            dirty = false
            showError('')
            reloadProfiles()
            reloadOrg()
            $('profileSelect').value = created.id
            return
        }
        const activeId = GwSettings.getActiveOrgProfileId()
        if (!GwSettings.renameOrgProfile(activeId, input.value)) {
            showError('名称不能为空，也不能与其他配置重名')
            return
        }
        hideProfileEdit()
        revision = GwSettings.revision ? GwSettings.revision() : ''
        showError('')
        reloadProfiles()
    }

    function removeProfile() {
        const activeId = GwSettings.getActiveOrgProfileId()
        const profiles = GwSettings.getOrgProfiles() || []
        if (profiles.length <= 1) {
            showError('至少保留一套单位配置')
            return
        }
        if (!confirm('删除当前单位配置？')) return
        if (!GwSettings.removeOrgProfile(activeId)) {
            showError('删除失败')
            return
        }
        hideProfileEdit()
        dirty = false
        showError('')
        reloadProfiles()
        reloadOrg()
    }

    function cancel() {
        if (dirty && !confirm('有未保存的修改，确定关闭？')) return
        window.close()
    }

    reloadProfiles()
    fill()
    document.addEventListener('input', function (event) {
        if (event && event.target && event.target.id === 'profileNameInput') return
        dirty = true
        showError('')
        refreshPreview()
    })
    document.addEventListener('change', function (event) {
        if (event && event.target && (event.target.id === 'profileSelect' || event.target.id === 'profileNameInput')) return
        dirty = true
        showError('')
        refreshPreview()
    })
    $('profileSelect').addEventListener('change', switchProfile)
    $('profileAdd').addEventListener('click', function () { beginProfileEdit('add') })
    $('profileRename').addEventListener('click', function () { beginProfileEdit('rename') })
    $('profileEditOk').addEventListener('click', commitProfileEdit)
    $('profileEditCancel').addEventListener('click', function () { hideProfileEdit(); showError('') })
    $('profileNameInput').addEventListener('keydown', function (event) {
        if (event.isComposing || event.keyCode === 229) return
        if (event.key === 'Enter') {
            event.preventDefault()
            commitProfileEdit()
        } else if (event.key === 'Escape') {
            event.preventDefault()
            hideProfileEdit()
            showError('')
        }
    })
    $('profileRemove').addEventListener('click', removeProfile)
    $('save').addEventListener('click', save)
    $('cancel').addEventListener('click', cancel)
    if (window.GwDialog) window.GwDialog.bind({ save: save, cancel: cancel })
})(window)