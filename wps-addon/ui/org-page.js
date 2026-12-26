(function () {
    const $ = function (id) { return document.getElementById(id) }
    let revision = GwSettings.revision ? GwSettings.revision() : ''
    let org = GwOrg.sanitize((GwSettings.get() || {}).org || {})
    let dirty = false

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
        const next = GwOrg.sanitize(collect())
        const wordError = GwOrg.validateWords(next)
        if (wordError) {
            showError(wordError)
            $('wordsSubTitle').focus()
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
        dirty = false
        showError('')
        reloadOrg()
    }

    function addProfile() {
        if (dirty && !confirm('新建单位配置会丢弃未保存的修改，继续？')) return
        const name = prompt('单位配置名称：', '')
        if (name === null) return
        const created = GwSettings.createOrgProfile(name)
        dirty = false
        showError('')
        reloadProfiles()
        reloadOrg()
        if (created) $('profileSelect').value = created.id
    }

    function renameProfile() {
        const activeId = GwSettings.getActiveOrgProfileId()
        const current = (GwSettings.getOrgProfiles() || []).find(function (item) { return item.id === activeId })
        const name = prompt('重命名单位配置：', current ? current.name : '')
        if (name === null) return
        if (!GwSettings.renameOrgProfile(activeId, name)) {
            showError('名称不能为空，也不能与其他配置重名')
            return
        }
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
    document.addEventListener('input', function () { dirty = true; showError('') })
    document.addEventListener('change', function (event) {
        if (event && event.target && event.target.id === 'profileSelect') return
        dirty = true
        showError('')
    })
    $('profileSelect').addEventListener('change', switchProfile)
    $('profileAdd').addEventListener('click', addProfile)
    $('profileRename').addEventListener('click', renameProfile)
    $('profileRemove').addEventListener('click', removeProfile)
    $('save').addEventListener('click', save)
    $('cancel').addEventListener('click', cancel)
    if (window.GwDialog) window.GwDialog.bind({ save: save, cancel: cancel })
})(window)