(function (global) {
    // 段落模型与运行期索引协议：
    // - ParagraphRef 本次运行内唯一，不依赖 w14:paraId（可能缺失或复制重复）。
    // - ParagraphMap 维护 ParagraphRef ↔ 当前数组下标；插入返回新 ref 并同步下标。
    // - InsertMap 维护旧的一基段落序号 → 插入空段后的新序号。
    let refSeq = 0

    function newRef(prefix) {
        refSeq += 1
        return (prefix || 'para') + '-' + Date.now().toString(36) + '-' + refSeq
    }

    function createModel(fields) {
        const data = fields || {}
        return {
            ref: data.ref || newRef('para'),
            index: typeof data.index === 'number' ? data.index : -1,
            wpsNo: Number(data.wpsNo) || 0,
            text: String(data.text == null ? '' : data.text),
            rawText: typeof data.rawText === 'string' ? data.rawText : String(data.text == null ? '' : data.text),
            listString: String(data.listString == null ? '' : data.listString),
            inTable: data.inTable === true,
            inTextBox: data.inTextBox === true,
            image: data.image === true,
            headingBarrier: data.headingBarrier === true,
            pageBreakBefore: data.pageBreakBefore === true,
            pageBreak: data.pageBreak === true,
            field: data.field === true,
            revision: data.revision === true,
            backend: data.backend || 'xml',
            paraId: data.paraId || ''
        }
    }

    function createMap(models) {
        const list = (models || []).slice()
        const byRef = new Map()
        list.forEach(function (model, index) {
            if (!model.ref) model.ref = newRef('para')
            model.index = index
            byRef.set(model.ref, model)
        })
        const map = {
            models: list,
            get: function (ref) {
                return byRef.get(ref) || null
            },
            indexOf: function (ref) {
                const model = byRef.get(ref)
                return model ? model.index : -1
            },
            insertBefore: function (targetRef, fields) {
                const target = byRef.get(targetRef)
                if (!target) return null
                const model = createModel(Object.assign({}, fields || {}, {
                    ref: (fields && fields.ref) || newRef('blank'),
                    index: target.index
                }))
                list.splice(target.index, 0, model)
                byRef.set(model.ref, model)
                for (let i = target.index + 1; i < list.length; i++) {
                    list[i].index = i
                }
                return model
            },
            insertAfter: function (ref, fields) {
                const target = byRef.get(ref)
                if (!target) return null
                const next = list[target.index + 1]
                if (!next) return null
                return map.insertBefore(next.ref, fields)
            },
            toArray: function () {
                return list.slice()
            }
        }
        return map
    }

    // 插入映射：记录在哪些旧序号之前插入了段落，把旧序号换算成插入后的序号
    function createInsertMap() {
        const before = []
        return {
            insertBefore: function (position) {
                const pos = Number(position) || 0
                if (pos <= 0) return
                before.push(pos)
                before.sort(function (a, b) { return a - b })
            },
            shift: function (position) {
                const pos = Number(position) || 0
                if (!pos) return 0
                let count = 0
                for (let i = 0; i < before.length; i++) {
                    if (before[i] <= pos) count++
                    else break
                }
                return pos + count
            },
            countBefore: function (position) {
                const pos = Number(position) || 0
                let count = 0
                for (let i = 0; i < before.length; i++) {
                    if (before[i] < pos) count++
                    else break
                }
                return count
            },
            size: function () {
                return before.length
            }
        }
    }

    global.GwParagraph = {
        newRef: newRef,
        createModel: createModel,
        createMap: createMap,
        createInsertMap: createInsertMap
    }
})(window)
