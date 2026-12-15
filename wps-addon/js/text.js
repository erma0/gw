(function (global) {
    // 中文语境：汉字、CJK 扩展、全角标点、CJK 符号与标点
    const CJK_CONTEXT = /[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f]/
    // Width 属性为 Ambiguous 的常见标点，字体归属随 w:hint 走
    const AMBIGUOUS_PUNCT = /[\u2018\u2019\u201C\u201D\u2013\u2014\u2026\u00B7\u00B0\u00B1\u00D7\u00F7]/

    function isCjkContext(text) {
        return CJK_CONTEXT.test(text || '')
    }

    function isAmbiguousPunct(ch) {
        return AMBIGUOUS_PUNCT.test(ch || '')
    }

    global.GwText = {
        isCjkContext: isCjkContext,
        isAmbiguousPunct: isAmbiguousPunct
    }
})(window)
