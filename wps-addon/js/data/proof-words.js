(function (global) {
    // 基础校对词表：只收录公文中常见且确定的错别字/异形词
    const WORD_RULES = [
        { id: 'typo.qita', from: '其它', to: '其他', confidence: 'high', reason: '公文中统一用“其他”。' },
        { id: 'typo.zhanghao', from: '帐号', to: '账号', confidence: 'high', reason: '与钱款无关的编号用“账号”。' },
        { id: 'typo.zhanghu', from: '帐户', to: '账户', confidence: 'high', reason: '规范词形为“账户”。' },
        { id: 'typo.bushu', from: '布署', to: '部署', confidence: 'high', reason: '规范词形为“部署”。' },
        { id: 'typo.zuowei', from: '做为', to: '作为', confidence: 'high', reason: '规范词形为“作为”。' },
        { id: 'typo.anzhuang', from: '按装', to: '安装', confidence: 'high', reason: '规范词形为“安装”。' },
        { id: 'typo.bijing', from: '必竟', to: '毕竟', confidence: 'high', reason: '规范词形为“毕竟”。' },
        { id: 'typo.jishi', from: '既使', to: '即使', confidence: 'high', reason: '让步连词用“即使”。' },
        { id: 'typo.jiran', from: '即然', to: '既然', confidence: 'high', reason: '规范词形为“既然”。' },
        { id: 'typo.yijing', from: '以经', to: '已经', confidence: 'high', reason: '规范词形为“已经”。' },
        { id: 'typo.faner', from: '反尔', to: '反而', confidence: 'high', reason: '规范词形为“反而”。' },
        { id: 'typo.baoqian', from: '报歉', to: '抱歉', confidence: 'high', reason: '规范词形为“抱歉”。' },
        { id: 'typo.bianbie', from: '辩别', to: '辨别', confidence: 'high', reason: '分辨识别用“辨别”。' },
        { id: 'typo.bianhu', from: '辨护', to: '辩护', confidence: 'high', reason: '申辩维护用“辩护”。' },
        { id: 'typo.buzhi', from: '部置', to: '布置', confidence: 'high', reason: '规范词形为“布置”。' },
        { id: 'typo.bufen', from: '部份', to: '部分', confidence: 'high', reason: '规范词形为“部分”。' },
        { id: 'typo.chongdie', from: '重迭', to: '重叠', confidence: 'high', reason: '规范词形为“重叠”。' },
        { id: 'typo.dujia', from: '渡假', to: '度假', confidence: 'high', reason: '规范词形为“度假”。' },
        { id: 'typo.fushe', from: '幅射', to: '辐射', confidence: 'high', reason: '规范词形为“辐射”。' },
        { id: 'typo.fangai', from: '防碍', to: '妨碍', confidence: 'high', reason: '规范词形为“妨碍”。' },
        { id: 'typo.biangua', from: '变挂', to: '变卦', confidence: 'high', reason: '规范词形为“变卦”。' },
        { id: 'typo.biaoshuai', from: '表帅', to: '表率', confidence: 'high', reason: '规范词形为“表率”。' },
        { id: 'typo.couhe', from: '凑和', to: '凑合', confidence: 'high', reason: '规范词形为“凑合”。' },
        { id: 'typo.cukuang', from: '粗旷', to: '粗犷', confidence: 'high', reason: '规范词形为“粗犷”。' },
        { id: 'typo.jizao', from: '急燥', to: '急躁', confidence: 'high', reason: '规范词形为“急躁”。' },
        { id: 'typo.jungong', from: '峻工', to: '竣工', confidence: 'high', reason: '规范词形为“竣工”。' },
        { id: 'typo.lazhu', from: '腊烛', to: '蜡烛', confidence: 'high', reason: '规范词形为“蜡烛”。' },
        { id: 'typo.maoran', from: '冒然', to: '贸然', confidence: 'high', reason: '规范词形为“贸然”。' },
        { id: 'typo.songchi', from: '松驰', to: '松弛', confidence: 'high', reason: '规范词形为“松弛”。' },
        { id: 'typo.qingke', from: '倾刻', to: '顷刻', confidence: 'high', reason: '规范词形为“顷刻”。' },
        { id: 'typo.jingluan', from: '痉孪', to: '痉挛', confidence: 'high', reason: '规范词形为“痉挛”。' },
        { id: 'typo.jibian', from: '既便', to: '即便', confidence: 'high', reason: '规范词形为“即便”。' },
        { id: 'typo.qianding', from: '签定', to: '签订', confidence: 'high', reason: '条约、合同用“签订”。' },
        { id: 'typo.yizhiyu', from: '以致于', to: '以至于', confidence: 'high', reason: '表示结果用“以至于”。' },
        { id: 'typo.xiangdeyizhang', from: '相得益章', to: '相得益彰', confidence: 'high', reason: '规范成语为“相得益彰”。' }
    ]

    // 依赖上下文的规则：pattern 匹配到的片段会整体替换为 to
    const CONTEXT_RULES = [
        {
            id: 'typo.jiezhi',
            pattern: /截止(?:到|至)?(?=\s*(?:\d{1,2}\s*[月日]|\d{4}\s*年|[〇零一二三四五六七八九十]{1,3}\s*[月日]))/g,
            to: '截至',
            confidence: 'high',
            reason: '后接日期或时间时用“截至”，表示到某时间为止。',
            except: ['截止日期', '截止时间', '截止期限']
        }
    ]

    // 标点规则，由 proofread.js 按统一结构执行
    const PUNCT_RULES = [
        {
            id: 'punct.ellipsis',
            pattern: /\.{3,}|。{3,}/g,
            to: '……',
            confidence: 'high',
            reason: '中文省略号使用“……”（两个六点省略号）。'
        },
        {
            id: 'punct.repeat',
            pattern: /([，。；：、！？])\1+/g,
            to: '$1',
            confidence: 'high',
            reason: '连续重复的标点只保留一个。'
        },
        {
            id: 'punct.dash',
            pattern: /(?<=[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef])--+(?=[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef])/g,
            to: '——',
            confidence: 'high',
            reason: '中文破折号使用“——”。'
        },
        {
            id: 'punct.ascii',
            pattern: /([\u4e00-\u9fff])([,;:?!])(?=[\u4e00-\u9fff])/g,
            to: '',
            special: 'ascii',
            confidence: 'high',
            reason: '中文语境下使用全角标点。'
        },
        {
            id: 'punct.ascii-dot',
            pattern: /([\u4e00-\u9fff])\.(?=[\u4e00-\u9fff])/g,
            to: '',
            special: 'ascii',
            confidence: 'high',
            reason: '中文句末使用全角句号“。”。'
        }
    ]

    // 公文格式规则
    const FORMAT_RULES = [
        {
            id: 'format.doc-number-bracket',
            pattern: /(?<![\u4e00-\u9fffA-Za-z])([\u4e00-\u9fff]{1,12})[\[【](\d{4})[\]】]/g,
            to: '',
            special: 'docNumber',
            level: 'suggest',
            manualOnly: true,
            confidence: 'high',
            reason: '发文字号年份使用六角括号“〔〕”。'
        },
        {
            id: 'format.chinese-date',
            pattern: /([〇零一二三四五六七八九]{4})年([一二三四五六七八九十]{1,2})月([一二三四五六七八九十]{1,3})日/g,
            to: '',
            special: 'chineseDate',
            level: 'suggest',
            manualOnly: true,
            confidence: 'high',
            reason: '成文日期使用阿拉伯数字，年月日标全且不编虚位。'
        },
        {
            id: 'format.level-paren',
            pattern: /^(\s*)\(([一二三四五六七八九十]{1,3})\)/g,
            to: '',
            special: 'levelParen',
            level: 'suggest',
            manualOnly: true,
            confidence: 'high',
            reason: '结构层次序数第二层使用全角括号“（一）”。'
        }
    ]

    global.GwProofWords = {
        WORD_RULES: WORD_RULES,
        CONTEXT_RULES: CONTEXT_RULES,
        PUNCT_RULES: PUNCT_RULES,
        FORMAT_RULES: FORMAT_RULES
    }
})(window)
