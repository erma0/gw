window.GW_MAIN_PAGE = true;
window.GW_LOAD_STARTED = Date.now();

document.write("<script type='text/javascript' src='js/settings.js'></script>");
document.write("<script type='text/javascript' src='js/platform.js'></script>");
document.write("<script type='text/javascript' src='js/api.js'></script>");
document.write("<script type='text/javascript' src='js/update.js'></script>");
document.write("<script type='text/javascript' src='js/text.js'></script>");
document.write("<script type='text/javascript' src='js/paragraph.js'></script>");
document.write("<script type='text/javascript' src='js/orgprofile.js'></script>");
document.write("<script type='text/javascript' src='js/recognizer.js'></script>");
document.write("<script type='text/javascript' src='js/formatplan.js'></script>");
document.write("<script type='text/javascript' src='js/docxml.js'></script>");
document.write("<script type='text/javascript' src='js/rules.js'></script>");
document.write("<script type='text/javascript' src='js/compile.js'></script>");
document.write("<script type='text/javascript' src='js/commands/layout.js'></script>");
document.write("<script type='text/javascript' src='js/commands/format.js'></script>");
document.write("<script type='text/javascript' src='js/commands/heading.js'></script>");
document.write("<script type='text/javascript' src='js/commands/quick.js'></script>");
document.write("<script type='text/javascript' src='js/commands/insert.js'></script>");
document.write("<script type='text/javascript' src='js/commands/pagenumber.js'></script>");
document.write("<script type='text/javascript' src='js/commands/clean.js'></script>");
document.write("<script type='text/javascript' src='js/commands/export.js'></script>");
document.write("<script type='text/javascript' src='js/commands/seal.js'></script>");
document.write("<script type='text/javascript' src='js/commands/objects.js'></script>");
document.write("<script type='text/javascript' src='js/commands/security.js'></script>");
document.write("<script type='text/javascript' src='js/data/proof-words.js'></script>");
document.write("<script type='text/javascript' src='js/proofread.js'></script>");
document.write("<script type='text/javascript' src='js/ai.js'></script>");
document.write("<script type='text/javascript' src='js/commands/proofread.js'></script>");
document.write("<script type='text/javascript' src='js/commands/compile.js'></script>");
document.write("<script type='text/javascript' src='js/commands/quote-font.js'></script>");
document.write("<script type='text/javascript' src='js/ribbon.js'></script>");

// 真实加载耗时，替代原来写死的 0；只有确认 <50ms 才值得考虑合并 document.write。
if (window.GwApi && typeof window.GwApi.perfLog === 'function') {
    window.GwApi.perfLog('插件加载', Date.now() - window.GW_LOAD_STARTED);
}

// 启动后静默检查一次 GitHub Release；手动检查走「选项 → 检查更新」。
if (window.GwUpdate && typeof window.GwUpdate.schedule === 'function') {
    window.GwUpdate.schedule();
}
