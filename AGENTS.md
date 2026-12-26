# 开发约定

本文件面向在本仓库工作的开发者和 AI Agent。用户向的功能说明在 [README.md](README.md)，这里只讲代码怎么组织、怎么改、怎么验。

## 仓库构成

- `wps-addon/`：唯一主线，WPS JSAPI + wpsjs + Vite。
- `docs/`：设计、方案等开发文档。
- `legacy/`：本机可选的对照资料（原 VSTO 工程和 VBA 脚本），已忽略，不提交。
- `samples/`：本地回归样本，已被 `.gitignore` 忽略，不提交。
- `wps-addon/scripts/wps-api-lookup.ps1`：WPS 官方文档目录查询工具。

功能现状以 README 为准，不另设功能矩阵。

## 环境与命令

主开发环境为 Windows + WPS 文字，Node.js 18 以上。在 `wps-addon/` 下执行：

```powershell
npm install
npm run check     # node --check 全部 JS
npm test          # 单元与回归测试
npm run build     # 构建到 dist/
npm run build:exe # 构建 Windows 自解压安装包
npm run build:linux # 构建 Linux 离线包（tar.gz + zip，UOS / 麒麟实验支持）
npm run verify    # check + test + build
```

- 构建和单测可以在 Linux 跑；界面、字体和导出只在 Windows 版 WPS 实测过。
- `npm run build:exe` 依赖 `dist/`，输出 `wps-addon-build/xkl-gongwen-wps-v<version>.exe`，加 `-- --offline-dir <dir>` 同时生成网页离线安装用的 7z（目录根为 `<包名>_<版本>`）和 `offline.json`。安装器复制加载项到 `%APPDATA%\kingsoft\wps\jsaddons`，合并 `publish.xml`，只清理同名旧版本，不覆盖其他加载项。CI 的 Ubuntu runner 也会跑这一步验证打包脚本。
- `npm run build:linux` 同样依赖 `dist/`，输出 `wps-addon-build/xkl-gongwen-wps-v<version>-linux.tar.gz` 和同名 `.zip`，包含 `xkl-gw-wps_<version>/`、`install.sh`、`uninstall.sh` 和 `installer/`（脚本源在 `scripts/linux/`）。安装和卸载通过 Python 3 或 Node.js 合并登记，解析失败时保留原文件。默认装到 `~/.local/share/Kingsoft/wps/jsaddons`，可用 `WPS_JSADDONS_DIR` 覆盖。两种网页安装共用跨平台入口。Windows EXE / ZIP 与 Linux 本地包用于离线分发或网页安装失败时的备用安装。
- 日常调试双击 `wps-addon/debug.bat` 或执行 `npm run debug`，内部调用 `scripts/debug.js`，已修正 PATH。手动调试同样用 `node scripts/debug.js`，不要直接 `npx wpsjs debug`，后者会共用正式版标识 `xkl-gw-wps` 导致和安装版争用。调试版使用独立标识 `xkl-gw-wps-dev` 和「公文助手（调试）」选项卡；启动时临时把 `package.json` 的 `name` 改成 `xkl-gw-wps-dev`，`wpsjs` 启动后自动恢复，Vite 开发服务器把 `ribbon.xml` 的控件 id 统一加 `gwdev_` 前缀，`js/ribbon.js` 的 `normalizeControlId()` 会兼容前缀。调试退出时脚本会清理 `publish.xml` 中的 `xkl-gw-wps-dev` 登记；异常关窗残留时手动删除该节点即可。
- 正式版标识 `xkl-gw-wps` 与调试版 `xkl-gw-wps-dev` 独立登记，可以同时保留，互不覆盖。旧脚本可能留下 `name="xkl-gw-wps"` 且指向 `http://127.0.0.1:3889/` 的 `<jspluginonline>` 调试登记，会与正式版冲突：先删本地那条或卸载安装版；重装 exe 会清掉同名的旧式调试条目；网页卸载会逐条禁用所有同名生效条目。
- WPS 个人版 12.1.0.16910 之后限制了 `oem.ini` / `jsplugins.xml`，`publish.xml` 仍有效。`wpsjs build --exe` 会整体覆盖 `publish.xml`，所以安装打包统一用 `scripts/install-exe.ps1` 做节点级合并并清理同名调试登记，改安装逻辑时保留这些行为。
- 发布和 Pages 部署：`scripts/build-exe.js` 产出 exe；`.github/workflows/` 在 push/PR 跑校验，推送到 `main` 或 `v*` 标签都会构建并部署 Pages，更新网页安装页、在线安装资源和离线包；推送 `v*` 标签还会构建 Windows EXE / ZIP、Linux tar.gz / ZIP、`SHA256SUMS.txt` 并创建 Release（站点根页面为 `wps-addon/pages/index.html`，官方 `publish.html` 留作 `/publish.html` 兜底）。Pages 构建时生成网页离线安装用的 `site/addon/xkl-gongwen-wps-v<version>.7z` 与 `offline.json`；`wpsjs publish` 只生成静态文件，需要自己托管且地址最终可访问。

## 代码结构

以下路径默认相对 `wps-addon/`：

| 路径 | 作用 |
| --- | --- |
| `main.js` | 按顺序加载 settings、platform、api、update、text、paragraph、orgprofile、recognizer、formatplan、docxml、rules、compile、commands、ribbon |
| `ribbon.xml` | 功能区声明，回调统一走 `OnAction` |
| `js/ribbon.js` | 按钮分发、图标映射 |
| `js/api.js` | Application / Document / Selection 封装、Undo、字体、路径、错误与提示 |
| `js/update.js` | GitHub Release 检查、版本比较、启动静默检查和手动检查 |
| `js/settings.js` | 唯一设置入口，localStorage；`patch()` 按字段合并保存（可带 `revision` 与 `activeTemplateId` 守卫），写入失败保留内存副本并记录 `getLastError()` |
| `js/platform.js` | 平台能力层 `GwPlatform`：系统识别、路径归一化、链接打开与复制降级、能力诊断、失败记录 |
| `js/paragraph.js` | `GwParagraph`：运行期 `ParagraphRef`、`ParagraphMap` 与插入映射（不用 `w14:paraId` 作主键） |
| `js/recognizer.js` | 纯逻辑结构化标题识别 `GwRecognizer`：前导行、多行标题、三类副标题、屏障与覆盖项 |
| `js/formatplan.js` | `GwFormatPlan`：把识别结果翻译成段落级计划，XML/COM 共用 |
| `js/orgprofile.js` | `GwOrg`：单位信息清洗、占位文案、文号/版记/尾页解析、匹配与词表 |
| `js/text.js` | 公共文本判断：中文语境与歧义标点（引号字体修复与 XML 快路径共用） |
| `js/docxml.js` | XML 快路径：直接读写 `document.xml`，带结构校验和回退 |
| `js/rules.js` | 规则化自动排版、默认规则（含副标题 `subTitle`）、附件区与落款区上下文、图片/图注识别、文件标题下自动补空行、规则编辑、汇编分段上下文（显式边界/跳过区/自动分页空行/标题编号按篇重启）；XML/COM 共享同一份识别结果 |
| `js/compile.js` | 汇编纯逻辑 `GwCompileCore`：大纲/层级识别、旧版汇编稿与一键排版保护检测、受控目录区、XML/COM 段落元数据收集 |
| `js/commands/*.js` | 功能模块，暴露 `GwXxx` 对象 |
| `js/commands/compile.js` | 汇编命令层 `GwCompile`：侧栏生命周期、文件读取与合并、手动设标题、汇编排版、目录生成/刷新与收尾 |
| `js/commands/quote-font.js` | 中文引号字体修复：XML 补 `w:hint="eastAsia"`，回退 COM 逐字符处理 |
| `js/proofread.js`、`js/ai.js`、`js/data/proof-words.js` | 校对规则与词表、AI 协议与重试 |
| `js/commands/proofread.js` | 校对命令层：段落读取、缓存、AI 分批、落笔与撤回 |
| `ui/proofread.*` | 右侧校对侧栏：结果、设置、AI 对话 |
| `ui/compile.html/.css/.js` | 右侧汇编排版侧栏：合并/当前文档模式、标题勾选与手动设置、待合并文件、进度与设置保存 |
| `ui/rules.*` | 排版规则编辑页 |
| `ui/templates.*` | 多模板管理页 |
| `ui/settings.*` | 页面与字体设置 |
| `ui/general.*` | 常规设置：朗读、图片、图标颜色、红头文号、表格段落、启动更新检查 |
| `ui/diagnose.*` | 环境诊断：平台能力、失败记录与报告复制 |
| `ui/org.*` | 单位信息：发文机关、文号、版记、尾页标注与识别词表 |
| `ui/font-change.*`、`ui/font-combo.js`、`ui/font-size.js` | 指定字体替换与字号映射 |
| `ui/clean-guide.*`、`ui/replace.*`、`ui/password.*`、`ui/seal.*` | 清理向导、自定义替换、文档保护、公章设置 |
| `ui/pdf-import.*`、`ui/pdf-loader.js`、`ui/image-export.*` | PDF 转图片插入、图片副本与当前页导出 |
| `ui/dialog.js`、`ui/format-progress.*` | 弹窗统一 Enter 保存 / Esc 关闭；可取消的批量任务进度卡片 |
| `pages/index.html` | GitHub Pages 产品页与在线安装入口，构建时复制到站点根目录 |
| `js/vendor/pdfjs/` | 离线 PDF 渲染库（PDF.js 3.11 legacy） |
| `js/vendor/jszip.min.js` | 离线解析 `.docx` 标题的 JSZip 3.10.1，由 `ui/compile.html` 加载 |
| `scripts/check-js.js`、`scripts/build-exe.js`、`scripts/build-linux-package.js`、`scripts/debug.js`、`scripts/dev-ribbon.js`、`scripts/install-exe.ps1`、`scripts/install-exe.bat`、`scripts/linux/install.sh`、`scripts/linux/uninstall.sh`、`scripts/linux/publish.sh` | 语法检查、自解压安装包与 Linux 离线包组装、调试启动与调试功能区转换、安装脚本 |
| `scripts/wps-api-lookup.ps1` | WPS 官方文档目录查询工具 |

新增功能一般按以下顺序接入：在 `js/commands/` 实现命令并暴露 `GwXxx` → 在 `main.js` 加载模块 → 在 `ribbon.xml` 加入口并在 `js/ribbon.js` 的 `ACTIONS` 注册同名 id → 补测试并到 WPS 实机验证。

## 实现约定

### 界面与入口

- 功能入口优先放顶部 Ribbon，按「组 + 菜单」组织，UI 文案要短，高频功能用大按钮，低频入口收进菜单。
- 需要与正文并排操作、持续显示状态或联动选区的功能可以使用右侧 TaskPane 侧边栏（如校对、汇编排版）；同一功能复用同一个侧边栏实例，不同侧栏各自独立实例；简单设置或长列表可以用弹窗。侧边栏页面必须设置 `window.GW_TASKPANE = true`，否则 `api.js` 的对话框心跳会阻塞标题栏提示；`CreateTaskPane` 不可用时回退非模态 `showDialog`。
- 主机页只负责开关侧栏和投递任务（如 `GwProofread.open(view)` + `gwProofJob`），侧栏页面独占自己的状态与 WPS 事件监听。
- 控件图标统一用 `images/icons/*.png`，规格见下文「图标」；主按钮和菜单入口写 `getImage="GetImage"`；菜单子项要么全带图标、要么全不带；未映射返回空字符串，不用占位图。
- 不使用 `splitButton`（WPS 下图标显示不稳定）；Ribbon `keytip` 已按需求移除，除明确要求外不要补回。
- 设置类入口放组右下角 `<dialogBoxLauncher>`（页面设置、排版规则、字体设置、校对设置）。

### 操作、设置与模板

- 所有文档修改包在 `GwApi.withUndo` / `withUndoAsync` / `withBulk` 里；大量操作前关闭 `Application.ScreenUpdating`，`finally` 恢复。
- 破坏性操作先 `confirm`；文本规范类（中英文空格、标点、括号）未选中时直接处理全文，不弹确认。
- 错误统一用 `GwApi.showError(err, title)`，不静默失败。操作反馈统一用 `GwApi.notify(text)` 只改标题栏，不直接写 `StatusBar`；结果直接可见的成功操作不提示，只提示无结果、隐藏区域（页眉页脚 / 页码 / 样式）、文件路径、长任务和失败/部分失败。批量任务走 `GwApi.runTask` + `ui/format-progress.html`。
- 设置统一走 `GwSettings.get()` / `save()` / `patch()`，不新增零散 localStorage key。弹窗只 `patch()` 本页字段；涉及模板字段的保存带 `activeTemplateId`，防止写到切换后的模板。
- 多模板把页面设置、字体、排版规则和 `rulesAutoNumber` / `rulesIncludeTables` / `attachmentAutoPageBreak` / `attachmentAutoBlankLine` 快照存在 `settings.templates`，`activeTemplateId` 指向当前模板。`GwSettings.get()` 把当前模板回填到顶层字段，`save()` 同步回当前模板；新增排版相关设置要同时写进模板字段，否则切换模板会丢。全局汇编开关放在 `settings.compile`（`appendToCurrent` / `autoPageBreak` / `autoBlankLine` / `autoToc`），不进模板快照，保存时不带 `activeTemplateId`。
- 大纲级别约定：文件标题固定大纲 1，一至四级标题映射大纲 2–5（`RULES_VERSION=6`，规则迁移保留用户自定义值），正文为 10。`heading.js` 的升降级/自动编号与此一致；旧版汇编稿（旧映射下文件标题大纲 10、一至四级标题大纲 1–4）不会被批量改写，侧栏标为疑似旧版，主一键排版会先确认。内置「副标题」（`subTitle`，大纲 10）与主送机关「主送机关」（`addressee`，标题块后可隔空行、整段无句号且以冒号收尾，三号仿宋顶格不缩进；引出语/称呼/带句号的句子不认，不并入 `headingBlockEnd`）与局部字体规则「序号式三级标题」（`title3Seq`，一是/二是链，前缀加粗）、「段首式标题」（`headingPartial`，编号开头且 26 字内出现句号、后面还有正文时前缀套对应级别标题字体）均默认启用；两条局部规则只对前缀应用区间字体，整段仍按正文段落格式，XML 结构不安全时回退 COM。
- 校对设置统一放 `settings.proofread`，不进模板快照；`applied` 归档只在切换文档或范围重建时清空。
- 更新检查统一走 `js/update.js`。`CURRENT_VERSION` 必须与 `package.json` 的 `version` 一致（`tests/update.test.js` 会校验）；改仓库地址同步改 `OWNER` / `REPO`。自动检查可在常规设置关闭，手动检查不受开关影响。更新提示会从 Release 正文的「更新内容」段读取摘要，Release 正文由 `scripts/release-body.js` 结合 `.github/release-template.md` 生成。
- 更新日志放在根目录 `CHANGELOG.md`，按 `## [x.y.z] - YYYY-MM-DD` 分段。发版前补充对应版本内容并核对 `package.json`、`update.js` 和 tag；`tests/update.test.js` 会校验当前版本已有日志段落。
- 加载项标识为 `xkl-gw-wps`，本地调试用独立标识 `xkl-gw-wps-dev`（选项卡「公文助手（调试）」），早期测试版曾用 `xkl-gw-addon`，彼此互不覆盖，安装器只清理同名 `xkl-gw-wps_*` 旧版本目录，不会动调试版。对外名称统一为「小恐龙公文排版助手 WPS 专版」，正式版选项卡用「公文助手」；README 和安装页注明基于原项目二次开发、非官方发布。
- Windows 和 Linux 共用 Pages 安装与更新入口，UOS / 麒麟在目标版本实机回归前保持实验支持。桌面浏览器根据 WPS 本地服务响应展示状态，不按系统屏蔽两种安装方式。移动设备只提供复制安装地址和下载指引，跳过本机 WPS 探测和协议唤起。
- README、安装页与 Release 模板默认推荐「网页离线安装」，安装时「信任并安装」，重启后首次加载点「确定」。站点离线包按 `addon/offline.json` 显示版本，独立安装包按 GitHub Release 实际附件生成链接。两者独立更新，Release API 不可用时保留下载页链接。
- 网页安装页（`pages/index.html`）同时支持离线与在线两种 WPS 加载项登记：离线安装读取 `addon/offline.json`，向 WPS 本地服务 `/deployaddons/runParams` 传 `online: "false"`、7z 地址和 `version`，由 WPS 下载到本机 `jsaddons` 后本地加载；在线安装传 `online: "true"` 和 `addon/` 目录地址（不传 `version`）。切换离线/在线模式前要先 disable 另一模式的同名条目，直接 enable 覆盖不同模式的条目会让 WPS 部署接口长时间无响应。WPS 首次加载会弹「是否信任」提示，点「取消」后会在 `authaddin.json` 留下 `enable: false` 的拒绝记录，之后不再提示，重装或重新登记也不会恢复；该状态 `/publishlist` 读不到，页面只能靠文案和常见问题给出修改 `authaddin.json` 的恢复方法。页面状态优先采用实际安装条目（`<jsplugin>` 或在线安装地址），单独存在 `http://127.0.0.1:3889/` 调试登记时显示「调试模式」。网页卸载遍历 `/publishlist` 中所有同名生效条目（含本地安装、在线安装与调试登记），按各条目原样回传 `online`、`url`、`version`、`customDomain` 逐条禁用；若调试登记无法通过服务移除，页面提示手动清理 `publish.xml` 和 `jsaddons/xkl-gw-wps_*`。WPS 本地服务 `/version` 可能返回 200 但 `/deployaddons/runParams` 返回 503（Subserver not available），页面会调用 `ksoWPSCloudSvr://start=RelayHttpServer` 拉起后重试。页面比较 `/publishlist` 返回的离线版本与 `offline.json` 版本，旧版显示「可更新（离线）」和「更新到 vX.Y.Z」，点击按最新离线包覆盖安装；在线条目没有本地版本号，只显示在线模式。页面加载先静默探测，服务不可达时尝试拉起一次 `ksoWPSCloudSvr` 协议（浏览器弹窗，用户允许后即可读到状态），随后每 2 秒轮询；安装、更新、卸载在服务不可达时也会拉起并等待就绪。Chrome / Edge 的本地网络权限（`loopback-network`，旧版为 `local-network-access`）被拒时页面给出改权限指引、不拉起协议，权限待决时等用户允许后再按需拉起。「重新检测」只重新读取状态、不拉起 WPS，仅在服务已连上但上次操作失败或未确认时出现；轮询进行中的手动检测会排队执行。

### 规则排版

- 主机与汇编侧栏都要在 `rules.js` 前加载 `paragraph.js`、`orgprofile.js`、`recognizer.js` 和 `formatplan.js`。XML 与 COM 构建模型时标记域和修订，识别器跳过这些段落的局部字体覆盖。内置 `recognizer`、`context` 类型不可自定义，`partial` 仅用于识别结果。
- 单位配置由 `GwSettings` 维护 `orgProfiles` 和 `activeOrgProfileId`，`settings.org` 为当前配置。副标题正则的清洗、校验和匹配共用 `GwOrg` 的词表解析。
- 表格转文本必须先确定操作范围。有选区时只读选区的表格，读取失败或没有表格时停止。确认时说明整表转换的范围和数量。
- 自动排版走规则驱动：规则含 `pattern`、`matchType`、`font`、`paragraph`、`builtin` 等标记，按顺序第一条命中生效，未命中按正文规则处理。执行前检查字体是否存在，缺失时提示，不静默替换。
- 标题同时兼容自动编号（多级列表）和手工编号；文件标题居中，一至四级标题首行缩进 2 字符。
- 图片与图注由内置规则 `image` / `caption` 处理：仅含嵌入图片（`w:drawing` 或 VML，排除文本框）的段落居中、无缩进、单倍行距并覆盖节级固定行距，且不占文件标题位；紧跟图片且以“图+编号”开头的短段落为图注，居中、无缩进、单倍行距，字体角色 `caption`。图文混排和未紧跟图片的“图1……”按正文。XML 路径用 `isImageParagraph`，COM 路径用 `Range.InlineShapes.Count`，两条路径共用 `detectRule`。
- 附件区由 `context` 规则 + `createAttachmentTracker` 按顺序判定，COM/XML 共用，选区不启用。只认 `附件：` 后的独立标识段（单个“附件”，多个“附件1”“附件2”），标识后首个非空段为附件标题；多行数字续行不能被三级标题正则抢走。附件说明与续行用悬挂缩进且不改文字，宽度按全角 1 列、半角数字 0.5、半角句点 0.25 估算。注意 WPS 对 `leftChars + hangingChars` 换算与标准 OOXML 不一致：XML 按字号折算 twips 写 `w:left`/`w:hanging`，COM 直接用磅值设 `LeftIndent`/`FirstLineIndent`。标识前无分页时补 `pageBreakBefore`（不插分页符段）；标识与标题间缺空行时补一个空段（XML 用 `insertBlankParagraphBefore` 并把新段排除出文本校验、按插入数修正自动编号索引），已有空行只规范行高，含分页/分节/图片/域的空段不动。
- 落款区由 `context` 规则 `signatureName` / `signatureDate` + `createSignatureTracker` 判定，COM/XML 共用，选区不启用。只认「短署名段紧跟整行成文日期」（阿拉伯或汉字数字，日期要整行匹配）；中间隔空段、带标点的短行、正文句中的日期都不算。默认按加盖印章口径：成文日期右对齐、`rightIndent` 4 字符，署名在其上一行、右缩进按日期与署名宽度差居中计算（保底 2 字符）。`rightIndent` 在 XML 写 `w:ind` 的 `rightChars`/`right`，COM 设 `CharacterUnitRightIndent`/`RightIndent`。署名靠后看一段判定：短署名段紧跟整行成文日期时，当轮直接按署名规则排版，无需回溯（重复排版可零变化跳过）。`signatureAutoBlankLine`（默认开启）控制落款前自动空行：署名命中且前一段为空段时只规范格式，否则在署名段前补一个空段（XML 用 `insertBlankParagraphBefore` 并记入 `insertedNodes`，COM 在上段 `InsertParagraphAfter` 后前移索引），署名段段前分页或上段含分页符时不补。
- 上游 C# 逻辑按功能翻译，保持行为一致，除非明确要改进。
- 涉及 XML 快路径时必须保留写回前结构校验和失败回退（文档超过 20MB 自动回退 COM）；新增场景同步补 `tests/xml-regression.test.js`。
- 测试按模块归并到 `tests/` 现有文件，重复场景合并去重，不保留 `*-fix.test.js` 之类的临时文件。

### 图标

- 只用 Lucide、Tabler 官方 SVG，不手绘、不改 path，也不用 AI 生图或截图代替；无非语义对应图标时换接近的官方图标。
- 规格固定：32×32 RGBA、透明底；默认蓝色套件主色 `#1F5FBF`（31,95,191），黑色套件主色 `#1F2329`（31,35,41）；24 viewBox 官方图标保持 `stroke-width="2"`（渲染到 32px 约 2.67px），不加背景、阴影、渐变。
- 两套图标：`images/icons/*.png`（蓝色默认）与 `images/icons/black/*.png`（黑色，文件名一一对应）；常规设置「图标颜色」切换后经 `ribbonUI.Invalidate()` 重取 `GetImage`。黑色套件由蓝色套件保留 alpha、统一替换 RGB 得到，新增蓝色图标时同步生成黑色版本。
- 渲染在仓库外完成：从 `unpkg.com/lucide-static@latest/icons/<name>.svg` 或 `unpkg.com/@tabler/icons@latest/icons/outline/<name>.svg` 取 SVG，用 Chrome 无头模式输出 32×32 透明 PNG；关键参数 `--window-size=32,32 --force-device-scale-factor=1 --default-background-color=00000000`。仓库只提交 PNG，不放生成脚本。
- 功能区按 16px 显示，必须缩到 16px 复核。`tests/icons.test.js` 校验 32px、透明底、两套颜色和实心像素下限（`alpha>200` 不少于 50），发丝线和整图半透明会失败。
- 新增或改名时同步 `js/ribbon.js` 的 `IMAGE_MAP`、`ribbon.xml` 控件和 `tests/ribbon.test.js`；不允许未引用 PNG 或映射到不存在的文件，一个 PNG 可复用（如 `align-center`）。

## API 查找

先查本地类型声明：

- `node_modules/wps-jsapi-declare/lib.wps.d.ts`（Word 对象模型）
- `node_modules/wps-jsapi-declare/index.d.ts`（加载项能力、FileSystem、TaskPane、PluginStorage）
- `node_modules/wps-jsapi-declare/addon.wps.d.ts`（ApiEvent 事件）

官方入口：

- [加载项概述](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/addin-overview)
- [开发说明与发布](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/wps-addin-development-instructions)
- [自定义功能区](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/customize-ribbon/overview)
- [任务窗格](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/TaskPane/task-pane-overview)
- [Web 对话框](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/Application/member/ShowDialog)
- [事件](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/event/event-overview)
- [PluginStorage](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/PluginStorage/obj)
- [加载项性能](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/wps-addin-performance)

需要查官方语义或方法页时用目录查询脚本，缓存 `wps-addon/.cache/` 不要提交：

```powershell
.\wps-addon\scripts\wps-api-lookup.ps1 "PageSetup"
.\wps-addon\scripts\wps-api-lookup.ps1 "Document 对象成员" -Open
```

官方文档中不少条目沿用 Word/VBA 参考，不能直接当作 JSAPI 运行时能力；类型声明用于确定接口是否存在，关键行为以实机验证为准。

## 已知限制与兼容性注意

- **VBA / VBProject**：WPS 个人版不包含 VBA 宏环境（宏功能仅在专业版增强版 / WPS+ 中提供），本插件不提供 VBA 注入/执行入口；原版 VBA 脚本里有价值的功能，可以按需用 WPS JSAPI 重写实现。
- **样式快捷键**：本版不提供，也不作为后续计划（原版基于 `Application.KeyBindings`，需求收益不大）。
- **同格式选择**：直接使用 WPS 原生「选择」菜单（排版组，紧挨格式刷），不自行实现 `SelectSimilarFormatting`；官方入口更完整，也没有必要重复造入口。
- **图片副本与当前页导出**：默认配置是标清 PNG（`imageScale = 0`、`imageFormat = 'png'`），与当前页图片一致，优先走 `ActiveWindow.ActivePane.Pages.Item(i).SaveAsPNG`（约 96 DPI）；只有选择 JPG 或高清倍率（`imageScale > 0`）时才走临时 PDF + 本地 PDF.js，原生接口失败时回退 PDF 渲染。页面集合从 `ActiveWindow.ActivePane.Pages` 获取（类型声明只暴露 `Pane.Pages`，不要用 `Document.Pages`）。`Page.EnhMetaFileBits` 能取到 EMF 字节，但 webview 没有原生 EMF 解码能力。
- **StatusBar**：官方文档明确标注 WPS 文字的 `Application.StatusBar` 不再支持，反馈统一走 `GwApi.notify()`；对话框由宿主补发提示。
- **侧栏与缓存**：TaskPane 侧栏依赖 `wps.CreateTaskPane` / `GetTaskPane`，创建失败回退非模态 `showDialog`。校对缓存以 `PluginStorage` 为主并写 localStorage 兜底（`PluginStorage` 不持久化，不能依赖跨进程保留），读取时按段落指纹、范围和基础设置校验。AI 请求由 webview 直连服务商，受运行环境的 CORS、混合内容和网络影响，本地渠道可免 Key。
- **校对增量**：全文自动增量在段落数超过 1500 或 XML 快路径降级为 COM 时关闭，只保留手动「重新校对」；校对固定检查全文，不启用选区模式。
- **朗读**：使用 Web Speech API，中文语音依赖系统。
- **调试副作用**：`wpsjs debug` 会改写 `package.json` 的 `scripts.dev`，`scripts/debug.js` 会在启动后恢复 `package.json` 的原始内容；异常中断时可手动检查 `name` 是否仍是 `xkl-gw-wps`。

## 验证清单

提交前至少完成：

1. `npm run verify` 通过（含 check、test、build）。开发中可单独跑 `npm test`。
2. 改到安装器或发布流程时跑 `npm run build:exe`，解包确认 `install.ps1`、`install.bat`、`xkl-gw-wps_<version>/` 都在。改到 Linux 发布时跑 `npm run build:linux`，确认包含 `install.sh`、`uninstall.sh`、`installer/publish.sh`、`installer/xmldom/` 和 `xkl-gw-wps_<version>/`。将 `WPS_JSADDONS_DIR` 指向临时目录试装和卸载，检查其他加载项、调试版和损坏的原登记均保留。
3. WPS 实机加载正常：Ribbon 分组与组启动器正常，相关弹窗/侧栏能打开并读写文档，选区与全文场景各测一次，撤销可用，无控制台报错。
4. 涉及排版识别时，用本地 `samples/测试文件.docx` 回归对比。
   - 在 `wps-addon/` 下运行 `node scripts/format-samples.js` 可在 `samples/format-regression/` 生成四份合成 DOCX，已有文件不覆盖。默认模板下各排版两次，检查副标题和主送机关之间只有一行空行、并列机关顶格、个人称呼和正文缩进两字符。长文档保留 2101 段。`npm run test:xml` 在内存中执行同组双轮回归。
   - 用 `node scripts/check-perf-results.js ../samples/perf-suite/results/group-large.json` 复核已有实机记录，可传入多个文件。每轮命令及功能断言都需成功。分开比较首次与预热轮、命令耗时 `ms` 和端到端耗时 `wall`，勿将历史记录当作本轮实测。
5. 更改网页安装页时，按 Pages 的子路径部署结构验证状态、切换、更新、卸载、权限被拒、元数据缺失、移动端和下载页降级。发布前在目标 WPS 客户端验证两次信任提示与重启加载。
6. 功能有增减时同步更新 `README.md`，必要时更新 `AGENTS.md` 和网页安装页。

## 提交与发布

- 提交遵循最小独立粒度：一个功能或一个修复一个 commit；信息用 conventional commit，如 `feat(wps): ...`、`fix(wps): ...`、`docs: ...`、`chore(wps): ...`。
- 不提交 `node_modules/`、`dist/`、`wps-addon-build/`、`wps-addon-publish/`、`.cache/`、`samples/`、`legacy/`。
- 发布：确认 `wps-addon/package.json`、`wps-addon/package-lock.json` 的 `version` 与 `js/update.js` 的 `CURRENT_VERSION` 和 tag 一致（如 `1.0.0` ↔ `v1.0.0`），并在根目录 `CHANGELOG.md` 写好对应版本段落和日期 → 本地跑 `npm run verify`、`npm run build:exe` 和 `npm run build:linux` → 提交推送 `main` → 打 tag 并推送 `git push origin v1.0.0`。Release workflow 会重新校验并构建 Windows EXE / ZIP、Linux tar.gz / ZIP、`SHA256SUMS.txt`，用 `scripts/release-body.js` 把该版本更新日志拼进 Release 正文并创建 GitHub Release；Pages workflow 同时更新网页安装页。
