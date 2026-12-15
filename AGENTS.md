# 开发约定

本文件面向在本仓库工作的开发者和 AI Agent。用户向的功能说明在 [README.md](README.md)，这里只讲代码怎么组织、怎么改、怎么验。

## 仓库构成

- `wps-addon/`：唯一主线，WPS JSAPI + wpsjs + Vite。
- `legacy/`：本机可选的对照资料，原 VSTO 工程和 VBA 脚本，已忽略、不提交；原版见上游仓库。
- `wps-addon/scripts/wps-api-lookup.ps1`：WPS 官方文档目录查询工具。
- `samples/`：本地回归样本，已被 `.gitignore` 忽略，不提交。

功能现状以 README 为准，不另设功能矩阵。

## 环境与命令

Windows + WPS 文字，Node.js 18 以上。在 `wps-addon/` 下执行：

```powershell
npm install
npm run check     # node --check 全部 JS
npm test          # 单元与回归测试
npm run build     # 构建到 dist/
npm run build:exe # 构建 Windows 自解压安装包
npm run verify    # check + test + build，一次跑完
```

`npm run build:exe` 依赖 `dist/`。安装包输出到 `wps-addon-build/wps-addon-<version>.exe`；安装时把加载项复制到 `%APPDATA%\kingsoft\wps\jsaddons`，合并 `publish.xml`，不覆盖其他加载项。CI 的 Ubuntu runner 也会跑这一步，验证打包脚本。

构建和单元测试可以在 Linux 跑，但界面、字体、导出只在 Windows 版 WPS 实测过。

日常调试双击 `wps-addon/debug.bat`，或执行 `npm run debug`，两者走同一个脚本，脚本内已修正 PATH。

用 exe 装过之后再跑 `npm run debug`，`publish.xml` 会同时存在本地 `jsplugin` 和调试 `jspluginonline` 两条同名记录。调试前先删掉本地那条，或先卸载安装版；重新装 exe 时安装器会清掉调试条目。

手动起调试必须先修正 PATH，否则 wpsjs 调用的 `REG QUERY` 会命中 Python Impacket 的 `reg.py`：

```powershell
$env:PATH = "C:\Windows\System32;$env:PATH"
npx wpsjs debug
```

打包与发布：

```powershell
npm run build:exe   # 本项目发布用：exe 安装包，合并 publish.xml
npm run build:exe -- --payload ..\offline   # 同时导出离线包目录，和 exe 内容一致
npx wpsjs build     # 官方离线插件包，输出到 wps-addon-build/
npx wpsjs publish   # 官方的在线安装页，输出到 wps-addon-publish/；CI 会自动发布到 Pages
```

WPS 个人版 12.1.0.16910 之后限制了 `oem.ini` / `jsplugins.xml`，`publish.xml` 仍然有效。`wpsjs build --exe` 会整体覆盖 `publish.xml`，多加载项时会丢别人的登记，所以本项目改用 `scripts/install-exe.ps1` 做节点级合并，并清掉同名 `jspluginonline` 调试登记。改安装逻辑时保留这些行为。

`wpsjs publish` 只生成静态文件，`wps-addon-build` 和 `publish.html` 要自己托管到静态服务器或 GitHub Pages，地址必须最终可访问。`.github/workflows/pages.yml` 会在推送 `v*` 标签或手动触发时，把加载项和安装页部署到 GitHub Pages（`https://erma0.github.io/gw/`）；站点根页面使用 `wps-addon/pages/index.html`，官方 `publish.html` 保留在 `/publish.html` 作为兜底。换域名后不需要改页面里的加载项地址，页面会按当前站点相对路径推导。WPS 应用中心 / WebOffice 插件市场是另一条上架渠道，不是 wpsjs 加载项托管。

## 代码结构

| 路径 | 作用 |
| --- | --- |
| `main.js` | 按顺序加载 settings、api、update、text、docxml、rules、commands、ribbon |
| `ribbon.xml` | 功能区声明，回调统一走 `OnAction` |
| `js/ribbon.js` | 按钮分发、图标映射 |
| `js/api.js` | Application / Document / Selection 封装、Undo、字体、路径、错误与提示 |
| `js/update.js` | GitHub Release 检查、版本比较、启动静默检查和手动检查 |
| `js/settings.js` | 唯一设置入口，localStorage；`patch()` 按字段合并保存 |
| `js/text.js` | 公共文本判断：中文语境与歧义标点（引号字体修复与 XML 快路径共用） |
| `js/docxml.js` | XML 快路径：直接读写 `document.xml`，带结构校验和回退 |
| `js/rules.js` | 规则化自动排版、默认规则、附件区上下文与图片/图注识别、规则编辑 |
| `js/commands/*.js` | 功能模块，暴露 `GwXxx` 对象 |
| `js/commands/quote-font.js` | 中文引号字体修复：XML 补 `w:hint="eastAsia"`，回退 COM 逐字符处理 |
| `js/proofread.js` | 校对规则扫描、AI 结果解析、冲突合并、增量重算 |
| `js/ai.js` | AI 渠道协议、请求重试、模型列表与连通性测试 |
| `js/data/proof-words.js` | 校对词表与标点 / 格式规则 |
| `js/commands/proofread.js` | 校对命令层：段落读取、缓存、AI 分批、落笔与撤回 |
| `ui/proofread.*` | 右侧校对侧栏：结果、设置、AI 对话 |
| `ui/rules.*` | 排版规则编辑页 |
| `ui/templates.*` | 多模板管理页 |
| `ui/settings.*` | 页面与字体设置 |
| `ui/general.*` | 常规设置：朗读、图片、红头文号、表格段落、启动时检查更新 |
| `ui/replace.*` | 自定义替换规则与执行 |
| `ui/font-change.*`、`ui/font-combo.js`、`ui/font-size.js` | 指定字体替换与字号映射 |
| `ui/clean-guide.*` | 批量清理向导 |
| `ui/password.*` | 文档保护与密码 |
| `ui/seal.*` | 公章插入设置 |
| `ui/pdf-import.*`、`ui/pdf-loader.js` | PDF 转图片插入 |
| `ui/image-export.*` | 图片副本与当前页导出 |
| `ui/dialog.js` | 弹窗统一 Enter 保存、Esc 关闭 |
| `ui/format-progress.*` | 批量任务进度卡片，可取消 |
| `pages/index.html` | GitHub Pages 产品页与在线安装入口，构建时复制到站点根目录 |
| `js/vendor/pdfjs/` | 离线 PDF 渲染库（PDF.js 3.11 legacy） |
| `scripts/check-js.js` | 全量 JS 语法检查 |
| `scripts/build-exe.js` | 组装 7z 自解压安装包 |
| `scripts/install-exe.ps1` | 安装时复制文件、合并 `publish.xml`，成功后清理旧版本目录 |
| `scripts/install-exe.bat` | 自解压包入口，调用 PowerShell |
| `scripts/wps-api-lookup.ps1` | WPS 官方文档目录查询工具 |

新增功能按以下顺序接入：

1. 在 `js/commands/` 实现命令并暴露 `GwXxx`。
2. 在 `main.js` 里加载该模块。
3. 在 `ribbon.xml` 对应分组加按钮或菜单项，在 `js/ribbon.js` 的 `ACTIONS` 注册同名 id。
4. 跑 `npm run check`、`npm test`、`npm run build`，再到 WPS 实机验证。

## 实现约定

- 功能入口统一放顶部 Ribbon，按「组 + 菜单」组织，不新增任务窗格或侧边栏；UI 文案要短。唯一例外是「校对」组的右侧 TaskPane，因为结果列表必须与正文并排；不要把这个例外扩展到其他功能。
- 校对状态与 WPS 事件由侧栏页面独占，主页只通过 `GwProofread.open(view)` 开关窗口并投递 `gwProofJob`；侧栏页面必须设置 `window.GW_TASKPANE = true`，否则 `api.js` 的对话框心跳会堵住标题栏提示。
- 校对设置统一放 `settings.proofread`，不进模板快照。`applied` 归档只在切换文档或范围重建时清空，重新扫描、设置变更和 AI 失效不能清掉它。
- 控件图标统一用 `images/icons/*.png`，规格见下文「图标」；主按钮和菜单入口写 `getImage="GetImage"`；菜单内子项要么全带图标、要么全不带，保持文字对齐；未映射时返回空字符串，不用占位图。
- 不使用 `splitButton`，WPS 下图标显示不稳定。
- 组右下角用 `<dialogBoxLauncher>` 放设置类入口（页面设置、排版规则、字体设置）。
- 长列表放独立弹窗，Ribbon 只留入口，避免菜单过长。
- 所有文档修改包在 `GwApi.withUndo(name, fn)` 里。
- 破坏性操作先 `confirm`；文本规范类（中英文空格、标点、括号）未选中时直接处理全文，不再弹确认。
- 设置统一走 `GwSettings.get()` / `GwSettings.save()` / `GwSettings.patch()`，不新增零散 localStorage key；弹窗保存只 `patch()` 本页字段，模板相关保存带 `activeTemplateId` 防止写到切换后的模板。
- 更新检查统一走 `js/update.js`。`CURRENT_VERSION` 必须与 `package.json` 的 `version` 一致，`tests/update.test.js` 会校验；仓库地址变更时同步改 `OWNER` / `REPO`。自动检查可在常规设置关闭，手动检查不受开关影响。
- 加载项标识为 `xkl-gw-wps`，早期测试版曾用 `xkl-gw-addon`；两者互不覆盖，可同时安装，安装器只清理同名旧版本。
- 对外名称统一为「小恐龙公文排版助手 WPS 专版」，选项卡用「公文助手」；README 和安装页注明基于原项目二次开发，非官方发布。
- 错误统一用 `GwApi.showError(err, title)`，不静默失败。
- 操作反馈统一用 `GwApi.notify(text)`，只改窗口标题栏，不弹提示窗；不直接写 `StatusBar`。
- 结果直接可见的成功操作不提示；只提示无操作结果、隐藏区域（页眉页脚 / 页码 / 样式）、文件路径、长任务以及失败或部分失败。
- 大量操作前设置 `Application.ScreenUpdating = false`，`finally` 恢复。
- 自动排版走规则驱动：规则包含 `pattern`、`matchType`、`font`、`paragraph` 和 `builtin` 标记；第一条命中的规则生效，未命中按正文规则处理。
- 多模板把页面设置、字体、排版规则和 `rulesAutoNumber` / `rulesIncludeTables` 快照存在 `settings.templates`，`activeTemplateId` 指向当前模板。`GwSettings.get()` 把当前模板回填到顶层字段，`save()` 再同步回当前模板；新增排版相关设置要同时写进模板字段，否则切换模板会丢。
- 执行规则排版前检查字体是否存在，缺失时提示，不静默替换。
- 标题同时兼容自动编号（多级列表）和手工编号；文件标题居中，一至四级标题首行缩进 2 字符。
- 图片与图注由内置规则 `image` / `caption` 处理：仅含嵌入图片（内联 `w:drawing` 或 VML 图片，不含文本框）的段落走图片规则，居中、无缩进、单倍行距，显式覆盖节级 28 磅固定行距，且不占文件标题位；紧跟图片、以“图+编号”开头的短段落走图注规则，居中、无缩进、单倍行距，字体角色 `caption`（默认小四仿宋）。图文混排和未紧跟图片的“图1……”仍按正文。XML 路径用 `isImageParagraph`，COM 路径用 `Range.InlineShapes.Count` 判断，两条路径共用 `detectRule`。
- 附件区只认附件说明（行首 `附件：`）之后的独立标识段：单个附件标识为“附件”，多个附件为“附件1”“附件2”，标识后的首个非空段按附件标题处理；附件说明的多行数字续行不能被三级标题正则抢走，附件说明与续行按悬挂缩进排版：首行分别从首行缩进位置或上一行序号位置起，超长名称回行与附件名称首字对齐（宽度按全角 1 列、半角数字 0.5、半角句点 0.25 估算），不改正文文字。注意 WPS 对 `leftChars + hangingChars` 的换算与标准 OOXML 不一致，XML 悬挂缩进按字号折算 twips 写 `w:left`/`w:hanging`，COM 直接用磅值设 `LeftIndent`/`FirstLineIndent`，不再写字符单位属性。这三类内置规则 `matchType` 为 `context`，由 `createAttachmentTracker` 按段落顺序判定，COM 与 XML 两条路径共用；选区排版不做附件上下文识别。标识前没有手动分页/分节/段前分页时补 `pageBreakBefore`（段前分页），不插入分页符段；标识与标题之间缺空行时补一个空段（XML 用 `insertBlankParagraphBefore`，并把新段从文本一致性校验中排除、按插入数修正自动编号目标索引），已有空行只规范行高，含分页/分节/图片/域的空段不动。
- 上游 C# 逻辑按功能翻译，保持行为一致，除非明确要改进。
- 改动涉及 XML 快路径时，必须保留写回前的结构校验和失败回退；新增场景同步补 `tests/xml-regression.test.js`。
- 测试按模块归并到 `tests/` 现有文件，重复场景合并去重，不保留 `*-fix.test.js` 之类的临时测试文件。

### 图标

- 只用 Lucide、Tabler 的官方 SVG，不手绘、不改 path，也不用 AI 生成图或截图代替；找不到语义对应的图标就换一个接近的官方图标。
- 规格固定：32×32 RGBA、透明底、主色 `#1F5FBF`（31,95,191）。24 viewBox 的官方图标保持 `stroke-width="2"`，渲染到 32px 约 2.67px；不加背景、阴影、渐变。
- 渲染在仓库外完成：从 `unpkg.com/lucide-static@latest/icons/<name>.svg` 或 `unpkg.com/@tabler/icons@latest/icons/outline/<name>.svg` 取 SVG，用 Chrome 无头模式输出 32×32 透明 PNG，仓库只提交 PNG，不放生成脚本。关键参数：`--window-size=32,32 --force-device-scale-factor=1 --default-background-color=00000000`。
- 功能区按 16px 显示，必须缩到 16px 复核。`tests/icons.test.js` 会卡 32px、透明底、颜色和实心像素下限（`alpha>200` 不少于 50 个）；发丝线、整图半透明都会失败。
- 新增或改名时同步 `js/ribbon.js` 的 `IMAGE_MAP`、`ribbon.xml` 控件和 `tests/ribbon.test.js`。不允许未引用的 PNG，也不允许映射到不存在的文件；一个 PNG 可被多个控件复用（如 `align-center`）。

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

需要查官方语义或方法页时用目录查询脚本：

```powershell
.\wps-addon\scripts\wps-api-lookup.ps1 "PageSetup"
.\wps-addon\scripts\wps-api-lookup.ps1 "Document 对象成员" -Open
```

目录缓存在 `wps-addon/.cache/`，不要提交。类型声明和实机行为优先于可能过期的旧文档。

## 已知限制

- `VBProject` 不可用，原 VBA 注入无法迁移。
- 没有可靠的 `SelectSimilarFormatting` 多区域选择，插件不再自绘入口，统一使用 WPS 原生「选择」菜单（排版组，紧挨格式刷）。
- 图片副本默认用临时 PDF + 本地 PDF.js；标准清晰度用 `ActiveWindow.ActivePane.Pages.Item(i).SaveAsPNG`（约 96 DPI）。`Document.Pages` 实机返回 0，必须走 `ActivePane.Pages`；当前页同样走 `SaveAsPNG`，失败回退高清副本。JS 无法解码 EMF。
- 样式快捷键依赖 Word `KeyBindings`，WPS JSAPI 不支持。
- WPS 文字不支持 `Application.StatusBar`，操作反馈统一走 `GwApi.notify()`（只改窗口标题栏，不弹提示窗）。对话框由宿主补发提示；批量任务（含一键排版）走 `GwApi.runTask` + `ui/format-progress.html`，可取消。
- Ribbon `keytip` 已按需求主动移除，不是兼容性问题；除明确要求外不要补回。
- 校对侧栏依赖 `wps.CreateTaskPane` / `GetTaskPane`；创建失败时回退非模态 `showDialog`。AI 请求由 webview 直连服务商，受 CORS、混合内容和网络环境影响；本地渠道可免 Key。
- 校对缓存使用 `PluginStorage`（不可跨进程持久化）并带 localStorage 兜底，读取时按段落指纹、范围和基础设置校验；WPS 重启后缓存为空，需要重新校对。
- 全文自动增量在段落数超过 1500 或 XML 快路径失败降级为 COM 时关闭，只保留手动「重新校对」；选区模式不做自动增量，内容变化只提示「选区已变动」。
- 朗读使用 Web Speech API，中文语音依赖系统。
- `wpsjs debug` 会改写 `package.json` 的 `scripts.dev`，出现 diff 属正常。
- WPS 与 Word 行为不完全一致，关键接口先做特性检测和最小实机验证。

## 验证清单

每次提交前至少完成：

1. `npm run check` 通过。
2. `npm test` 通过（规则识别、命令层、Ribbon 控件与图标一致性）。
3. `npm run build` 通过；也可以直接跑 `npm run verify`。
4. 改到安装器或发布流程时，再跑 `npm run build:exe`，解包确认 `install.ps1`、`install.bat` 和 `xkl-gw-wps_<version>/` 都在。
5. WPS 实机加载，「公文助手」选项卡的 9 个分组和 4 个组启动器正常，校对侧栏能打开、切换视图并读写文档。
6. 涉及的操作在选区 / 全文两种场景下各测一次。
7. 撤销可用，无控制台报错。
8. 功能有增减时同步更新 `README.md`。
9. 涉及排版识别时，用本地 `samples/测试文件.docx` 做回归对比。

## 提交

- 提交信息用 `feat(wps): ...` 或 `fix(wps): ...`。
- 一个独立功能或修复一个 commit，完成后推送。
- 不提交 `node_modules/`、`dist/`、`wps-addon-build/`、`wps-addon-publish/`、`.cache/`、`samples/`、`legacy/`。
- CI 在 push `main` 和 PR 时跑 check、test、build、build:exe，并校验 `install-exe.ps1` 语法和 exe 内容；推送 `v*` 标签会构建 `wps-addon-vX.Y.Z.exe`、自包含 `wps-addon-vX.Y.Z.zip`、`SHA256SUMS.txt`，并创建 Release 和 GitHub Pages 在线安装页。

## 发布

1. 确认 `wps-addon/package.json` 的 `version` 与要打的 tag 一致，例如 `1.0.0` 对应 `v1.0.0`；同时把 `js/update.js` 的 `CURRENT_VERSION` 改成同一个值。
2. 本地跑 `npm run verify` 和 `npm run build:exe`，确认测试、构建、安装包都正常。
3. 提交并推送 `main`。
4. 打 tag 并推送：

```powershell
git tag v1.0.0
git push origin v1.0.0
```

5. Release workflow 会重新跑 `verify`，构建 exe、自包含 zip 和校验文件并创建 GitHub Release；Pages workflow 同时更新在线安装页。
