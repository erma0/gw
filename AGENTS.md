# 项目开发约定

本文件面向在本仓库工作的开发者和 AI Agent。项目主线是 WPS 版公文排版加载项；原 Word/VSTO 与 VBA 资料已移入 `legacy/`，只读参考。

## 项目定位

- `wps-addon/`：唯一主线，WPS JSAPI + wpsjs + Vite。
- `legacy/src/`：原 VSTO 工程，只读，用于对照行为，不参与构建。
- `legacy/VBA Script/`、`legacy/VBA指南.md`、`legacy/img/`：原版 VBA 资料；WPS 版不支持 VBA，仅作历史参考。
- `scripts/wps-api-lookup.ps1`：WPS 旧版文档目录查询工具。
- `samples/测试文件.docx`：本地回归样本，已忽略，不提交。

功能现状以 `README.md` 为准，不再单独维护功能矩阵文档。

## 环境与命令

在 `wps-addon/` 下执行：

```powershell
npm install
npm run check    # node --check 全部 JS
npm test
npm run build
```

或一次完成语法检查、测试和构建：

```powershell
npm run verify
```

日常调试双击 `wps-addon/debug.bat`，或在 `wps-addon/` 下执行 `npm run debug`，两者走同一个脚本，已内置 PATH 修正。

手动起调试时必须先修正 PATH，否则 wpsjs 调用的 `REG QUERY` 会命中 Python Impacket 的 `reg.py`：

```powershell
$env:PATH = "C:\Windows\System32;$env:PATH"
npx wpsjs debug
```

其他命令：

```powershell
npx wpsjs build     # 离线插件包，输出到 wps-addon-build/
npx wpsjs publish   # 在线发布，输出到 wps-addon-publish/
```

WPS 个人版 12.1.0.16910 之后限制旧的 oem.ini/jsplugins.xml 部署，发布走 `wpsjs publish` 或离线安装。

## 代码结构

| 路径 | 作用 |
|---|---|
| `main.js` | 按顺序加载 settings、api、rules、commands、ribbon |
| `ribbon.xml` | 功能区声明，回调统一走 `OnAction` |
| `js/ribbon.js` | 按钮分发、图标映射 |
| `js/api.js` | Application/Document/Selection、Undo、字体、路径、错误提示 |
| `js/settings.js` | 唯一设置入口，localStorage |
| `js/rules.js` | 规则化自动排版、默认规则、规则编辑 |
| `js/commands/*.js` | 功能模块，暴露 `GwXxx` 对象 |
| `ui/rules.*` | 排版规则编辑页 |
| `ui/settings.*` | 页面与字体设置 |
| `ui/general.*` | 常规设置：朗读、图片清晰度、红头文号、表格排版 |
| `ui/replace.*` | 自定义替换规则 |
| `ui/font-size.js` | 中文字号与磅值映射 |
| `ui/font-change.*` | 指定字体替换 |
| `ui/clean-guide.*` | 批量清理向导 |
| `ui/password.*` | 文档保护与密码 |
| `ui/seal.*` | 公章插入设置 |
| `ui/pdf-import.*` | PDF 转图片插入 |
| `ui/dialog.js` | 弹窗统一 Enter 保存、Esc 关闭 |
| `ui/toast.*` | 无边框操作反馈浮层，自动关闭 |
| `ui/format-progress.*` | 一键排版进度卡片，可取消 |
| `js/vendor/pdfjs/` | 离线 PDF 渲染库（PDF.js 3.11 legacy） |
| `scripts/check-js.js` | 全量 JS 语法检查 |

新增功能按以下顺序接入：

1. 在 `js/commands/` 实现命令并暴露 `GwXxx`。
2. 在 `main.js` 加载该模块。
3. 在 `ribbon.xml` 对应分组加按钮或菜单项，在 `js/ribbon.js` 的 `ACTIONS` 注册同名 id。
4. 跑 `node --check`、`npm test`、`npm run build`，再到 WPS 实机验证。

## 实现约定

- 功能入口统一放顶部 Ribbon，按「组 + 菜单」组织，不新增任务窗格或侧边栏；UI 文案短。
- 控件图标统一用 `images/icons/*.png`，规格与来源见下文「图标」；功能区主按钮和菜单入口写 `getImage="GetImage"`；菜单内子项要么全部带图标、要么全部不带，保持同一菜单内文字对齐；未映射时返回空字符串，不使用占位图。
- 不使用 `splitButton`，WPS 下其图标显示不稳定。
- 组右下角用 `<dialogBoxLauncher>` 放设置类入口（页面设置、排版规则、字体设置）。
- 长列表放独立弹窗，Ribbon 只留入口，避免菜单过长。
- 所有文档修改包在 `GwApi.withUndo(name, fn)` 里。
- 破坏性操作先 `confirm`；未选中时明确提示将执行全文。
- 设置统一走 `GwSettings.get()` / `GwSettings.save()`，不新增零散 localStorage key。
- 错误统一用 `GwApi.showError(err, title)`，不静默失败。
- 操作反馈统一用 `GwApi.notify(text)`，不直接写 `StatusBar`。
- 结果直接可见的成功操作不提示；只提示无操作结果、隐藏区域（页眉页脚/页码/样式）、文件路径、长任务以及失败或部分失败。
- 大量操作前设置 `Application.ScreenUpdating = false`，`finally` 恢复。
- 自动排版走规则驱动：规则包含 pattern、matchType、font、paragraph 和 builtin 标记；第一条命中的规则生效，未命中按正文规则处理。
- 执行规则排版前检查字体是否存在，缺失时提示，不静默替换。
- 标题同时兼容自动编号（多级列表）和手工编号；文件标题居中，一至四级标题首行缩进 2 字符。
- 旧 C# 逻辑按功能翻译，保持行为一致，除非明确要改进。

### 图标

- 只用 Lucide、Tabler 的官方 SVG，不手绘（GDI+、Canvas、System.Drawing 都不行），不改 path，不用 AI 生成图或截图代替。找不到语义完全对应的图形就换一个接近的官方图标，不自己造。
- 规格固定：32×32 RGBA、透明底、主色 `#1F5FBF`（31,95,191）。24 viewBox 的官方图标保持 `stroke-width="2"`，渲染到 32px 约 2.67px；不加背景、阴影、渐变。
- 渲染在仓库外完成：从 `unpkg.com/lucide-static@latest/icons/<name>.svg` 或 `unpkg.com/@tabler/icons@latest/icons/outline/<name>.svg` 取 SVG，用 Chrome 无头模式输出 32×32 透明 PNG，仓库只提交 PNG，不放生成脚本。关键参数：`--window-size=32,32 --force-device-scale-factor=1 --default-background-color=00000000`。
- 功能区按 16px 显示，必须缩到 16px 复核。`tests/icons.test.js` 会卡 32px、透明底、颜色和实心像素下限（`alpha>200` 不少于 50 个）；发丝线、整图半透明都会失败。
- 新增或改名时同步 `js/ribbon.js` 的 `IMAGE_MAP`、`ribbon.xml` 控件和 `tests/ribbon.test.js`。不允许未引用的 PNG，也不允许映射到不存在的文件；一个 PNG 可被多个控件复用（如 `align-center`）。

## API 查找

先查本地类型声明：

- `wps-addon/node_modules/wps-jsapi-declare/lib.wps.d.ts`（Word 对象模型）
- `wps-addon/node_modules/wps-jsapi-declare/index.d.ts`（加载项能力、FileSystem、TaskPane、PluginStorage）
- `wps-addon/node_modules/wps-jsapi-declare/addon.wps.d.ts`（ApiEvent 事件）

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
.\scripts\wps-api-lookup.ps1 "PageSetup"
.\scripts\wps-api-lookup.ps1 "Document 对象成员" -Open
```

目录缓存到 `.cache/`，不要提交。类型声明和实机行为优先于可能过期的旧文档。

## 已知限制

- `VBProject` 不可用，原 VBA 注入无法迁移。
- 没有可靠的 `SelectSimilarFormatting` 多区域选择，插件不再自绘入口，统一使用 WPS 原生「选择」菜单（排版组，紧挨格式刷）。
- 图片副本默认用临时 PDF + 本地 PDF.js 渲染；标准清晰度改用 `ActiveWindow.ActivePane.Pages.Item(i).SaveAsPNG`（约 96 DPI，类型声明和 COM 实测可用，官方在线文档未单列）。`Document.Pages` 实机返回 0，必须走 `ActivePane.Pages`；当前页图片同样用原生 `SaveAsPNG`，不可用时回退高清图片副本。JS 无法解码 EMF。
- 样式快捷键依赖 Word `KeyBindings`，WPS JSAPI 不支持。
- WPS 文字不支持 `Application.StatusBar`（官方文档标注"不再支持此属性"），状态栏提示不会显示；主页面操作反馈统一走 `GwApi.notify()`（无边框 toast 窗口 `ui/toast.html`，按文档隔离并带心跳），对话框页面写入待处理提示，关闭后由宿主补发 toast，无 `PluginStorage` 时才回退窗口标题。批量任务（含一键排版）统一走 `GwApi.runTask` 驱动 `ui/format-progress.html`（可取消，关窗即取消）。
- Ribbon `keytip` 已按需求主动移除，并非兼容性问题；除明确要求外不要补回。
- 朗读使用 Web Speech API，中文语音依赖系统。
- `wpsjs debug` 会改写 `package.json` 的 `scripts.dev`，出现 diff 属正常。
- WPS 与 Word 行为不完全一致，关键接口先做特性检测和最小实机验证。

## 验证清单

每次提交前至少完成：

1. `npm run check` 通过。
2. `npm test` 通过（规则识别、命令层、Ribbon 控件与图标一致性）。
3. `npm run build` 通过。
   - 也可以直接运行 `npm run verify`。
4. WPS 实机加载，「公文助手」选项卡的 8 个分组和 3 个组启动器正常。
5. 涉及的操作在选区/全文两种场景下各测一次。
6. 撤销可用，无控制台报错。
7. 功能有增减时同步更新 `README.md`。
8. 涉及排版识别时，用本地 `samples/测试文件.docx` 做回归对比。

## 提交

- 提交信息用 `feat(wps): ...` 或 `fix(wps): ...`。
- 一个独立功能或修复一个 commit，完成后推送。
- 不提交 `node_modules/`、`dist/`、`wps-addon-build/`、`wps-addon-publish/`、`.cache/`、`samples/`。
