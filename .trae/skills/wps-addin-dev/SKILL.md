---
name: wps-addin-dev
description: 维护本仓库的 WPS JS 加载项。用于 WPS 加载项功能开发、Ribbon、任务窗格、设置、调试和发布时；不要用于旧 VSTO 工程。
---

# WPS 加载项开发规范

## 范围

- `wps-addon/` 是主线，使用 WPS JSAPI + wpsjs。
- `src/` 是旧 VSTO 版本，只读参考，不在这里加新功能。
- `VBA Script/` 暂缓迁移。
- 功能计划见 `docs/wps-addon-refactor-plan.md`。

## 产品参考

不坑盒子是可参考的公开产品，但只借鉴功能设计和交互，不复制代码、图片、文案或资源。

- 官网 https://www.bukenghezi.com/
- 功能列表 https://www.bukenghezi.com/%E5%85%A5%E9%97%A8/4.%E5%8A%9F%E8%83%BD%E5%88%97%E8%A1%A8.html
- 自动排版说明 https://www.bukenghezi.com/Word%E4%B8%AD/2.%E5%86%85%E5%AE%B9%E6%8E%92%E7%89%88.html

重点参考它的规则化自动排版：每条规则 = 正则匹配 + 字体/段落格式，内置规则同时绑定手动排版按钮；不要重新写死一套识别逻辑。

## 官方资料

优先读官方入口，不要整份复制进仓库。

- 加载项概述 https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/addin-overview
- 开发说明 https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/wps-addin-development-instructions
- 自定义功能区 https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/customize-ribbon/overview
- 任务窗格 https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/TaskPane/task-pane-overview
- Web 对话框 https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/Application/member/ShowDialog
- 事件 https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/event/event-overview
- PluginStorage https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/PluginStorage/obj
- 性能 https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/wps-addin-performance

查找 API 时先搜本地类型声明：

- `wps-addon/node_modules/wps-jsapi-declare/lib.wps.d.ts`（Word 对象模型）
- `wps-addon/node_modules/wps-jsapi-declare/index.d.ts`（加载项能力、FileSystem、TaskPane 等）
- `wps-addon/node_modules/wps-jsapi-declare/addon.wps.d.ts`（ApiEvent 事件）

需要查官方语义或方法页时用目录查询脚本：

```powershell
.\scripts\wps-api-lookup.ps1 "PageSetup"
.\scripts\wps-api-lookup.ps1 "Document 对象成员" -Open
```

索引见 `docs/wps-api-index.md`。目录缓存到 `.cache/`，不要提交。

## 环境与命令

在 `wps-addon/` 下执行。

```powershell
npm install
npm run build
npm test
```

调试前必须修正 PATH，否则 wpsjs 调用的 `REG QUERY` 会命中 Python Impacket 的 `reg.py`：

```powershell
$env:PATH = "C:\Windows\System32;$env:PATH"
wpsjs debug
```

其他命令：

```powershell
wpsjs build
wpsjs publish
```

WPS 个人版 12.1.0.16910 之后限制旧的 oem.ini/jsplugins.xml 部署，发布走 `wpsjs publish`。

## 代码结构

| 路径 | 作用 |
|---|---|
| `main.js` | 按顺序加载 settings、api、commands、ribbon |
| `ribbon.xml` | 功能区声明，回调统一走 `OnAction` |
| `js/ribbon.js` | 按钮分发、图片映射 |
| `js/api.js` | Application/Document/Selection、Undo、字体、路径、错误提示 |
| `js/settings.js` | 唯一设置入口，localStorage |
| `js/rules.js` | 规则化自动排版，默认规则和规则编辑 |
| `js/commands/*.js` | 功能模块，暴露 `GwXxx` 对象 |
| `ui/rules.*` | 排版规则编辑页 |
| `ui/settings.*` | 页面/字体设置 |
| `ui/font-change.*` | 字体替换 |

新增功能按以下顺序接入：

1. 在 `js/commands/` 实现命令并暴露 `GwXxx`。
2. 在 `main.js` 加载该模块。
3. 在 `ribbon.xml` 对应分组加按钮或菜单项，`js/ribbon.js` 的 `ACTIONS` 注册同名 id。
4. 跑 `node --check` 和 `npm run build`，再到 WPS 实机验证。

## 实现约定

- 所有文档修改包在 `GwApi.withUndo(name, fn)` 里。
- 破坏性操作先 `confirm`，未选中时明确提示将执行全文。
- 设置统一走 `GwSettings.get()` / `GwSettings.save()`，不要新增零散 localStorage key。
- 错误统一用 `GwApi.showError(err, title)`，不要静默失败。
- 大量操作前设置 `Application.ScreenUpdating = false`，`finally` 恢复。
- 功能入口统一放顶部 Ribbon，按「组 + 菜单」组织，不新增任务窗格；UI 文案短。
- 控件图标统一用 `images/icons/*.png`（32px 单色蓝），每个可见控件都写 `getImage="GetImage"`，未映射时返回空字符串而不是占位图。
- 组右下角用 `<dialogBoxLauncher>` 放设置类入口（排版规则、字体设置、页面设置），不要做成侧边栏。
- 长列表（如符号库）放独立弹窗，Ribbon 只留入口，避免菜单过长。
- 旧 C# 逻辑按功能翻译，保持行为一致，除非计划文档明确要改进。
- 自动排版走规则驱动：规则包含 pattern、matchType、font、paragraph 和 builtin 标记；前 6 条内置规则同时绑定手动按钮。
- 执行规则排版前检查字体是否存在，缺失时提示，不静默替换。
- 标题同时兼容两种模式：自动编号（多级列表）和手工序号（标题修正/提级/降级后套规则）。

## API 查找与兼容

- 先查本地 `wps-jsapi-declare` 类型声明，再查官方文档交叉验证。
- 可选 API 先做特性检测，例如 `Selection.SelectSimilarFormatting`；不存在时退化为查找下一个同格式文本。
- 不要假设 WPS 与 Word 完全一致；拿不准的接口先写最小实机验证。
- 复杂格式替换优先用 `Find.Execute`，避免直接重写 `Range.Text` 丢失行内格式。

## 已知缺口

- `VBProject` 不可用，原 VBA 注入不能直接迁移；脚本体系暂缓。
- 没有 `SelectSimilarFormatting` 多区域选择。
- 图片副本需要 PDF/EMF 渲染，不能直接用 System.Drawing。
- 朗读需要 Web Speech API，中文语音依赖系统。
- `wpsjs debug` 会改写 `package.json` 的 `scripts.dev`，出现 diff 属正常。

## 验证清单

每次提交前至少完成：

1. `node --check` 所有改动 JS。
2. `npm test` 通过（规则分类、Ribbon 控件与图标一致性）。
3. `npm run build` 通过。
4. WPS 实机加载，「公文助手」选项卡各分组和菜单正常。
5. 涉及的操作在选区/全文两种场景下各测一次。
6. 撤销可用，无控制台报错。
7. 更新 `docs/wps-addon-refactor-plan.md` 的状态。

## 提交

- 提交信息用 `feat(wps-addon): ...` 或 `fix(wps-addon): ...`。
- 一个独立功能或修复一个 commit，完成后推送。
- 不提交 `node_modules/`、`dist/`、`wps-addon-build/`、`wps-addon-publish/`。
