# 开发约定

唯一主线是 `wps-addon/`，下文路径和命令默认相对此目录。功能、安装、命令和项目结构见 [README](README.md#开发)。这里只维护开发约束与验证要求。

## 日常开发

- 用 `npm run debug` 调试，勿直接运行 `wpsjs debug`。保留正式版 `xkl-gw-wps` 和调试版 `xkl-gw-wps-dev` 的独立登记及 `gwdev_` 控件前缀。
- 查 API 先看 `node_modules/wps-jsapi-declare/` 下的 `lib.wps.d.ts`、`index.d.ts`、`addon.wps.d.ts`，再用 `.\scripts\wps-api-lookup.ps1 "PageSetup"`。关键行为以目标 WPS 实测为准。
- 新命令依次接入 `js/commands/`、`main.js`、`ribbon.xml`、`js/ribbon.js` 的 `ACTIONS`。移植用 JSAPI，不注入 VBA，不加样式快捷键，同格式选择沿用 WPS 原生入口。

## 文档与设置

- 写文档用 `GwApi.withUndo` 或 `withBulk` 及其异步版本。批量操作在 `finally` 恢复 `ScreenUpdating`，长任务用 `GwApi.runTask`。
- 破坏性操作先确认范围。表格转文本须说明整表转换的数量，有选区但读不到表格就停止，禁止扩大到全文。空格、标点、括号规范化在无选区时直接处理全文。
- 错误用 `GwApi.showError`，其他必要反馈用 `GwApi.notify`，不写 `StatusBar`。结果直接可见的成功操作不提示。
- 设置统一走 `GwSettings`。弹窗只 `patch` 本页字段，保留 `revision` 守卫，模板字段带 `activeTemplateId`。新增模板项同步修改 `js/settings.js` 的 `normalizeTemplate`、`applyTemplate`、`captureTemplate`。汇编、校对和单位配置独立于排版模板。
- 校对缓存须校验文档范围、段落指纹和设置。仅切换文档或重建范围时清空 `applied`。发送给 AI 前保留服务商、范围及发送量确认。

## 排版与写回

- 主机和汇编侧栏在 `rules.js` 前加载 `paragraph.js`、`orgprofile.js`、`recognizer.js`、`formatplan.js`。XML 和 COM 共用识别与格式计划。段落用运行期引用，插段后修正索引，不用 `w14:paraId` 作主键。
- 规则按顺序首个命中生效，缺字体先提示。迁移保留用户自定义值。`recognizer`、`context` 仅供内置规则，`partial` 只用于识别结果。单位词表统一由 `GwOrg` 解析。
- 文件标题首行大纲 1，一至四级标题为 2–5，其余为 10。兼容自动和手工编号。疑似旧版汇编稿先确认，禁止静默批改。
- 副标题、主送机关、序号式三级标题和段首式标题默认开启。主送机关不计入标题块。局部规则只改前缀字体，遇域或修订跳过。选区排版不启用附件和落款上下文。
- 附件悬挂缩进在 XML 中用 twips 写 `w:left`、`w:hanging`，COM 用磅值。补空行避开分页、分节、图片和域，重复排版应保持一致。
- XML 超过 20 MB 走 COM。保留写回前后段数、文本、结构和适用的格式抽样校验。写回与回滚沿用同一统计来源。写入失败须确认已恢复才能回退 COM，外层管理撤销时由外层整体回滚。

## 界面与图标

- Ribbon 设置入口用 `dialogBoxLauncher`，不用 `splitButton` 和 `keytip`。
- 主机投递任务，每个功能复用独立侧栏。侧栏管理状态和监听，在加载 `api.js` 前设置 `window.GW_TASKPANE = true`。创建失败回退非模态弹窗。
- 仅用 Lucide、Tabler 官方 SVG，保留原路径和描边。仓库外渲染 32×32 透明 RGBA PNG。`images/icons/` 蓝色 `#1F5FBF`，其子目录 `black/` 黑色 `#1F2329`，同名、同透明度。只提交 PNG，按 16px 复核。
- 主按钮和菜单用 `getImage="GetImage"`，同一菜单子项图标保持一致。同步 `IMAGE_MAP`、`ribbon.xml` 和 `tests/ribbon.test.js`。未映射返回空字符串。

## 提交前验证

运行 `npm run verify`（语法、测试、构建）。回归用例并入 `tests/` 对应模块，不留临时修复测试文件。按改动追加验证，区分模拟测试、历史数据与本次实测。

| 改动 | 追加验证 |
| --- | --- |
| WPS 交互 | 实机检查入口、弹窗或侧栏、选区和全文、撤销及控制台错误。 |
| 排版或 XML | 补 `tests/xml-regression.test.js`，对比 `../samples/测试文件.docx`。用 `node scripts/format-samples.js` 生成双轮排版样本，`npm run test:xml` 可跑内存回归。 |
| 性能 | 用 `node scripts/check-perf-results.js <记录.json>` 检查命令和断言。区分首次与预热、命令耗时 `ms` 与端到端耗时 `wall`。 |
| 安装器或发布 | 构建后跑 `npm run build:exe`，涉及 Linux 或发版再跑 `npm run build:linux`。解包核对加载项目录、安装脚本和 Linux 的 `installer/xmldom/`。Linux 试装卸载用临时 `WPS_JSADDONS_DIR`。 |
| 网页安装 | 按 Pages 子路径验证安装、切换、更新、卸载、权限拒绝、元数据缺失、移动端及下载降级。发布前实测信任提示和重启加载。 |

## 安装与发布

- 安装器按节点合并 `publish.xml`，只清理同名正式版，保留其他加载项、调试版和解析失败的原文件。不要用会覆盖登记的 `wpsjs build --exe`。
- Windows 和 Linux 共用网页入口，默认推荐网页离线安装。UOS、麒麟保持实验支持。桌面端按服务能力判断，移动端不探测或唤起 WPS。离线版本读 `addon/offline.json`，独立下载取实际 Release 附件。
- 切换安装模式先禁用旧模式。卸载按原参数逐条禁用同名生效登记。拒绝本地网络权限时不唤起协议。
- 按独立改动分开提交，遵循 Conventional Commits。功能变化同步 README。勿提交依赖、缓存、构建产物、`samples/` 或 `legacy/`。
- 发版核对 `package.json`、`package-lock.json`、`js/update.js`、CHANGELOG 及标签版本。推送 `main` 会部署 Pages，推送 `v*` 标签还会发布 Release，见 [工作流](.github/workflows/)。
