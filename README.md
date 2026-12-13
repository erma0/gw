# 小恐龙公文排版助手 · WPS 专版

> 本项目是 [小恐龙公文排版助手](https://github.com/xkonglong/gw) 的二次开发版，用 WPS JSAPI 重写为 WPS 专版；非原项目官方发布。

[![CI](https://github.com/erma0/gw/actions/workflows/ci.yml/badge.svg)](https://github.com/erma0/gw/actions/workflows/ci.yml)

跑在 WPS 文字里的公文排版加载项。按《党政机关公文格式》（GB/T 9704—2012），把标题分级、字体字号、页边距、红头版记、页码、批量清理这些活儿，收进顶部一个「公文助手」选项卡。

原版是 Word/VSTO 加载项，本项目作为二次开发用 WPS 的 JSAPI 重写，操作习惯尽量保持一致，并补了规则化一键排版、批量清理、批量盖章等 WPS 专版功能。免费开源，不上传文档；检查更新只请求 GitHub Release 版本信息。

- 原项目：[xkonglong/gw](https://github.com/xkonglong/gw)（[官网](https://gw.xkonglong.com)）
- 本仓库：[erma0/gw](https://github.com/erma0/gw)
- 问题反馈：[Issues](https://github.com/erma0/gw/issues)
- 许可证：[MIT](LICENSE)

## 功能

### 排版

- **一键排版**：按当前规则逐段识别文件标题、一至四级标题和正文，统一字体字号、对齐、缩进、行距。有选区只排选区，没选区排全文并应用页面设置；自动编号保留，执行前检查字体，过程可取消。
- **多模板**：可自建多套排版模板（如公文、方案、总结），每套独立保存页面设置、字体和排版规则；一键排版、页面设置、字体设置和排版规则都作用于当前模板。新模板复制当前模板，再按需调整，可重命名或删除。
- **排版规则**：在独立弹窗里启停内置规则，调整字体、字号、对齐、缩进、段前段后、行距和大纲级别，也可以添加正则自定义规则。第一条命中的规则生效，没命中按正文处理。
- **公文页面**：一键套用 A4、上 37 mm、下 35 mm、左 28 mm、右 26 mm、页脚 24.7 mm、固定行距 28 磅；参数可在页面设置里改。
- **段落处理**：首行缩进 2 字符、段落顶格、居中、右对齐。格式刷和「选择」菜单直接嵌入 WPS 原生控件，行为和「开始」选项卡一致。
- **文字规范**：中英文之间加空格、去空格；中英文标点互转；`[]`、`【】`、`〔〕` 三种括号互转，只处理数字、年份和日期，不误伤引文。
- **创建样式**：生成公文标题、正文、一至四级标题等样式；样式被改坏或删除时自动校正、重建。

### 标题

- **公文标题**：二号小标宋、居中、清除编号。
- **公文正文**：三号仿宋、首行缩进 2 字符、清除编号。
- **分级标题**：一级（一、）、二级（（一））、三级（1.）、四级（（1））一键套用，支持自动编号和手工编号。
- **编号工具**：标题升级 / 降级、编号转文字、括号编号与圆圈编号互转（1–20）、编号修正。

### 文字

- **常用格式**：三号黑体、三号楷体、四号仿宋、着重号、隐藏文字。
- **字体替换**：仿宋 / 楷体与 GB2312 互转，方正 GBK 系列往返，方正小标宋与黑体互转，西文和数字改 Times New Roman；也可以在「指定字体替换」里选任意已安装字体。有选区只处理选区，没选区处理全文。

### 插入

- **插入文件**：插入 Word（可多选，文件之间自动分页）、插入 PDF（逐页转图）、插入 Excel（OLE 对象嵌入，失败时回退普通插入）。
- **公文部件**：单行 / 联合发文机关、间隔线、函线（上沿 / 下沿）、装订线、尾页无正文、版记（单行 / 双行）。
- **符号**：〔〕六角括号、□ 选择框、※，也可以打开 WPS 原生的「其他符号」对话框。
- **日期**：插入 `yyyy年M月d日` 格式的公文日期。
- **公章**：嵌入或链接公章图片，可设置大小、位置和偏移，支持每节页眉批量盖章。
- **页码**：居中、右侧、外侧页码，或删除已有页码。

### 选择与图片

- **选择所有图形**：一次选中文本框、图片和形状。
- **图片转浮动 / 转嵌入**：在浮动和随文排版之间转换。

### 清理

- **清理向导**：勾选多项一次执行，互斥或包含项会自动取消并置灰。
- **批量清理**：删除空格、段首空格、空行、分页符、分节符、表格空行、超链接、嵌入图片、浮动图形、页眉水印、页眉、页脚；合并断行、换行转段落、删除空白页（只清无内容的分页符和文末空段）、清除杂乱格式。
- **专项清理**：删表后空页、删幽灵字符（零宽字符、BOM、软连字符等）。
- **自定义替换**：一个弹窗里逐行填写「查找 / 替换为」，勾选 `*` 用 Word 通配符，替换文本用 `\1` 引用括号；点「执行替换」按当前规则处理选区或全文，也可一键恢复内置规则。

### 导出与保护

- **副本导出**：在文档目录生成 PDF、DOC 副本；图片副本输出到 `<文档名>_图片` 子目录，按页输出，可选 PNG / JPG 和清晰度，也能只导出当前页。
- **文档保护**：限制编辑、取消限制、设置 / 清除打开密码、设置 / 清除修改密码。

### 选项

- **常规设置**：朗读语音与语速、图片格式与清晰度、插入红头时是否附带文号、一键排版是否包含表格内段落、启动时是否检查更新。
- **朗读**：朗读所选文字或全文，再次点击停止。
- **选中当前页**：方便对整页做格式或清理。
- **检查更新**：读取 GitHub 最新 Release；发现新版本时提示并打开下载页。
- **帮助 / 反馈**：打开本说明和 GitHub Issues。

## 与原版的差异

| 项目 | WPS 专版说明 |
| --- | --- |
| VBA 脚本 | WPS JSAPI 没有 `VBProject`，不能运行 VBA。原脚本和指南保留在上游仓库。 |
| 样式快捷键 | 原版 Alt+Shift+Z / S 依赖 Word 的 `KeyBindings`，WPS 不支持。 |
| 简繁转换、正则超级替换 | 暂未提供。 |
| 公文部件 | 按原版版式重绘，红头宽度跟随文档版心。 |
| 图片副本 | 默认走 WPS 原生 PNG（约 96 DPI）；选 JPG 或更高清晰度时用本地 PDF.js 渲染。 |
| 界面入口 | 功能集中在顶部「公文助手」选项卡，不使用侧边栏或任务窗格。 |
| WPS 专版增强 | 规则化一键排版、批量清理向导、批量页眉盖章、朗读、GitHub 检查更新。 |

部分字体需要本机已安装，例如方正小标宋简体、仿宋_GB2312、方正 GBK 系列。一键排版发现缺字体会提示，不会静默替换。

## 安装

### 环境要求

- 运行：Windows 10 / 11 + WPS 文字，建议 12.1.0.16910 及以上
- 构建：Node.js 18+（只有构建和调试需要，普通安装可以跳过）

平台说明：

- 已验证：Windows 10 / 11 + WPS 文字。
- 未验证：Linux / macOS 版 WPS。构建和单测能在 Linux 跑（CI 用 Ubuntu），但界面、字体和导出没在 Linux 版 WPS 实测，所以不声明支持；调试入口也是 Windows 的 `debug.bat` / `wpsjs debug`。

### 安装包（推荐）

到仓库的 [Releases](https://github.com/erma0/gw/releases) 下载最新的 `wps-addon-vX.Y.Z.exe`，关闭 WPS，双击，确认安装，然后重启 WPS。

安装包主要做两件事：

- 把加载项复制到 `%APPDATA%\kingsoft\wps\jsaddons\xkl-gw-wps_x.y.z`
- 在 `%APPDATA%\kingsoft\wps\jsaddons\publish.xml` 里新增或更新 `xkl-gw-wps` 这一条

不会覆盖其他加载项的登记，不需要管理员权限。安装包没有代码签名，Windows SmartScreen 可能提示，选「更多信息 → 仍要运行」即可。Release 同时提供 `SHA256SUMS.txt`，可自行核对文件。

卸载时删除 `%APPDATA%\kingsoft\wps\jsaddons\xkl-gw-wps_x.y.z` 文件夹，再从 `publish.xml` 里删掉对应的 `<jsplugin>` 节点。

装完重启仍没有选项卡时，先确认 `publish.xml` 里有 `xkl-gw-wps` 这一条，再确认 WPS 版本；改完 `publish.xml` 要完全退出 WPS（包括后台进程）再打开。

### 检查更新

启动 WPS 后，插件会静默请求一次 GitHub 最新 Release，24 小时内最多检查一次。发现新版本会弹窗提示，确认后打开对应的 GitHub 下载页；点「取消」或关闭弹窗后，同一个版本不会在自动检查里反复提醒。

不想自动检查，可在「选项 → 常规设置」取消「启动时检查更新」；手动「选项 → 检查更新」仍然可用，不受 24 小时限制，已是最新或请求失败都会提示。

更新时下载新的 exe 直接安装即可，不需要先卸载旧版。检查更新只负责提示和打开下载页，不会静默下载或自动安装。

> 本项目加载项标识是 `xkl-gw-wps`，早期测试版用过 `xkl-gw-addon`；两者互不覆盖，可以同时安装，也可以分别卸载。卸载早期测试版时删除 `xkl-gw-addon_x.y.z` 文件夹和 `publish.xml` 里对应的节点即可。

### 离线包（备用）

下载 `wps-addon-vX.Y.Z.zip`，解压到任意目录，双击 `install.bat`。脚本会把 `xkl-gw-wps_x.y.z` 复制到 `%APPDATA%\kingsoft\wps\jsaddons` 并合并 `publish.xml`，和 exe 安装结果一致；不需要管理员权限。

也可以手动把 `xkl-gw-wps_x.y.z` 文件夹复制到 `%APPDATA%\kingsoft\wps\jsaddons`，再在 `publish.xml` 的 `<jsplugins>` 里补一条：

```xml
<jsplugin name="xkl-gw-wps" type="wps" url="xkl-gw-wps_<version>" version="<version>" enable="enable_dev" install="null" customDomain=""/>
```

> 还没有 Release 时，按下面的「从源码构建」自己打一个包。

### 在线安装（实验）

如果网络能访问 GitHub Pages，可以打开 [产品页与在线安装入口](https://erma0.github.io/gw/) 点安装。在线安装只写入加载项地址，WPS 从本站加载资源，首次打开时图标可能需要几秒；网络不稳定时建议使用 exe/zip。自定义安装页不可用时，可改用 [WPS 官方安装页](https://erma0.github.io/gw/publish.html)。

### 从源码构建

```powershell
cd wps-addon
npm install
npm run build
npm run build:exe
```

`npm run build` 产出 `dist/`，就是可加载的加载项目录；`npm run build:exe` 产出 `wps-addon-build\wps-addon-<version>.exe`，可以直接双击安装。需要和 exe 一致的离线包目录时：

```powershell
node scripts/build-exe.js --payload ..\offline
```

把 `offline` 目录压缩成 zip 即可，里面已经包含 `install.bat`、`install.ps1` 和 `xkl-gw-wps_<version>/`。

> WPS 个人版 12.1.0.16910 之后限制了旧的 `oem.ini` / `jsplugins.xml` 部署方式。本项目走的是 `publish.xml`，不受影响。

### 开发调试

```powershell
cd wps-addon
npm install
npm run debug
```

或者双击 `wps-addon\debug.bat`，两者等价。调试窗口保持打开，关闭窗口或按 Ctrl+C 结束。

手动起调试时先修正 PATH：

```powershell
$env:PATH = "C:\Windows\System32;$env:PATH"
npx wpsjs debug
```

## 使用

1. 打开 WPS 文字，顶部会出现「公文助手」选项卡。
2. 第一次用，先点「排版」组右下角的启动器设页面，点「文字」组右下角的启动器设字体。
3. 点「一键排版」。识别不准就去「标题」组右下角改排版规则，再排一次。
4. 红头文件用「插入 → 公文部件」；收尾清理用「清理 → 清理向导」；交付前用「导出与保护」生成副本。

「选项 → 帮助」打开的也是这份说明。

## 开发

在 `wps-addon/` 下执行：

| 命令 | 作用 |
| --- | --- |
| `npm run check` | 全量 JS 语法检查 |
| `npm test` | 单元与回归测试（170 项） |
| `npm run test:xml` | 只跑 XML 快路径回归 |
| `npm run build` | 构建到 `dist/` |
| `npm run build:exe` | 构建 Windows 自解压安装包 |
| `npm run verify` | 语法检查 + 测试 + 构建 |
| `npm run debug` | 启动 WPS 调试 |

新增功能一般在四处接：`js/commands/` 写命令并暴露 `GwXxx`，`main.js` 加载模块，`ribbon.xml` 加按钮，`js/ribbon.js` 的 `ACTIONS` 注册同名 id。详细约定、图标规格、验证清单见 [AGENTS.md](AGENTS.md)。

测试覆盖规则识别、命令层逻辑、Ribbon 控件注册和图标映射，不依赖 WPS 客户端；实机交互仍需人工确认。

推送到 `main` 或提 PR 时，GitHub Actions 跑 `check`、`test`、`build` 和 `build:exe`；推 `v*` 标签会重新验证，并把 `wps-addon-vX.Y.Z.exe`、`.zip` 发到 Release。Ubuntu 上的 `build:exe` 只是交叉打包验证，不代表 Linux 运行支持。

## 项目结构

```text
gw/
├─ wps-addon/    加载项源码（WPS JSAPI + Vite + wpsjs）
├─ scripts/      WPS API 文档查询脚本
├─ .github/      CI 与 Release 工作流
├─ AGENTS.md     开发约定、代码结构、已知限制
└─ LICENSE       MIT
```

本地回归样本放在 `samples/`，已被 `.gitignore` 忽略，不随仓库提交。

## 许可与致谢

本项目基于小恐龙工作室开源的同名 VSTO 版二次开发；原版版权声明保留在 [LICENSE](LICENSE)，本项目按 MIT 发布。

第三方组件：

- PDF 渲染使用 [PDF.js](https://github.com/mozilla/pdf.js)（Apache-2.0），许可证声明保留在 `wps-addon/js/vendor/pdfjs/` 的源文件中。
- 功能区图标基于 [Lucide](https://lucide.dev)（ISC）和 [Tabler Icons](https://tabler.io/icons)（MIT）导出为 PNG。
