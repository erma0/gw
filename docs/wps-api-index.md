# WPS 加载项 API 索引

## 为什么要做索引

WPS 旧版开发文档的左侧目录有 4.3 万个链接，其中加载项相关约 9,800 个、文字 API 约 3,400 个。整份复制进仓库既大又容易过期，所以这里只保留：

- 官方文档入口
- 常用对象成员页
- 本地类型声明路径
- 一个目录查询脚本

需要具体属性/方法时，按索引找到对象成员页，再单独读取。

## 快速查询

```powershell
# 默认只搜“文字 API 参考”，最适合本项目
.\scripts\wps-api-lookup.ps1 "PageSetup"

# 首次会下载约 18MB 的目录到 .cache，之后直接用缓存
.\scripts\wps-api-lookup.ps1 "PageSetup" -Refresh

# 直接打开第一条结果
.\scripts\wps-api-lookup.ps1 "Document 对象成员" -Open

# 搜全部加载项文档（含表格、演示、通用 API）
.\scripts\wps-api-lookup.ps1 "FileSystem" -Addin

# 搜全部文档（含 Java/C++/浏览器集成）
.\scripts\wps-api-lookup.ps1 "ExportAsFixedFormat" -All
```

脚本依赖 PowerShell 7。

## 本地类型声明

安装依赖后，以下文件是最快的 API 查找入口：

| 文件 | 内容 |
|---|---|
| `wps-addon/node_modules/wps-jsapi-declare/lib.wps.d.ts` | Word 对象模型 |
| `wps-addon/node_modules/wps-jsapi-declare/lib.kso.d.ts` | 通用 Office 对象 |
| `wps-addon/node_modules/wps-jsapi-declare/index.d.ts` | 加载项能力、FileSystem、TaskPane、PluginStorage |
| `wps-addon/node_modules/wps-jsapi-declare/addon.wps.d.ts` | ApiEvent 事件 |

查找示例：

```powershell
rg "interface PageSetup" wps-addon/node_modules/wps-jsapi-declare/lib.wps.d.ts
rg "ExportAsFixedFormat" wps-addon/node_modules/wps-jsapi-declare/lib.wps.d.ts
```

## 官方入口

- [加载项概述](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/addin-overview)
- [开发说明与发布](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/wps-addin-development-instructions)
- [自定义功能区](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/customize-ribbon/overview)
- [任务窗格](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/TaskPane/task-pane-overview)
- [Web 对话框](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/Application/member/ShowDialog)
- [事件](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/event/event-overview)
- [PluginStorage](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/PluginStorage/obj)
- [加载项性能](https://open.wps.cn/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/wps-addin-performance)

旧版完整目录：

- [旧版文档入口](https://open.wps.cn/previous/docs/client/wpsLoad)
- [旧版目录树](https://qn.cache.wpscdn.cn/encs/doc/office_v11/webhelplefth.htm)

## 通用加载项 API

| 对象 | 用途 | 页面 |
|---|---|---|
| wps 对象 | 全局入口 | [wps 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E5%8A%A0%E8%BD%BD%E9%A1%B9%20API%20%E5%8F%82%E8%80%83/Office%20%E5%85%A8%E5%B1%80%E5%AF%B9%E8%B1%A1/wps%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| ApiEvent | 文档/窗口事件 | [ApiEvent 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E5%8A%A0%E8%BD%BD%E9%A1%B9%20API%20%E5%8F%82%E8%80%83/%E4%BA%8B%E4%BB%B6/ApiEvent%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| FileSystem | 本地文件读写 | [FileSystem 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E5%8A%A0%E8%BD%BD%E9%A1%B9%20API%20%E5%8F%82%E8%80%83/%E6%96%87%E4%BB%B6%E7%B3%BB%E7%BB%9F/FileSystem%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| PluginStorage | 多页面共享临时数据 | [PluginStorage 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E5%8A%A0%E8%BD%BD%E9%A1%B9%20API%20%E5%8F%82%E8%80%83/%E5%8A%A0%E8%BD%BD%E9%A1%B9%E6%95%B0%E6%8D%AE/PluginStorage%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| TaskPane | 任务窗格 | [TaskPane 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E5%8A%A0%E8%BD%BD%E9%A1%B9%20API%20%E5%8F%82%E8%80%83/%E4%BB%BB%E5%8A%A1%E7%AA%97%E6%A0%BC/Taskpane%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| RibbonUI | 刷新功能区 | [RibbonUI 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E5%8A%A0%E8%BD%BD%E9%A1%B9%20API%20%E5%8F%82%E8%80%83/%E8%87%AA%E5%AE%9A%E4%B9%89%E5%8A%9F%E8%83%BD%E5%8C%BA/RibbonUI%20%E5%AF%B9%E8%B1%A1.htm) |

## Word API 常用对象

| 对象 | 用途 | 页面 |
|---|---|---|
| Application | 全局入口、Selection、Dialogs、UndoRecord | [Application 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Application/Application%20%E5%AF%B9%E8%B1%A1.htm) |
| Document | 文档、节、表格、导出 | [Document 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Document/Document%20%E5%AF%B9%E8%B1%A1.htm) |
| Documents | 文档集合 | [Documents 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Documents/Documents%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Range | 文本范围、查找替换 | [Range 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Range/Range%20%E5%AF%B9%E8%B1%A1.htm) |
| Paragraph | 段落格式、大纲级别 | [Paragraph 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Paragraph/Paragraph%20%E5%AF%B9%E8%B1%A1.htm) |
| Paragraphs | 段落集合 | [Paragraphs 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Paragraphs/Paragraphs%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Font | 字体、字号、着重号、隐藏 | [Font 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Font/Font%20%E5%AF%B9%E8%B1%A1.htm) |
| PageSetup | 页边距、纸张、网格 | [PageSetup 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/PageSetup/PageSetup%20%E5%AF%B9%E8%B1%A1.htm) |
| Section | 分节、页眉页脚 | [Section 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Section/Section%20%E5%AF%B9%E8%B1%A1.htm) |
| Sections | 节集合 | [Sections 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Sections/Sections%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| HeadersFooters | 页眉页脚集合 | [HeadersFooters 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/HeadersFooters/HeadersFooters%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Shapes | 悬浮图形、图片、线条 | [Shapes 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Shapes/Shapes%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| InlineShapes | 嵌入式图片 | [InlineShapes 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/InlineShapes/InlineShapes%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Fields | 域集合 | [Fields 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Fields/Fields%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Field | 单个域 | [Field 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Field/Field%20%E5%AF%B9%E8%B1%A1.htm) |
| Table | 表格、版记 | [Table 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Table/Table%20%E5%AF%B9%E8%B1%A1.htm) |
| Tables | 表格集合 | [Tables 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Tables/Tables%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Style | 样式 | [Style 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Style/Style%20%E5%AF%B9%E8%B1%A1.htm) |
| Styles | 样式集合 | [Styles 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Styles/Styles%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Window | 窗口、窗格 | [Window 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Window/Window%20%E5%AF%B9%E8%B1%A1.htm) |
| View | 视图、隐藏文字 | [View 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/View/View%20%E5%AF%B9%E8%B1%A1.htm) |
| Options | 全局选项 | [Options 对象](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Options/Options%20%E5%AF%B9%E8%B1%A1.htm) |
| Bookmarks | 书签 | [Bookmarks 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Bookmarks/Bookmarks%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Hyperlinks | 超链接 | [Hyperlinks 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Hyperlinks/Hyperlinks%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Templates | 模板 | [Templates 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Templates/Templates%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Words | 词集合 | [Words 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Words/Words%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |
| Sentences | 句集合 | [Sentences 对象成员](https://qn.cache.wpscdn.cn/encs/doc/office_v11/topics/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Sentences/Sentences%20%E5%AF%B9%E8%B1%A1%E6%88%90%E5%91%98.htm) |

## 查 API 的流程

1. 先在本地类型声明里搜接口和成员，确认拼写和参数。
2. 语义不清楚时，用 `scripts/wps-api-lookup.ps1` 搜目录，打开对象成员页。
3. 需要具体方法示例时，再打开方法页。
4. WPS 与 Word 行为可能不同，关键功能写最小实机验证。
5. 找不到独立页面时，查父对象成员页或直接用类型声明；Find、Replacement、ListFormat、UndoRecord 就属于这种情况。

## 注意

- 旧版文档可能落后于 WPS 版本，类型声明和实机行为优先。
- Excel、PPT 文档也在同一目录中，本项目只使用文字 API。
- 旧版目录树约 18MB，脚本只缓存到 `.cache/`，不提交仓库。
