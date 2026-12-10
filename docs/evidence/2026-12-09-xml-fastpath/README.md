# 2026-12-09 XML 快路径真实 WPS 证据

这些文件是在真实 WPS COM 实例上，用 `Content.WordOpenXML` 取包、`Content.InsertXML` 写回后保留的原始证据，不是本地 fixture。

| 文件 | 说明 |
|---|---|
| `图片回归测试-wordopenxml.xml` | 图片样本原始 WordOpenXML |
| `图片回归测试-serialized.xml` | 经 xmldom 序列化后的 XML |
| `图片回归测试-fastpath.xml` | `docxml.applyParagraph` 改字体/居中后的写入 XML |
| `图片回归测试-改格式.xml` / `图片回归测试-改格式-输出.xml` | 改格式前后的对比 XML |
| `comment-openxml.xml` / `comment-openxml-fastpath.xml` | 批注写回前后 |
| `field-openxml.xml` / `field-openxml-fastpath.xml` | PAGE 域写回前后 |
| `revision-openxml.xml` / `revision-openxml-fastpath.xml` | 修订写回前后 |

结论摘要：图片 `InlineShapes 1→1`、尺寸不变；批注 `1→1`、锚点一致；PAGE 域 `1→1`、域结果一致；修订在跟踪关闭时 `1→1`，跟踪开启且选择保留时 `1→2`、文本不变。对应矩阵见 `docs/xml-fastpath-regression-matrix.md`。
