## 小恐龙公文排版助手 · WPS 专版 {{tag}}

在桌面版 WPS 文字中整理公文、汇编和校对。排版、清理与基础校对在本机完成。AI 校对可能发送全文段落，AI 对话或改写会发送提问或所选文字，发送前需确认服务商和范围。

### 更新内容

{{changelog}}

<!-- changelog-end -->

### 推荐网页离线安装

1. 在目标电脑上打开[网页安装页](https://erma0.github.io/gw/)，点「离线安装到 WPS」。
2. 允许浏览器连接本机并打开 WPS，核对加载项后点「信任并安装」。
3. 保存文档，完全退出并重启 WPS。首次加载点「确定」，在顶部找到「公文助手」。

网页离线版首次下载后从本机加载。希望跟随站点更新可选「在线安装」，每次启动需联网。Windows 10 / 11 正式支持，UOS / 麒麟可尝试同一网页入口，仍为实验支持，具体取决于 WPS 版本与本地部署服务。网页资源可能随站点更新，固定使用 {{tag}} 请选择下方对应附件。

### 本地安装包

| 文件 | 说明 |
| --- | --- |
| `xkl-gongwen-wps-{{tag}}.exe` | Windows，退出 WPS 后双击安装 |
| `xkl-gongwen-wps-{{tag}}.zip` | Windows，完整解压后双击 `install.bat` |
| `xkl-gongwen-wps-{{tag}}-linux.tar.gz` 或 `-linux.zip` | UOS / 麒麟实验包。请完整解压，保留 `installer/`，用 `sh install.sh` 安装，`sh uninstall.sh` 卸载。需要 Python 3 或 Node.js |
| `SHA256SUMS.txt` | 文件校验值 |

如网页无法连接 WPS，可将对应系统的安装包复制到目标电脑。先核对来源和校验值，退出 WPS 后以当前用户安装。Windows EXE 未签名。Linux 安装脚本遇到无法解析的登记文件时会停止并保留原文件。

### 相关链接

- [网页安装页](https://erma0.github.io/gw/)
- [更新日志](https://github.com/erma0/gw/blob/main/CHANGELOG.md)
- [使用说明](https://github.com/erma0/gw#readme)
- [问题反馈](https://github.com/erma0/gw/issues)

> 本项目基于小恐龙公文排版助手二次开发，非原项目官方发布；MIT 许可。
