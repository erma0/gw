#!/bin/sh
# 小恐龙公文排版助手 WPS 专版 Linux 离线安装脚本（UOS / 麒麟实验支持）
# 只复制加载项目录并合并 publish.xml，不改动其他加载项。
set -e

NAME="__NAME__"
VERSION="__VERSION__"
FOLDER="${NAME}_${VERSION}"
ROOT="${WPS_JSADDONS_DIR:-${XDG_DATA_HOME:-$HOME/.local/share}/Kingsoft/wps/jsaddons}"
SRC="$(cd "$(dirname "$0")" && pwd)/${FOLDER}"

if [ ! -d "$SRC" ]; then
    echo "安装文件缺失：$SRC" >&2
    exit 1
fi

mkdir -p "$ROOT"
DEST="$ROOT/$FOLDER"
if [ -d "$DEST" ]; then
    BACKUP="$ROOT/.backup-${FOLDER}-$(date +%Y%m%d%H%M%S)"
    mv "$DEST" "$BACKUP"
else
    BACKUP=""
fi

XML="$ROOT/publish.xml"
if ! cp -R "$SRC" "$DEST" ||
    ! sh "$(dirname "$0")/installer/publish.sh" "$XML" install "$NAME" "$FOLDER" "$VERSION"; then
    rm -rf "$DEST"
    if [ -n "$BACKUP" ]; then mv "$BACKUP" "$DEST"; fi
    echo "安装失败，已保留原登记和加载项。请检查 $XML 和目录权限。" >&2
    exit 1
fi

# 清理同名旧版本目录（保留刚安装的版本）
for dir in "$ROOT"/"${NAME}"_*; do
    [ -d "$dir" ] || continue
    [ "$dir" = "$DEST" ] && continue
    rm -rf "$dir"
done

if [ -n "$BACKUP" ]; then rm -rf "$BACKUP"; fi

echo "安装完成：$DEST"
echo "请重启 WPS 文字，顶部会出现「公文助手」选项卡（Linux 为实验支持）。"
echo "如 WPS 首次加载提示是否信任，请选择信任/确定。"
