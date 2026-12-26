#!/bin/sh
# 小恐龙公文排版助手 WPS 专版 Linux 卸载脚本
set -e

NAME="__NAME__"
ROOT="${WPS_JSADDONS_DIR:-${XDG_DATA_HOME:-$HOME/.local/share}/Kingsoft/wps/jsaddons}"
XML="$ROOT/publish.xml"

if [ -f "$XML" ]; then
    cp "$XML" "$XML.bak-$(date +%Y%m%d%H%M%S)"
fi

if [ -f "$XML" ] && ! sh "$(dirname "$0")/installer/publish.sh" "$XML" uninstall "$NAME"; then
    echo "无法更新 $XML，已停止卸载并保留加载项目录。" >&2
    exit 1
fi

for dir in "$ROOT"/"${NAME}"_*; do
    [ -d "$dir" ] || continue
    rm -rf "$dir"
done
rm -rf "$ROOT"/.backup-"${NAME}"_* 2>/dev/null || true

echo "已卸载「小恐龙公文排版助手 WPS 专版」，请重启 WPS。"
