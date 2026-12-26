#!/bin/sh
# 安装和卸载共用。只有完整解析并写出新文件后，才在同一目录替换登记。
set -e
XML="$1"
MODE="$2"
NAME="$3"
FOLDER="${4:-}"
VERSION="${5:-}"
if [ -e "$XML" ] && [ ! -f "$XML" ]; then exit 1; fi
case "$MODE" in
    install) [ -n "$NAME" ] && [ -n "$FOLDER" ] && [ -n "$VERSION" ] || exit 1 ;;
    uninstall) [ -n "$NAME" ] || exit 1 ;;
    *) exit 1 ;;
esac
TMP="$(mktemp "$XML.tmp.XXXXXX")"
trap 'rm -f "$TMP"' EXIT
if command -v python3 >/dev/null 2>&1 && python3 -c 'import xml.etree.ElementTree' >/dev/null 2>&1; then
    python3 - "$XML" "$MODE" "$NAME" "$FOLDER" "$VERSION" > "$TMP" <<'PY'
import os, sys, xml.etree.ElementTree as ET
path, mode, name, folder, version = sys.argv[1:]
root = ET.parse(path).getroot() if os.path.exists(path) else ET.Element('jsplugins')
if root.tag != 'jsplugins':
    sys.exit('无法识别 publish.xml 根节点')
for node in list(root):
    if node.tag in ('jsplugin', 'jspluginonline') and node.get('name') == name:
        root.remove(node)
if mode == 'install':
    ET.SubElement(root, 'jsplugin', name=name, type='wps', url=folder, version=version,
                  enable='enable_dev', install='null', customDomain='')
ET.ElementTree(root).write(sys.stdout.buffer, encoding='utf-8', xml_declaration=True)
PY
elif command -v node >/dev/null 2>&1; then
    LIB="$(cd "$(dirname "$0")" && pwd)/xmldom"
    node - "$XML" "$MODE" "$NAME" "$FOLDER" "$VERSION" "$LIB" > "$TMP" <<'JS'
const fs = require('node:fs')
const [path, mode, name, folder, version, lib] = process.argv.slice(2)
const { DOMParser, XMLSerializer } = require(lib)
const text = fs.existsSync(path) ? fs.readFileSync(path, 'utf8') : '<jsplugins/>'
const doc = new DOMParser({ onError(level, message) { throw new Error(message) } })
    .parseFromString(text, 'application/xml')
const root = doc.documentElement
if (root.tagName !== 'jsplugins' || root.namespaceURI) throw new Error('无法识别 publish.xml 根节点')
for (const node of Array.from(root.childNodes)) {
    if (['jsplugin', 'jspluginonline'].includes(node.nodeName) && node.getAttribute('name') === name) {
        root.removeChild(node)
    }
}
if (mode === 'install') {
    const entry = doc.createElement('jsplugin')
    const attrs = { name, type: 'wps', url: folder, version, enable: 'enable_dev', install: 'null', customDomain: '' }
    for (const key of Object.keys(attrs)) entry.setAttribute(key, attrs[key])
    root.appendChild(entry)
}
process.stdout.write(new XMLSerializer().serializeToString(doc))
JS
else
    echo "需要 Python 3 或 Node.js 才能更新 WPS 加载项登记。" >&2
    exit 1
fi
[ -s "$TMP" ] || exit 1
mv -f "$TMP" "$XML"
