param(
    [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$name = '__NAME__'
$version = '__VERSION__'
$folder = $name + '_' + $version
$root = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
$src = Join-Path $PSScriptRoot $folder

function Finish([int]$code) {
    if (-not $Quiet) {
        Write-Host ''
        Read-Host '按回车退出'
    }
    exit $code
}

Write-Host ''
Write-Host "公文助手 WPS 版 $version" -ForegroundColor Cyan
Write-Host ''

try {
    if (-not (Test-Path -LiteralPath $src)) {
        throw "安装文件缺失：$src"
    }

    New-Item -ItemType Directory -Force -Path $root | Out-Null

    $dest = Join-Path $root $folder
    if (Test-Path -LiteralPath $dest) {
        Remove-Item -LiteralPath $dest -Recurse -Force
    }
    Copy-Item -LiteralPath $src -Destination $dest -Recurse -Force

    $xmlPath = Join-Path $root 'publish.xml'
    $doc = $null
    if (Test-Path -LiteralPath $xmlPath) {
        try {
            [xml]$doc = Get-Content -LiteralPath $xmlPath -Raw -Encoding UTF8
        }
        catch {
            $doc = $null
        }
    }

    if ($null -eq $doc -or $doc.DocumentElement.LocalName -ne 'jsplugins') {
        if (Test-Path -LiteralPath $xmlPath) {
            $backup = $xmlPath + '.bak-' + (Get-Date -Format 'yyyyMMddHHmmss')
            Copy-Item -LiteralPath $xmlPath -Destination $backup -Force
            Write-Host "现有 publish.xml 无法识别，已备份到 $backup" -ForegroundColor Yellow
        }
        $doc = New-Object System.Xml.XmlDocument
        $rootNode = $doc.CreateElement('jsplugins')
        $doc.AppendChild($rootNode) | Out-Null
    }

    $node = $doc.SelectSingleNode("//*[local-name()='jsplugin' and @name='$name']")
    if ($null -eq $node) {
        $node = $doc.CreateElement('jsplugin')
        $doc.DocumentElement.AppendChild($node) | Out-Null
    }

    # 清掉同名的在线调试登记，避免和本地安装版本打架
    $debugNodes = $doc.SelectNodes("//*[local-name()='jspluginonline' and @name='$name']")
    foreach ($debugNode in $debugNodes) {
        $debugNode.ParentNode.RemoveChild($debugNode) | Out-Null
    }

    $node.SetAttribute('name', $name)
    $node.SetAttribute('type', 'wps')
    $node.SetAttribute('url', $folder)
    $node.SetAttribute('version', $version)
    $node.SetAttribute('enable', 'enable_dev')
    $node.SetAttribute('install', 'null')
    $node.SetAttribute('customDomain', '')
    $doc.Save($xmlPath)

    Write-Host '安装完成。' -ForegroundColor Green
    Write-Host "加载项目录：$dest"
    Write-Host '请重启 WPS 文字，顶部会出现「公文助手」选项卡。'
    Finish 0
}
catch {
    Write-Host ''
    Write-Host "安装失败：$($_.Exception.Message)" -ForegroundColor Red
    Write-Host '请关闭 WPS 后重试。'
    Finish 1
}
