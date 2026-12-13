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
Write-Host "小恐龙公文排版助手 WPS 专版 $version" -ForegroundColor Cyan
Write-Host ''

try {
    if (-not (Test-Path -LiteralPath $src)) {
        throw "安装文件缺失：$src"
    }

    New-Item -ItemType Directory -Force -Path $root | Out-Null

    $dest = Join-Path $root $folder
    $backupDir = $null
    if (Test-Path -LiteralPath $dest) {
        # 先挪走旧版本，安装或登记失败时再还原，避免留下半装状态
        $backupDir = Join-Path $root ('.backup-' + $folder + '-' + (Get-Date -Format 'yyyyMMddHHmmss'))
        Move-Item -LiteralPath $dest -Destination $backupDir -Force
    }

    $xmlPath = Join-Path $root 'publish.xml'
    $xmlBackup = $null
    if (Test-Path -LiteralPath $xmlPath) {
        $xmlBackup = Join-Path $root ('publish.xml.rollback-' + (Get-Date -Format 'yyyyMMddHHmmss'))
        Copy-Item -LiteralPath $xmlPath -Destination $xmlBackup -Force
    }
    $installed = $false

    try {
        Copy-Item -LiteralPath $src -Destination $dest -Recurse -Force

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
        $installed = $true

        # 升级后清掉同名旧版本目录，避免 jsaddons 里越堆越多；被 WPS 占用时忽略，下次安装再清
        Get-ChildItem -LiteralPath $root -Directory -Filter ($name + '_*') -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -ne $folder } |
            ForEach-Object {
                try {
                    Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction Stop
                }
                catch { }
            }
    }
    catch {
        $failure = $_
        # 回滚失败时保留备份目录/文件，方便手动恢复，不能顺手删掉
        try {
            if (Test-Path -LiteralPath $dest) {
                Remove-Item -LiteralPath $dest -Recurse -Force
            }
            if ($backupDir -and (Test-Path -LiteralPath $backupDir)) {
                Move-Item -LiteralPath $backupDir -Destination $dest -Force
            }
            if ($xmlBackup -and (Test-Path -LiteralPath $xmlBackup)) {
                Copy-Item -LiteralPath $xmlBackup -Destination $xmlPath -Force
                Remove-Item -LiteralPath $xmlBackup -Force
            }
        }
        catch { }
        throw $failure
    }
    finally {
        if ($installed) {
            if ($backupDir -and (Test-Path -LiteralPath $backupDir)) {
                Remove-Item -LiteralPath $backupDir -Recurse -Force
            }
            if ($xmlBackup -and (Test-Path -LiteralPath $xmlBackup)) {
                Remove-Item -LiteralPath $xmlBackup -Force
            }
        }
    }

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
