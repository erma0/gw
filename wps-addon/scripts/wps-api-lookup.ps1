param(
    [Parameter(Position = 0)]
    [string]$Keyword,
    [switch]$Refresh,
    [switch]$Open,
    [switch]$Addin,
    [switch]$All,
    [int]$Limit = 20
)

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$cacheDir = Join-Path $root '.cache'
$navPath = Join-Path $cacheDir 'wps-nav.html'
$navUrl = 'https://qn.cache.wpscdn.cn/encs/doc/office_v11/webhelplefth.htm'
$docRoot = 'https://qn.cache.wpscdn.cn/encs/doc/office_v11/'

if ($Refresh -or -not (Test-Path $navPath)) {
    New-Item -ItemType Directory -Force -Path $cacheDir | Out-Null
    Write-Host '正在下载 WPS 开发文档目录...'
    $content = (Invoke-WebRequest -Uri $navUrl -UseBasicParsing -TimeoutSec 60).Content
    [IO.File]::WriteAllText($navPath, $content, [Text.Encoding]::UTF8)
    Write-Host "已缓存到 $navPath"
}

$html = [IO.File]::ReadAllText($navPath)
$linkMatches = [regex]::Matches($html, '<a href="([^"]+)" target="content" title="([^"]+)">')
$links = foreach ($linkMatch in $linkMatches) {
    [pscustomobject]@{
        Title = $linkMatch.Groups[2].Value
        Url = $docRoot + $linkMatch.Groups[1].Value
    }
}

$scope = 'topics/WPS 加载项开发/文字 API 参考/'
if ($Addin) { $scope = 'topics/WPS 加载项开发/' }
if ($All) { $scope = '' }

if (-not $Keyword) {
    Write-Host '用法: .\wps-addon\scripts\wps-api-lookup.ps1 <关键词> [-Refresh] [-Open] [-Addin] [-All] [-Limit N]'
    Write-Host '默认只搜文字 API；-Addin 搜全部加载项文档；-All 搜全部文档。'
    Write-Host '示例: .\wps-addon\scripts\wps-api-lookup.ps1 "Document 对象成员"'
    Write-Host ''
    $links | Where-Object { $_.Url -like "*$scope*" } |
        Group-Object {
            $parts = ($_.Url -split '/topics/')[1] -split '/'
            if ($parts.Count -ge 2) { $parts[0] + '/' + $parts[1] } else { $parts[0] }
        } |
        Sort-Object Count -Descending |
        Select-Object Count, Name |
        Format-Table -AutoSize
    exit 0
}

$items = $links | Where-Object { $_.Title -match $Keyword -and $_.Url -like "*$scope*" }
if (-not $items) {
    Write-Host "没有匹配到: $Keyword"
    exit 1
}

$items | Select-Object -First $Limit | ForEach-Object {
    $encoded = [System.Uri]::EscapeUriString($_.Url)
    Write-Host $_.Title
    Write-Host "  $encoded"
}

if ($Open) {
    $first = [System.Uri]::EscapeUriString(($items | Select-Object -First 1).Url)
    Start-Process $first
}
