# =============================================================================
# WPS 办公工具插件 —— 打包与发布脚本
#
# 用法：
#   .\build\publish.ps1                 # 仅打包到 dist\
#   .\build\publish.ps1 -DeployRoot D:\wps-tool  # 打包并复制到内网服务器目录
#
# 说明：
#   WPS 个人版自 12.1.0.16910 起限制 oem.ini 加载方式，
#   正式分发需用 wpsjs publish 生成 jsplugins.xml，此脚本负责准备静态资源。
# =============================================================================

[CmdletBinding()]
param(
    [string]$DeployRoot = '',
    [switch]$SkipTests
)

$ErrorActionPreference = 'Stop'
Set-Location (Join-Path $PSScriptRoot '..')

$projectRoot = (Get-Location).Path
$distDir = Join-Path $projectRoot 'dist'
$stageDir = Join-Path $distDir 'wps-office-tool'

Write-Host '=============================================='
Write-Host ' WPS 办公工具插件 —— 打包'
Write-Host '=============================================='

# ---------------------------------------------------------------------------
# 1. 运行单元测试
# ---------------------------------------------------------------------------
if (-not $SkipTests) {
    Write-Host ''
    Write-Host '[1/4] 运行单元测试...'
    $testDir = Join-Path $projectRoot 'test'
    if ((Get-Command node -ErrorAction SilentlyContinue) -and (Test-Path $testDir)) {
        $tests = @(
            @{ File = 'api.test.js';     Name = 'API 层单元测试' },
            @{ File = 'idcard.test.js';  Name = '身份证单元测试' },
            @{ File = 'lookup.test.js';  Name = '查找逻辑单元测试' },
            @{ File = 'formula.test.js'; Name = '公式行号映射测试' },
            @{ File = 'perf.test.js';    Name = '性能测试' }
        )
        foreach ($t in $tests) {
            $tf = Join-Path $testDir $t.File
            if (-not (Test-Path $tf)) { continue }
            node $tf
            if ($LASTEXITCODE -ne 0) { throw "$($t.Name)未通过，打包中止" }
        }
    }
    elseif (-not (Get-Command node -ErrorAction SilentlyContinue)) {
        Write-Warning '未检测到 node，跳过测试'
    }
    else {
        Write-Host '      未发现 test 目录，跳过单元测试'
    }
}
else {
    Write-Host '[1/4] 已跳过测试'
}

# ---------------------------------------------------------------------------
# 2. 语法检查
# ---------------------------------------------------------------------------
Write-Host ''
Write-Host '[2/4] 语法检查...'
if (Get-Command node -ErrorAction SilentlyContinue) {
    $jsFiles = Get-ChildItem -Path $projectRoot -Recurse -Filter '*.js' |
        Where-Object { $_.FullName -notlike '*\dist\*' -and $_.FullName -notlike '*\node_modules\*' }
    foreach ($f in $jsFiles) {
        node --check $f.FullName
        if ($LASTEXITCODE -ne 0) { throw "语法错误：$($f.FullName)" }
    }
    Write-Host "      $($jsFiles.Count) 个文件通过"
}
else {
    Write-Warning '未检测到 node，跳过语法检查'
}

# ---------------------------------------------------------------------------
# 3. 收集文件
# ---------------------------------------------------------------------------
Write-Host ''
Write-Host '[3/4] 收集文件...'

if (Test-Path $stageDir) {
    Remove-Item $stageDir -Recurse -Force
}
New-Item -ItemType Directory -Path $stageDir | Out-Null

$items = @(
    @{ Path = 'ribbon.xml';     Dest = 'ribbon.xml' },
    @{ Path = 'index.html';     Dest = 'index.html' },
    @{ Path = 'main.js';        Dest = 'main.js' }
)

foreach ($item in $items) {
    $src = Join-Path $projectRoot $item.Path
    if (Test-Path $src) {
        Copy-Item $src (Join-Path $stageDir $item.Dest) -Force
    }
    else {
        Write-Warning "缺少文件，跳过：$($item.Path)"
    }
}

# 目录型资源
foreach ($dir in @('js', 'css', 'icon')) {
    $src = Join-Path $projectRoot $dir
    if (Test-Path $src) {
        Copy-Item $src (Join-Path $stageDir $dir) -Recurse -Force
    }
}

# 清理临时文件
Get-ChildItem $stageDir -Recurse -Include '*.log', '*.tmp' -ErrorAction SilentlyContinue |
    Remove-Item -Force -ErrorAction SilentlyContinue

$fileCount = (Get-ChildItem $stageDir -Recurse -File).Count
Write-Host "      已收集 $fileCount 个文件到 dist\wps-office-tool"

# ---------------------------------------------------------------------------
# 4. 打包与部署
# ---------------------------------------------------------------------------
Write-Host ''
Write-Host '[4/4] 打包...'

$zipPath = Join-Path $distDir 'wps-office-tool.zip'
if (Test-Path $zipPath) { Remove-Item $zipPath -Force }
Compress-Archive -Path (Join-Path $stageDir '*') -DestinationPath $zipPath -Force
Write-Host "      压缩包：$zipPath"

if ($DeployRoot -ne '') {
    Write-Host ''
    Write-Host "      正在部署到：$DeployRoot"
    if (-not (Test-Path $DeployRoot)) {
        New-Item -ItemType Directory -Path $DeployRoot -Force | Out-Null
    }
    $deployTarget = Join-Path $DeployRoot 'wps-office-tool'
    if (Test-Path $deployTarget) {
        Remove-Item $deployTarget -Recurse -Force
    }
    Copy-Item $stageDir $deployTarget -Recurse -Force
    Write-Host "      部署完成：$deployTarget"
    Write-Host ''
    Write-Host '      后续步骤：'
    Write-Host '        1. 在服务器根目录运行 npx wpsjs publish 生成 jsplugins.xml'
    Write-Host '        2. 客户端配置 oem.ini 指向 jsplugins.xml 的 URL'
    Write-Host '        3. 详见 README.md'
}
else {
    Write-Host ''
    Write-Host '      未指定 -DeployRoot，跳过部署。'
    Write-Host '      内网分发请执行：'
    Write-Host '        .\build\publish.ps1 -DeployRoot \\server\share\wps-tool'
}

Write-Host ''
Write-Host '=============================================='
Write-Host ' 打包完成'
Write-Host '=============================================='
