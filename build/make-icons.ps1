# 生成三个按钮图标（32x32 PNG）
# 用 System.Drawing 绘制，避免引入额外依赖。

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$iconDir = Join-Path $PSScriptRoot '..\icon'
if (-not (Test-Path $iconDir)) {
    New-Item -ItemType Directory -Path $iconDir | Out-Null
}
$iconDir = (Resolve-Path $iconDir).Path

function New-Canvas {
    param([int]$Size = 32)
    $bmp = New-Object System.Drawing.Bitmap($Size, $Size)
    $bmp.SetResolution(96, 96)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)
    return @{ Bmp = $bmp; G = $g }
}

function Save-Icon {
    param($Canvas, [string]$Path)
    $Canvas.G.Flush()
    $Canvas.Bmp.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
    $Canvas.G.Dispose()
    $Canvas.Bmp.Dispose()
}

$dark = [System.Drawing.Color]::FromArgb(255, 64, 68, 74)
$accent = [System.Drawing.Color]::FromArgb(255, 26, 127, 55)
$warn = [System.Drawing.Color]::FromArgb(255, 184, 115, 11)
$paper = [System.Drawing.Color]::FromArgb(255, 255, 255, 255)

# ---------- 1. 身份证工具：卡片 + 人像 ----------
$c = New-Canvas
$g = $c.G
$card = New-Object System.Drawing.Rectangle(6, 4, 20, 24)
$brush = New-Object System.Drawing.SolidBrush($paper)
$g.FillRectangle($brush, $card)
$g.DrawRectangle((New-Object System.Drawing.Pen($dark, 1.4)), $card)
$head = New-Object System.Drawing.Rectangle(12, 9, 8, 8)
$g.FillEllipse((New-Object System.Drawing.SolidBrush($accent)), $head)
$bodyPath = New-Object System.Drawing.Drawing2D.GraphicsPath
$bodyPath.AddArc(10, 16, 12, 12, 180, 180)
$g.FillPath((New-Object System.Drawing.SolidBrush($accent)), $bodyPath)
$g.DrawLine((New-Object System.Drawing.Pen($dark, 1.2)), 8, 21, 12, 21)
$g.DrawLine((New-Object System.Drawing.Pen($dark, 1.2)), 20, 21, 24, 21)
$g.DrawLine((New-Object System.Drawing.Pen($dark, 1.2)), 8, 24, 11, 24)
$g.DrawLine((New-Object System.Drawing.Pen($dark, 1.2)), 21, 24, 24, 24)
Save-Icon $c (Join-Path $iconDir 'idcard.png')

# ---------- 2. 数据获取工具：表格 + 查找镜 ----------
$c = New-Canvas
$g = $c.G
$table = New-Object System.Drawing.Rectangle(3, 5, 17, 19)
$g.FillRectangle((New-Object System.Drawing.SolidBrush($paper)), $table)
$g.DrawRectangle((New-Object System.Drawing.Pen($dark, 1.4)), $table)
$g.DrawLine((New-Object System.Drawing.Pen($dark, 1.1)), 3, 10, 20, 10)
$g.DrawLine((New-Object System.Drawing.Pen($dark, 0.9)), 9, 10, 9, 24)
$g.DrawLine((New-Object System.Drawing.Pen($dark, 0.9)), 14, 10, 14, 24)
$g.DrawLine((New-Object System.Drawing.Pen($dark, 0.9)), 3, 17, 20, 17)
$g.FillRectangle((New-Object System.Drawing.SolidBrush($accent)), 4, 11, 4, 5)
# 放大镜：完整落在画布内，镜片不裁切
$g.FillEllipse((New-Object System.Drawing.SolidBrush($paper)), 17, 14, 10, 10)
$g.DrawEllipse((New-Object System.Drawing.Pen($dark, 1.6)), 17, 14, 10, 10)
$g.DrawLine((New-Object System.Drawing.Pen($dark, 2.2)), 25, 22, 29, 26)
Save-Icon $c (Join-Path $iconDir 'lookup.png')

# ---------- 3. 固化数据：锁形 + 锁子 ----------
$c = New-Canvas
$g = $c.G
$lockBody = New-Object System.Drawing.Rectangle(9, 14, 14, 12)
$g.FillRectangle((New-Object System.Drawing.SolidBrush($warn)), $lockBody)
$g.DrawRectangle((New-Object System.Drawing.Pen($dark, 1.3)), $lockBody)
$shackle = New-Object System.Drawing.Drawing2D.GraphicsPath
$shackle.AddArc(11, 6, 10, 12, 180, 180)
$g.DrawPath((New-Object System.Drawing.Pen($dark, 2)), $shackle)
$g.FillRectangle((New-Object System.Drawing.SolidBrush($paper)), 14, 18, 4, 5)
$g.DrawRectangle((New-Object System.Drawing.Pen($dark, 1.1)), 14, 18, 4, 5)
Save-Icon $c (Join-Path $iconDir 'freeze.png')

Write-Host "图标已生成于 $iconDir"
Get-ChildItem $iconDir | Select-Object Name, Length | Format-Table -AutoSize
