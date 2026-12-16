# 为 .ps1 文件添加 UTF-8 BOM，确保 Windows PowerShell 5.1 正确识别中文
$files = @('build/publish.ps1', 'build/make-icons.ps1')
$utf8NoBom = [System.Text.UTF8Encoding]::new($false)
$utf8Bom = [System.Text.UTF8Encoding]::new($true)

foreach ($f in $files) {
    $p = (Resolve-Path $f).Path
    $text = [System.IO.File]::ReadAllText($p, $utf8NoBom)
    [System.IO.File]::WriteAllText($p, $text, $utf8Bom)
    Write-Output "BOM added: $f"
}
