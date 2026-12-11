$ErrorActionPreference = 'Stop'
$projectRoot = Split-Path -Parent $PSScriptRoot
$appRoot = Join-Path $projectRoot 'app'
$pythonExe = Join-Path $projectRoot '.venv/Scripts/python.exe'
if (-not (Test-Path -LiteralPath $pythonExe)) { throw '请先创建 .venv 并安装 app/requirements.txt、pyinstaller。' }
& $pythonExe (Join-Path $PSScriptRoot 'build_icon.py')
if ($LASTEXITCODE -ne 0) { throw 'Logo icon generation failed.' }
Push-Location $appRoot
try {
    & $pythonExe -m PyInstaller --clean --noconfirm --distpath (Join-Path $projectRoot 'dist') --workpath (Join-Path $projectRoot 'build') 'LiantiaoHetong.spec'
    if ($LASTEXITCODE -ne 0) { throw 'Windows 程序打包失败。' }
} finally { Pop-Location }
$packageRoot = Join-Path $projectRoot 'dist/LiantiaoHetong'
& $pythonExe (Join-Path $PSScriptRoot 'check_package.py') --exe (Join-Path $packageRoot 'LiantiaoHetong.exe') --output (Join-Path $projectRoot 'build/startup-check.json')
if ($LASTEXITCODE -ne 0) { throw '安装包启动自检失败，停止发布。' }
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $packageRoot '启动.bat'), "@echo off`r`ncd /d `"%~dp0`"`r`nstart `"`" `"%~dp0LiantiaoHetong.exe`"`r`n", $utf8)
[System.IO.File]::WriteAllText((Join-Path $packageRoot '安装到本机.bat'), "@echo off`r`ncd /d `"%~dp0`"`r`nstart `"`" `"%~dp0LiantiaoHetong.exe`" --install`r`n", $utf8)
[System.IO.File]::WriteAllText((Join-Path $packageRoot '其他品类旧版.bat'), "@echo off`r`ncd /d `"%~dp0`"`r`nstart `"`" `"%~dp0LiantiaoHetong.exe`" --legacy`r`n", $utf8)
Copy-Item -LiteralPath (Join-Path $appRoot '使用说明.txt') -Destination $packageRoot
[System.IO.File]::WriteAllText((Join-Path $packageRoot '版本.txt'), '0.3.1 — 2026-12-11', $utf8)
$config = Get-Content -Raw -Encoding UTF8 -LiteralPath (Join-Path $packageRoot '_internal/config.json') | ConvertFrom-Json
if ($config.deepseek.api_key) { throw '安装包包含非空 API Key，停止发布。' }
$archive = Join-Path $projectRoot ('dist/联条合同_一键安装包_0.3.1_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.zip')
Compress-Archive -LiteralPath $packageRoot -DestinationPath $archive
& $pythonExe (Join-Path $PSScriptRoot 'check_package.py') --archive $archive --output (Join-Path $projectRoot 'build/archive-startup-check.json')
if ($LASTEXITCODE -ne 0) { throw '解压后的安装包验证失败，请勿分发该文件。' }
Write-Output $archive
