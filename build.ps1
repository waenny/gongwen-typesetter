# 公文一键排版助手 v2 构建脚本（双版本）
# 在装有 Python 3.8（64 位）的构建机上运行；目标系统 Windows 7 SP1 x64 及以上。
#   .\build.ps1              # 两个版本都打
#   .\build.ps1 -Edition offline   # 只打单机版
#   .\build.ps1 -Edition online    # 只打联网版
param(
    [ValidateSet('both', 'offline', 'online')]
    [string]$Edition = 'both',
    [string]$Python = 'D:\tools\py38\python.exe'
)
$ErrorActionPreference = 'Stop'
$idx = 'https://pypi.tuna.tsinghua.edu.cn/simple'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $here
# 清除宿主环境可能注入的 PYTHONPATH/PYTHONHOME，避免污染 3.8 解释器
$env:PYTHONPATH = ''
$env:PYTHONHOME = ''

# 1) 运行时依赖 + PyInstaller（v2 起不再需要 tkinterdnd2）
& $Python -m pip install -r requirements.txt -i $idx
& $Python -m pip install "pyinstaller==6.3.0" -i $idx

$editions = if ($Edition -eq 'both') { @('offline', 'online') } else { @($Edition) }
$editionFile = Join-Path $here 'gwps_edition.py'
$backup = Get-Content -Raw -Encoding UTF8 $editionFile

try {
    foreach ($ed in $editions) {
        $content = @(
            '# -*- coding: utf-8 -*-',
            '"""版本标记（构建时由 build.ps1 改写）。"""',
            '',
            ('EDITION = "{0}"' -f $ed)
        ) -join "`n"
        [System.IO.File]::WriteAllText($editionFile, $content, (New-Object System.Text.UTF8Encoding($false)))
        Write-Host ""
        Write-Host "==== 构建 $ed 版 ====" -ForegroundColor Cyan
        & $Python -m PyInstaller --noconfirm --clean build.spec
        if ($LASTEXITCODE -ne 0) { throw "PyInstaller 构建失败（$ed）" }
    }
}
finally {
    [System.IO.File]::WriteAllText($editionFile, $backup, (New-Object System.Text.UTF8Encoding($false)))
}

Write-Host ""
Write-Host "完成。产物在 .\dist\ ：" -ForegroundColor Green
Get-ChildItem (Join-Path $here 'dist') -Filter '*.exe' | ForEach-Object { Write-Host ("  " + $_.Name + "  (" + [math]::Round($_.Length / 1MB, 1) + " MB)") }
Write-Host ""
Write-Host "Win7 目标机需随包附带 VC++ 2015-2019 运行库（提供 UCRT）。"
Write-Host "联网版首次使用请在界面「联网 AI 设置」里填接口地址 / API Key / 模型名。"
