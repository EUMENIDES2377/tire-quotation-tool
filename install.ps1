param([string]$Build = (Join-Path $PSScriptRoot 'dist\TireQuotationTool'))
$ErrorActionPreference = 'Stop'
$Build = (Resolve-Path -LiteralPath $Build).Path
if (!(Test-Path -LiteralPath (Join-Path $Build 'TireQuotationTool.exe'))) { throw 'Build executable not found.' }
$programs = Join-Path $env:LOCALAPPDATA 'Programs\Tire Quotation Tool'
$install = Join-Path $programs ('app-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $install -Force | Out-Null
Copy-Item -Path (Join-Path $Build '*') -Destination $install -Recurse -Force
$desktop = [Environment]::GetFolderPath('DesktopDirectory')
$title = (-join (0x5916,0x8d38,0x8f6e,0x80ce,0x62a5,0x4ef7,0x8868,0x5236,0x4f5c,0x5de5,0x5177 | ForEach-Object {[char]$_}))
$shell = New-Object -ComObject WScript.Shell
$linkPath = Join-Path $desktop ($title + '.lnk')
$link = $shell.CreateShortcut($linkPath)
$link.TargetPath = Join-Path $install 'TireQuotationTool.exe'
$link.WorkingDirectory = $install
$link.Description = $title
$link.Save()
Write-Output $linkPath
Write-Output $link.TargetPath
