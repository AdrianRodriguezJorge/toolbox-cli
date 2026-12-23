# Runs install.bat and uninstall.bat for real. It changes the user PATH and settings:
# it is meant for the clean Windows machine of the CI, not for your computer.
$ErrorActionPreference = 'Stop'
if (-not $env:CI) { throw 'Run this only in CI' }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$OutputEncoding = [Text.UTF8Encoding]::new($false)
$env:PYTHONIOENCODING = 'utf-8'

function Get-UserPath {
    $key = Get-Item 'HKCU:\Environment'
    if ($key.GetValueNames() -notcontains 'Path') { return '' }
    "$($key.GetValueKind('Path'))|$($key.GetValue('Path', '', 'DoNotExpandEnvironmentNames'))"
}
function Assert-That($condition, $text) {
    if (-not $condition) { throw "FAILED: $text" }
    Write-Host "OK: $text"
}

# An entry with a variable, to check that the installer does not rewrite it
$key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Environment', $true)
$key.SetValue('Path', '%USERPROFILE%\my-tools', 'ExpandString')
$key.Close()
$before = Get-UserPath
$machinePath = [Environment]::GetEnvironmentVariable('Path', 'Machine')
$processPath = $env:Path

$folder = Join-Path $env:RUNNER_TEMP "Año d'Or & más\toolbox-cli"
New-Item -ItemType Directory -Force $folder | Out-Null
git archive --format=zip -o "$env:RUNNER_TEMP\toolbox.zip" HEAD
Expand-Archive "$env:RUNNER_TEMP\toolbox.zip" $folder

Write-Host '=== install.bat'
$out = "2`n`n" | & "$folder\install.bat" | Out-String
Write-Host $out
Assert-That ($out -match 'LISTO PARA USARSE') 'the installer finishes in Spanish'
Assert-That ((Get-UserPath) -eq "$before;$folder") 'PATH has the folder and keeps the other entries'

Write-Host '=== tb in a new terminal'
$env:Path = "$processPath;" + [Environment]::GetEnvironmentVariable('Path', 'User')
$work = Join-Path $env:RUNNER_TEMP 'my files'
New-Item -ItemType Directory -Force $work | Out-Null
Set-Location $work
Assert-That ((Get-Command tb).Source -eq "$folder\tb.cmd") 'tb is found from another folder'
$version = tb --version | Out-String
Assert-That ($LASTEXITCODE -eq 0 -and $version -match 'Toolbox CLI \d') "tb answers: $version"
Set-Content data.csv "code,name`n007,Ana" -Encoding utf8
$out = "8`n`n0`n" | tb | Out-String
Write-Host $out
Assert-That (Test-Path data.xlsx) 'tb converts a CSV file to Excel'

Write-Host '=== install.bat again'
$out = "`n`n" | & "$folder\install.bat" | Out-String
Assert-That ((Get-UserPath) -eq "$before;$folder") 'installing twice does not repeat the folder'

Write-Host '=== uninstall.bat'
$out = "S`n`n" | & "$folder\uninstall.bat" | Out-String
Write-Host $out
Assert-That ((Get-UserPath) -eq $before) 'PATH is exactly as before'
Assert-That (-not (Test-Path "$HOME\.toolbox_cli.json")) 'the settings are deleted'
