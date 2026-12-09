<#
.SYNOPSIS
  Збирає нову версію TPDSSDataManager, інсталятор та файл update.json для оновлення «по повітрю».

.DESCRIPTION
  1. Збільште <Version> у TPDSSDataManager.csproj (наприклад, 2.0.0 -> 2.1.0).
  2. Запустіть:  powershell -ExecutionPolicy Bypass -File tools\publish-update.ps1 -Notes "Що нового"
  3. Завантажте на хостинг у ту саму папку обидва файли з installer\Output\:
       TPDSSDataManagerSetup_<версія>.exe  та  update.json
  Програми користувачів під час запуску побачать нову версію та запропонують оновитися.

.PARAMETER Notes
  Короткий опис змін — показується користувачу у вікні оновлення. Якщо не вказано, береться з assets\whatsnew.txt.

.PARAMETER Mandatory
  Обов'язкове оновлення (користувач не зможе відмовитися).

.PARAMETER Iscc
  Шлях до ISCC.exe (Inno Setup 7 або 6). За замовчуванням шукається у стандартних папках.
#>
param(
    [string]$Notes = "",
    [switch]$Mandatory,
    [string]$Iscc = ""
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
# Без -Notes беремо той самий текст «Що нового», який програма показує після оновлення
if (-not $Notes) {
    $whatsNew = Join-Path $root "assets\whatsnew.txt"
    if (Test-Path $whatsNew) { $Notes = [IO.File]::ReadAllText($whatsNew, [Text.Encoding]::UTF8).Trim() }
}
$csproj = Join-Path $root "TPDSSDataManager.csproj"
$version = ([xml](Get-Content $csproj -Raw)).Project.PropertyGroup.Version | Where-Object { $_ } | Select-Object -First 1
if (-not $version) { throw "Не знайдено <Version> у $csproj" }
Write-Host "Версія: $version" -ForegroundColor Cyan

if (-not $Iscc) {
    $Iscc = @(
        "$env:ProgramFiles\Inno Setup 7\ISCC.exe",
        "${env:ProgramFiles(x86)}\Inno Setup 7\ISCC.exe",
        "$env:LOCALAPPDATA\Programs\Inno Setup 7\ISCC.exe",
        "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
        "$env:ProgramFiles\Inno Setup 6\ISCC.exe",
        "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
    ) | Where-Object { Test-Path $_ } | Select-Object -First 1
}
if (-not $Iscc -or -not (Test-Path $Iscc)) { throw "Не знайдено ISCC.exe (Inno Setup 7 або 6). Вкажіть шлях параметром -Iscc." }

Write-Host "Збірка Release..." -ForegroundColor Cyan
dotnet build (Join-Path $root "TPDSSDataManager.csproj") -c Release
if ($LASTEXITCODE -ne 0) { throw "Помилка збірки" }

Write-Host "Створення інсталятора..." -ForegroundColor Cyan
& $Iscc "/DMyAppVersion=$version" (Join-Path $root "installer\TPDSSDataManagerSetup.iss")
if ($LASTEXITCODE -ne 0) { throw "Помилка Inno Setup" }

$outDir = Join-Path $root "installer\Output"
$setupName = "TPDSSDataManagerSetup_$version.exe"
$setupPath = Join-Path $outDir $setupName
$sha = (Get-FileHash $setupPath -Algorithm SHA256).Hash

$manifest = [ordered]@{
    version   = $version
    url       = $setupName
    sha256    = $sha
    notes     = $Notes
    mandatory = [bool]$Mandatory
}
$json = $manifest | ConvertTo-Json
[IO.File]::WriteAllText((Join-Path $outDir "update.json"), $json, (New-Object Text.UTF8Encoding $false))

Write-Host ""
Write-Host "Готово. Завантажте на хостинг (в одну папку):" -ForegroundColor Green
Write-Host "  $setupPath"
Write-Host "  $(Join-Path $outDir 'update.json')"
