# Самоперевірка перед випуском: збирає програму, розбиває справжню вихідну базу, склеює незмінені
# та реальні заповнені файли і звіряє результат. Нічого не змінює в test_db.
#
#   powershell -ExecutionPolicy Bypass -File tools\selftest.ps1
#   powershell -ExecutionPolicy Bypass -File tools\selftest.ps1 -Original D:\pl_srv.accdb -Pieces D:\Отримані
param(
    [string]$Original,
    [string]$Pieces,
    [switch]$NoBuild
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (-not $Original) { $Original = Join-Path $root 'test_db\БД которая дробиться\pl_srv.accdb' }
if (-not $Pieces)   { $Pieces   = Join-Path $root 'test_db\Сделанные БД для склейки' }
if (-not (Test-Path -LiteralPath $Original)) { throw "Не знайдено вихідну базу: $Original" }

if (-not $NoBuild) {
    & dotnet build (Join-Path $root 'TPDSSDataManager.slnx') -c Debug --nologo -v q
    if ($LASTEXITCODE -ne 0) { throw 'Збірка не вдалася' }
}

$exe = Join-Path $root 'bin\Debug\net10.0-windows\TPDSSDataManager.exe'
$report = Join-Path ([IO.Path]::GetTempPath()) 'TPDSSDataManager_selftest.txt'
if (Test-Path -LiteralPath $report) { Remove-Item -LiteralPath $report }

$argList = @('--selftest', "`"$Original`"")
if (Test-Path -LiteralPath $Pieces) { $argList += "`"$Pieces`"" }
$argList += @('--out', "`"$report`"")

Write-Host 'Самоперевірка триває (кілька хвилин)...'
$p = Start-Process -FilePath $exe -ArgumentList $argList -Wait -PassThru
if (Test-Path -LiteralPath $report) { Get-Content -LiteralPath $report -Encoding UTF8 }
else { Write-Host 'Звіт не створено.' }
Write-Host "Код завершення: $($p.ExitCode)"
exit $p.ExitCode
