param(
    [Parameter(Mandatory = $true)][string]$Setup,
    [Parameter(Mandatory = $true)][string]$PreviousSetup,
    [Parameter(Mandatory = $true)][string]$Version
)

$ErrorActionPreference = 'Stop'
$Setup = (Resolve-Path -LiteralPath $Setup).Path
$PreviousSetup = (Resolve-Path -LiteralPath $PreviousSetup).Path
$previousBinary = Join-Path (Split-Path -Parent $PreviousSetup) 'Statistika.exe'
$base = Join-Path $env:RUNNER_TEMP "statistika-install-$([guid]::NewGuid().ToString('N'))"
$target = Join-Path $base 'Установленная программа'
New-Item -ItemType Directory -Path $base | Out-Null
$silent = '/VERYSILENT /SUPPRESSMSGBOXES /NORESTART /SP- /LANG=russian'

function Invoke-Installer([string]$Path, [string]$Arguments) {
    $log = Join-Path $base "$([guid]::NewGuid().ToString('N')).log"
    $process = Start-Process -FilePath $Path -ArgumentList "$Arguments /LOG=`"$log`"" -Wait -PassThru
    if ($process.ExitCode -ne 0) {
        if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log -Tail 80 }
        throw "Installer failed with code $($process.ExitCode)"
    }
}

try {
    Invoke-Installer $PreviousSetup "$silent /DIR=`"$target`""
    $exe = Join-Path $target 'Statistika.exe'
    if ((Get-FileHash -LiteralPath $exe).Hash -ne (Get-FileHash -LiteralPath $previousBinary).Hash) {
        throw 'Previous version was not installed'
    }

    # Реальный путь профиля программы находится вне каталога установки.
    $profile = Join-Path $env:LOCALAPPDATA 'Statistika'
    if (Test-Path -LiteralPath $profile) { throw 'Expected a clean test profile' }
    New-Item -ItemType Directory -Path $profile | Out-Null
    $catalog = Join-Path $profile 'catalog.json'
    $state = Join-Path $profile 'report-state.json'
    '{"version":3,"points":{},"rules":{"40":[{"phrase":"Тестовая фраза профиля"}]}}' | Set-Content -LiteralPath $catalog -Encoding utf8NoBOM
    '{"version":1,"widths":{"products":{"name":320}},"documents":{"old.xlsx":{"Лист_1":[["Пиво 1л","Мир","","шт.",0,40]]}}}' | Set-Content -LiteralPath $state -Encoding utf8NoBOM
    $expected = @($catalog, $state) | ForEach-Object { Get-FileHash -LiteralPath $_ -Algorithm SHA256 }

    # Без /DIR: новый Setup должен взять нестандартную папку предыдущей установки.
    Invoke-Installer $Setup $silent
    if ((Get-Item -LiteralPath $exe).VersionInfo.FileVersion -ne "$Version.0") {
        throw "Version $Version did not replace the previous installation"
    }
    $result = Join-Path $base 'Результат.txt'
    $process = Start-Process -FilePath $exe -ArgumentList ('--self-test "{0}"' -f $result) -Wait -PassThru
    if ($process.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $result)) {
        if (Test-Path -LiteralPath $result) { Get-Content -LiteralPath $result }
        throw 'Installed program failed its self-test'
    }
    if ((Get-Content -LiteralPath $result -Raw).Trim() -ne 'OK') { throw 'Installed program returned an invalid self-test result' }
    $uninstallers = @(Get-ChildItem -LiteralPath $target -Filter 'unins*.exe')
    if ($uninstallers.Count -ne 1) { throw 'Expected a single installation after upgrade' }
    $process = Start-Process -FilePath $uninstallers[0].FullName -ArgumentList '/VERYSILENT /SUPPRESSMSGBOXES /NORESTART' -Wait -PassThru
    if ($process.ExitCode -ne 0 -or (Test-Path -LiteralPath $exe)) { throw 'Uninstall failed' }
    foreach ($item in $expected) {
        if ((Get-FileHash -LiteralPath $item.Path -Algorithm SHA256).Hash -ne $item.Hash) {
            throw "Profile file was modified: $($item.Path)"
        }
    }
    Write-Output "Installation, update to $Version and profile preservation verified."
}
finally {
    if (Test-Path -LiteralPath $base) { Remove-Item -LiteralPath $base -Recurse -Force }
}
