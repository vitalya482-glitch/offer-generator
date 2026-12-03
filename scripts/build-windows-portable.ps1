$ErrorActionPreference = "Stop"
$repoRoot = Resolve-Path (Join-Path $PSScriptRoot "..")
$pythonExe = Join-Path $repoRoot ".venv\Scripts\python.exe"
if (!(Test-Path $pythonExe)) {
    $pythonCommand = Get-Command python -ErrorAction Stop
    $pythonExe = $pythonCommand.Source
}

Push-Location $repoRoot
try {

function Compress-WithRetry {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath,

        [int]$Attempts = 5
    )

    for ($attempt = 1; $attempt -le $Attempts; $attempt++) {
        try {
            Compress-Archive -Path $Path -DestinationPath $DestinationPath -Force
            return
        } catch {
            if ($attempt -eq $Attempts) {
                throw
            }
            Start-Sleep -Seconds $attempt
        }
    }
}

& $pythonExe -m pip install --upgrade pip
if ($LASTEXITCODE -ne 0) { throw "Не удалось обновить pip." }
& $pythonExe -m pip install -r requirements.txt
if ($LASTEXITCODE -ne 0) { throw "Не удалось установить зависимости приложения." }
& $pythonExe -m pip install pyinstaller
if ($LASTEXITCODE -ne 0) { throw "Не удалось установить PyInstaller." }

& $pythonExe -B -m unittest discover -s tests
if ($LASTEXITCODE -ne 0) { throw "Не прошли регрессионные тесты." }

& (Join-Path $PSScriptRoot "build-cpp-calcmaker.ps1")
if ($LASTEXITCODE -ne 0) { throw "Не удалось собрать C++ CalcMaker." }
$stageRoot = Join-Path $repoRoot "build\portable-stage"
$stageApp = Join-Path $stageRoot "SAM-Offer-Generator"
& $pythonExe -m PyInstaller sam_offer_generator.spec --distpath $stageRoot --clean --noconfirm
if ($LASTEXITCODE -ne 0) { throw "Не удалось собрать приложение PyInstaller." }
& $pythonExe tools/prepare_portable_release.py --dist $stageApp
if ($LASTEXITCODE -ne 0) { throw "Не удалось подготовить папку приложения." }

Push-Location $stageApp
try {
    & ".\CalcMaker.exe" --self-test
    if ($LASTEXITCODE -ne 0) { throw "Не прошла самопроверка CalcMaker." }
    $selfCheck = Start-Process -FilePath ".\SAM-Offer-Generator.exe" -ArgumentList "--self-check" -WindowStyle Hidden -Wait -PassThru
    if ($selfCheck.ExitCode -ne 0) {
        throw "SAM-Offer-Generator.exe --self-check failed with exit code $($selfCheck.ExitCode)"
    }
} finally {
    Pop-Location
}

& $pythonExe tools/package_modules.py --output dist/source-modules
if ($LASTEXITCODE -ne 0) { throw "Не удалось собрать архивы исходных модулей." }

$zipPath = "dist/SAM-Offer-Generator-windows-portable.zip"
$temporaryZip = Join-Path (Split-Path $zipPath) ("portable-" + [guid]::NewGuid().ToString("N") + ".zip")
try {
    Compress-WithRetry -Path (Join-Path $stageApp "*") -DestinationPath $temporaryZip
    Move-Item -LiteralPath $temporaryZip -Destination $zipPath -Force
} finally {
    if (Test-Path -LiteralPath $temporaryZip) { Remove-Item -LiteralPath $temporaryZip }
}
& $pythonExe tools/prepare_portable_release.py --dist $stageApp --install-local
if ($LASTEXITCODE -ne 0) { throw "Не удалось установить проверенную локальную сборку." }

Write-Host "Portable release: $zipPath"
Write-Host "Source modules: dist/source-modules"
} finally {
    Pop-Location
}
