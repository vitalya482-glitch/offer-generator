$ErrorActionPreference = "Stop"

$repoRoot = Resolve-Path (Join-Path $PSScriptRoot "..")
$sourceDir = Join-Path $repoRoot "CPP core"
$buildDir = Join-Path $repoRoot "build\cpp-calc-maker"
$binaryPath = Join-Path $buildDir "bin\CalcMaker.exe"

cmake -S $sourceDir -B $buildDir
if ($LASTEXITCODE -ne 0) {
    throw "Не удалось настроить сборку C++ CalcMaker."
}

cmake --build $buildDir --config Release
if ($LASTEXITCODE -ne 0) {
    throw "Не удалось собрать C++ CalcMaker."
}

if (!(Test-Path $binaryPath)) {
    throw "Сборка завершилась без файла CalcMaker.exe: $binaryPath"
}

Write-Host "C++ CalcMaker собран: $binaryPath"
