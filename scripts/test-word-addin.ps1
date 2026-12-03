[CmdletBinding()]
param(
    [switch]$IncludePerformance,
    [switch]$NoRestore
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$testProject = Join-Path $root "WordFontConverterAddin.Tests\WordFontConverterAddin.Tests.csproj"
$resultsDir = Join-Path $root "TestResults"

if (-not (Test-Path $testProject)) {
    throw "NUnit test project not found: $testProject"
}

New-Item -ItemType Directory -Force -Path $resultsDir | Out-Null
$dotnetArgs = @("test", $testProject, "--configuration", "Release", "--logger", "trx;LogFileName=word-addin-tests.trx", "--results-directory", $resultsDir)

if ($NoRestore) { $dotnetArgs += "--no-restore" }
if (-not $IncludePerformance) { $dotnetArgs += @("--filter", "Category!=Performance") }

Write-Host "Running Word Add-in automated tests..."
Write-Host "Performance tests included: $IncludePerformance"
dotnet @dotnetArgs
if ($LASTEXITCODE -ne 0) {
    throw "dotnet test failed with exit code $LASTEXITCODE"
}
Write-Host "Test results: $resultsDir"
