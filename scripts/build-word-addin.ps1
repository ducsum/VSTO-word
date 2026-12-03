[CmdletBinding()]
param(
    [ValidateSet("Debug", "Release", "Both")]
    [string]$Configuration = "Both",
    [ValidateSet("Any CPU", "x86", "x64")]
    [string]$Platform = "Any CPU",
    [string]$MSBuildPath
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$solution = Join-Path $root "WordFontConverterAddin.sln"
$resultsDir = Join-Path $root "TestResults"
if (-not (Test-Path $solution)) { throw "Solution file not found: $solution" }

if ([string]::IsNullOrWhiteSpace($MSBuildPath)) {
    $vswhereCandidates = @(
        (Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\Installer\vswhere.exe"),
        (Join-Path $env:ProgramFiles "Microsoft Visual Studio\Installer\vswhere.exe")
    )
    $vswhere = $vswhereCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
    if ($vswhere) {
        $found = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find "MSBuild\**\Bin\MSBuild.exe" |
            Where-Object { Test-Path $_ } | Select-Object -First 1
        if ($found) { $MSBuildPath = $found }
    }
}
if ([string]::IsNullOrWhiteSpace($MSBuildPath)) {
    $command = Get-Command MSBuild.exe -ErrorAction SilentlyContinue
    if ($command) { $MSBuildPath = $command.Source }
}
if ([string]::IsNullOrWhiteSpace($MSBuildPath) -or -not (Test-Path $MSBuildPath)) {
    throw "MSBuild.exe was not found. Install Visual Studio Build Tools with MSBuild and Office/VSTO tooling, or pass -MSBuildPath."
}
New-Item -ItemType Directory -Force -Path $resultsDir | Out-Null
$configurations = if ($Configuration -eq "Both") { @("Debug", "Release") } else { @($Configuration) }
$failed = @()
Write-Host "Solution : $solution"
Write-Host "MSBuild  : $MSBuildPath"
Write-Host "Platform : $Platform"
Write-Host "Targets  : $($configurations -join ', ')"
foreach ($config in $configurations) {
    $logFile = Join-Path $resultsDir ("build-word-addin-{0}.log" -f $config)
    Write-Host ""
    Write-Host "=== Building $config | $Platform ==="
    & $MSBuildPath $solution /nologo /m /t:Build "/p:Configuration=$config" "/p:Platform=$Platform" /verbosity:minimal 2>&1 |
        Tee-Object -FilePath $logFile
    $exitCode = $LASTEXITCODE
    if ($exitCode -ne 0) {
        $failed += $config
        Write-Error "MSBuild failed for $config (exit code $exitCode). Log: $logFile" -ErrorAction Continue
    } else {
        Write-Host "PASS: $config. Log: $logFile" -ForegroundColor Green
    }
}
if ($failed.Count -gt 0) { throw "Build failed for: $($failed -join ', '). See TestResults build logs." }
Write-Host ""
Write-Host "All requested VSTO solution builds succeeded."
