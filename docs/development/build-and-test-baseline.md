# Windows Build and Test Baseline

## Purpose
This document defines the repeatable local validation path for the classic VSTO Word add-in. It does not introduce CI or attempt to build Word Interop on Linux.

## Project constraints
- Add-in: classic Visual Studio VSTO project.
- Target framework: .NET Framework 4.8.
- Host: Microsoft Word Desktop.
- Office/VSTO build targets and Office developer tools must be installed in Visual Studio.
- NUnit is separate, targets .NET Framework 4.8, links pure production code only and does not launch Word.
- No GitHub Actions workflow is used. Build and test commands run locally on Windows.

## Prerequisites
1. Windows supported by the installed Visual Studio and Office versions.
2. Visual Studio with the .NET desktop development workload and Office/SharePoint development (VSTO) tooling.
3. .NET Framework 4.8 Developer Pack / targeting reference assemblies.
4. MSBuild from the Visual Studio installation.
5. Microsoft Word Desktop installed for manual integration testing.
6. The local VSTO manifest-signing certificate configuration must be available on the developer machine. Do not commit, replace, or rewrite signing material during build troubleshooting without Project Owner approval.

The Project Owner reported successful Debug and Release builds on the current Visual Studio installation. Exact Visual Studio edition/build, Word version/build, Office bitness and Windows version are not yet recorded as a formal compatibility baseline; record them when collecting the first full environment report.

## Build the VSTO solution
Do **not** use `dotnet build` for the classic VSTO add-in project (`WordFontConverterAddin.csproj`); use Visual Studio MSBuild discovered via `vswhere`.

Run from the repository root in PowerShell:

    .\scripts\build-word-addin.ps1

The script discovers the latest Visual Studio MSBuild using `vswhere`, builds Debug and Release, and writes separate logs under `TestResults`. It stops with a non-zero error if either configuration fails.

Direct MSBuild invocation (example for Visual Studio 18):

    & "C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe" WordFontConverterAddin.sln /p:Configuration=Debug /m /v:minimal
    & "C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe" WordFontConverterAddin.sln /p:Configuration=Release /m /v:minimal

Verified baseline (through PR #16): Debug and Release MSBuild pass with **0 warnings, 0 errors**.

Build one configuration:

    .\scripts\build-word-addin.ps1 -Configuration Debug
    .\scripts\build-word-addin.ps1 -Configuration Release

If MSBuild discovery is unavailable, pass its full path:

    .\scripts\build-word-addin.ps1 -MSBuildPath "C:\Path\To\MSBuild.exe"

The script defaults to Any CPU, matching the solution configurations. Use x86 or x64 only when that platform configuration exists in the solution and is intentionally being tested.

## Run automated NUnit tests
Fast suite:

    .\scripts\test-word-addin.ps1

Include the informational performance smoke test:

    .\scripts\test-word-addin.ps1 -IncludePerformance

Direct invocation:

    dotnet test .\WordFontConverterAddin.Tests\WordFontConverterAddin.Tests.csproj --no-build -c Debug --verbosity minimal
    dotnet test .\WordFontConverterAddin.Tests\WordFontConverterAddin.Tests.csproj --no-build -c Release --verbosity minimal

Verified baseline (after removing the duplicate root `UnderlineLayoutCalculatorTests.cs` in PR #17): **136 NUnit tests** across 11 pure-logic fixtures, passing in both Debug and Release. TRX and build logs are local artifacts under `TestResults` and must not be committed.

## Manual Word Desktop validation
NUnit covers pure C# logic only. After a successful VSTO build, load the add-in in Word and follow regression-test-matrix.md using disposable copies of DOCX files.

For each run, record:
- Windows edition/build.
- Visual Studio edition/version/build.
- .NET Framework 4.8 Developer Pack availability.
- Microsoft Word version/build and Office bitness.
- Display scaling.
- Git commit SHA and build configuration.
- Test document profile (page count, sections, tables, shapes, protection state).
- Button sequence, elapsed time when relevant, outcome and any error details.
- Before/after screenshots and DOCX copies for layout-sensitive changes.

## Known validation boundaries
- A successful MSBuild invocation does not prove the add-in loads in Word.
- NUnit success does not validate Word COM calls, Ribbon rendering, document layout, field updates, COM lifetime or Office compatibility.
- Word COM integration tests must run inside installed Word Desktop on its main STA thread.
- Do not add generic Linux CI as a substitute for Windows/VSTO validation.
