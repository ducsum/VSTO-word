---
name: build-vsto
description: >-
  Build and diagnose the WordFontConverterAddin VSTO Word add-in (Debug and Release)
  and its NUnit test suite using Visual Studio MSBuild on Windows.
  Use when building the solution, verifying zero warnings/errors, or diagnosing VSTO build failures.
---

# Build VSTO Word Add-in

## Purpose

Repeatable workflow to build `WordFontConverterAddin.sln` (classic VSTO `.NET Framework 4.8` add-in + NUnit test project) using Visual Studio MSBuild and classify any build or test failures without corrupting VSTO or signing configuration.

## When to Use

- Verifying Debug and Release builds before committing or opening a PR.
- Diagnosing MSBuild, VSTO Office targets, PIA reference, or NUnit test failures.

## When Not to Use

- Do not use for publishing/signing ClickOnce releases (use `release-addin` instead).
- Do not use on non-Windows hosts lacking Visual Studio Office/VSTO developer tools.

## Required Input / Context

- Repository root containing `WordFontConverterAddin.sln`.
- Windows environment with Visual Studio + Office/SharePoint VSTO workload + `.NET Framework 4.8` Developer Pack.
- Explicit Project Owner authorization before making any source edits to fix build errors.

## Step-by-Step Workflow

1. **Inspect solution and project files:** Confirm `WordFontConverterAddin.sln`, `WordFontConverterAddin\WordFontConverterAddin.csproj`, and `WordFontConverterAddin.Tests\WordFontConverterAddin.Tests.csproj` are intact.
2. **Locate Visual Studio MSBuild via `vswhere`:**
   ```powershell
   $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
   $msbuild = & $vswhere -latest -requires Microsoft.Component.MSBuild -find MSBuild\**\Bin\MSBuild.exe | Select-Object -First 1
   ```
3. **Verify VSTO prerequisites:** Confirm `$msbuild` resolves and `Microsoft.VisualStudio.Tools.Office.targets` is available in the Visual Studio installation.
4. **Build Debug:**
   ```powershell
   & $msbuild WordFontConverterAddin.sln /p:Configuration=Debug /m /v:minimal
   ```
5. **Build Release:**
   ```powershell
   & $msbuild WordFontConverterAddin.sln /p:Configuration=Release /m /v:minimal
   ```
   *(Or run `.\scripts\build-word-addin.ps1`, which discovers MSBuild via `vswhere` and builds both configurations.)*
6. **Run NUnit tests (Debug and Release):**
   Before running `dotnet test --no-build` for a given `<Configuration>` (`Debug` or `Release`), verify these preconditions:
   - The test project (`WordFontConverterAddin.Tests`) has already been built for that exact `<Configuration>` (from Step 4 or Step 5).
   - The expected test assembly exists and is up to date at `WordFontConverterAddin.Tests\bin\<Configuration>\net48\WordFontConverterAddin.Tests.dll`.
   - The NUnit test adapter and test discovery are available for that output directory.
   - Never run Debug tests against Release output or Release tests against Debug output (`-c` must match the built configuration).
   - If the expected test assembly is missing or stale, **stop** and explain that the test project must be built for that configuration first before running `--no-build`.

   ```powershell
   dotnet test WordFontConverterAddin.Tests\WordFontConverterAddin.Tests.csproj --no-build -c Debug --verbosity minimal
   dotnet test WordFontConverterAddin.Tests\WordFontConverterAddin.Tests.csproj --no-build -c Release --verbosity minimal
   ```
7. **Read and classify all errors/warnings:** Categorize every diagnostic into one of:
   - Source code defect
   - Project configuration (`.csproj` missing `<Compile>` / `<EmbeddedResource>`)
   - Missing VSTO tooling (`Microsoft.VisualStudio.Tools.Office.targets`)
   - Missing Office PIA / reference assemblies
   - Local environment / signing certificate issue
8. **Propose minimal fix (permission boundary):**
   - Inspecting and building may be run whenever requested.
   - Modifying source files requires **explicit authorization**.
   - Once authorized, perform at most **3 fix/build cycles**; stop and report if still failing after 3 cycles.

## Constraints

- **Never** run `dotnet build` on `WordFontConverterAddin.csproj` or `WordFontConverterAddin.sln` (classic VSTO requires Visual Studio MSBuild).
- **Never** suppress warnings (`#pragma warning disable`, `<NoWarn>`) merely to force a green build.
- **Never** alter signing settings (`SignManifests`, `ManifestKeyFile`, `ManifestCertificateThumbprint`) or `.pfx` files.
- **Never** hand-edit generated designer files (`*.Designer.cs`) unless explicitly authorized.
- **Never** introduce GitHub Actions workflows.

## Validation

- Debug MSBuild exits with code `0` (0 warnings, 0 errors).
- Release MSBuild exits with code `0` (0 warnings, 0 errors).
- NUnit Debug and Release both pass 100% of discovered tests.

## Expected Output

Report exact MSBuild path, Debug/Release exit status with warning/error counts, NUnit Debug/Release discovered/passed/failed counts, and any classified failure root cause.

## Failure / Stop Conditions

- `vswhere` or MSBuild not found → stop and report environment blocker.
- VSTO Office targets or Office PIAs missing → stop and report prerequisite gap.
- Failure persists after 3 authorized fix/build cycles → stop and escalate with exact diagnostics.
