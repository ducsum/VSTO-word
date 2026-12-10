---
name: release-addin
description: >-
  Guides safe versioning, signing inspection, publishing preparation, clean-machine
  installation verification, and rollback for the WordFontConverterAddin VSTO add-in.
  Use when preparing a release or deployment checklist.
---

# Release VSTO Word Add-in

## Purpose

Provide a controlled, auditable release and installation checklist for `WordFontConverterAddin` while enforcing strict Project Owner approval gates around versioning, signing, and publishing.

## When to Use

- Preparing a new release candidate after all PRs and Word Desktop acceptance tests pass on `main`.
- Auditing current version metadata, signing configuration, or rollback steps before distribution.

## When Not to Use

- Ordinary development builds or PR validation (use `build-vsto`).
- Modifying application features or bug fixes.

## Required Input / Context

- Clean, synchronized `main` branch with passing Debug/Release MSBuild and NUnit tests.
- Current version metadata in `WordFontConverterAddin/Properties/AssemblyInfo.cs` (currently `AssemblyVersion("1.0.0.0")` / `AssemblyFileVersion("1.0.0.0")`).
- Current signing/deployment settings in `WordFontConverterAddin/WordFontConverterAddin.csproj` (`SignManifests=true`, `ManifestKeyFile=WordFontConverterAddin_TemporaryKey.pfx`, `ManifestCertificateThumbprint`).
- Target Windows + Microsoft Word environment details for clean-machine testing.

## Critical Approval Gates

**STOP and obtain explicit Project Owner approval BEFORE:**
- Modifying `AssemblyVersion`, `AssemblyFileVersion`, or ClickOnce `ApplicationVersion`.
- Signing or re-signing manifests/assemblies.
- Publishing or generating distributable release artifacts.
- Replacing, generating, or untracking certificates/PFX files.
- Changing deployment URLs or ClickOnce/VSTO publish configuration.

## Step-by-Step Workflow

### Stage 1 — Release Preparation (Read-Only)
1. Inspect `Properties/AssemblyInfo.cs` and `WordFontConverterAddin.csproj` for current version, signing, and ClickOnce/VSTO properties.
2. Confirm existing versioning convention (`Major.Minor.Build.Revision`, currently `1.0.0.0`) and propose the next version number.
3. Inspect `docs/audit/security-audit.md` and confirm the Project Owner's signing certificate decision (`WordFontConverterAddin_TemporaryKey.pfx` is a temporary dev key tracked in Git; do not ship untrusted/publicly exposed keys to production without owner decision).
4. Verify clean `main` build (Release, 0 warnings/0 errors) and NUnit Release pass via `build-vsto`.
5. Draft the publish procedure and rollback plan; present to the Project Owner for approval.

### Stage 2 — Owner-Approved Release Execution
6. Only after explicit approval: update version metadata, build Release, and publish via Visual Studio VSTO Publish (ClickOnce / setup.exe / `.vsto`) using the owner-approved signing certificate.
7. Record the exact commit SHA, published version, certificate thumbprint (never private key), and generated artifact manifest.

### Stage 3 — Clean-Machine Installation Verification
8. Install on a **separate clean Windows machine** (not the build machine) with target Microsoft Word Desktop.
9. Verify:
   - Add-in registers under Word COM Add-ins (`LoadBehavior = 3`) and loads without security/trust or VSTO runtime errors.
   - `Sum_coder` Ribbon tab and all 31 controls appear and execute representative workflows.
   - Upgrade from previous version (if installed) and clean uninstall both succeed without leaving broken registry entries.
10. Document rollback steps (uninstall new version via Apps & Features, reinstall previous signed `.vsto` package, verify `LoadBehavior` and Ribbon load).

## Constraints

- **Never** generate or replace a signing certificate without explicit approval.
- **Never** export, log, or commit private keys, `.pfx`, `.p12`, `.key`, `.pem`, or `.snk` files.
- **Never** publish automatically or claim installation success without actual separate-machine verification.

## Validation

- Release MSBuild passes (0 warnings, 0 errors); NUnit Release passes 100%.
- Clean-machine install, load, upgrade, and uninstall verified manually and recorded.

## Expected Output

A release checklist separating: (1) Release preparation status, (2) Pending owner approvals, (3) Executed publish metadata, (4) Clean-machine verification results, and (5) Rollback procedure.

## Failure / Stop Conditions

- Missing owner approval at any approval gate → stop and wait.
- Untrusted/expired certificate or signing failure → stop and escalate to the Project Owner.
- Clean-machine installation or Word load failure → do not distribute; execute rollback.
