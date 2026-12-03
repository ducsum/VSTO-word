# Security and Signing Audit

## 1. Critical context

The repository `ducsum/VSTO-word` was public at audit time. Its Git tree contains `WordFontConverterAddin/WordFontConverterAddin_TemporaryKey.pfx` (1660 bytes, tracked blob), and the project file references that file as `ManifestKeyFile`, with `SignManifests=true`.

The PFX bytes were not decoded and no password/private-key usability test was performed. A PFX can contain a private key, so publishing this file in a public repository is a **confirmed exposure of a potentially sensitive signing artifact**. This does not by itself prove that the private key is usable, trusted, or used for a production deployment.

### Cross-check against the VSTO Excel repository

A check of `ducsum/VSTO-excel` explains the likely source of the confusion:

- The Excel repository's root `.gitignore` explicitly ignores `*.pfx`, `*.p12`, `*.key`, `*.pem`, and `*.snk`.
- Its project file still declares `Sum_01_2026_TemporaryKey.pfx` as a non-compiled project item and references it through `ManifestKeyFile`, with manifest signing enabled.
- The Excel repository's audit documentation states that `Sum_01_2026_TemporaryKey.pfx` is not present in the committed file list and that the signing key is expected to be supplied locally.
- At the time of the original audit, the Word repository's `.gitignore` did **not** contain a PFX/key exclusion, and its Git tree confirmed that `WordFontConverterAddin_TemporaryKey.pfx` was committed. A later PR-01 commit adds deny-by-default ignore patterns for signing material.
- The configured certificate thumbprints differ between the two project files. Therefore, the available evidence does **not** establish that the Word PFX is the same certificate/private key previously used by the Excel add-in.

This distinction is important: listing a PFX in a `.csproj` as `<None Include="..."/>` does not make Git ignore it. Git ignore behavior is controlled by `.gitignore` (and repository/index state). A file can be a non-compiled project item and still be tracked by Git.

No certificate is being removed, replaced, or configured as part of this audit update. The owner has indicated that signing is not currently needed for the Word add-in.

## 2. Findings

| ID | Classification | Severity | Evidence | Risk | Proposed action |
|---|---|---:|---|---|---|
| SEC-001 | Confirmed issue | High | Public Word repository Git tree contains `WordFontConverterAddin_TemporaryKey.pfx`; `.csproj` sets `SignManifests=true` and `ManifestKeyFile` to that file | Potential private signing key exposure; actual private-key usability and certificate use are not established. | Keep signing out of the current feature work. Before any future signing/release, establish whether this key was used elsewhere; if it was used beyond disposable local testing, replace/revoke as appropriate. Do not assume it is the Excel key. Any removal/history cleanup requires a separate owner-approved operation. |
| SEC-002 | Confirmed issue | Medium | `ManifestCertificateThumbprint` is committed in project configuration | Hard-couples the build to one certificate and can cause signing failures after key rotation. | When signing becomes necessary, parameterize signing configuration for local/dev/release and document trust installation. Defer until a signing/release task is approved. |
| SEC-003 | Remediated for future files; existing tracked artifact remains | Medium | PR-01 adds `*.pfx`, `*.p12`, `*.key`, `*.pem`, and `*.snk` patterns to the Word `.gitignore`. | New local signing material is protected from accidental addition, but Git continues tracking the existing PFX until it is explicitly removed from the index in a separately approved operation. | Ignore rules added in PR-01. Defer untracking/removal/history cleanup until the owner handles the certificate. |
| SEC-004 | Improvement opportunity | Low | `AssemblyInfo.cs` has blank company/description/product metadata | Release provenance and identification are weak. | Fill metadata and establish versioning before release. |
| SEC-005 | Improvement opportunity | Low | No license or contribution/security policy observed | Public repository reuse and disclosure expectations are unclear. | Decide repository visibility/license and add policy documents if appropriate. |

## 3. Owner decision / deferred action

The owner has confirmed that a temporary signing certificate has been used in the VSTO Excel project, but signing is not currently needed for the Word add-in. The evidence reviewed so far shows different PFX filenames and different configured thumbprints in the two projects; it does not prove whether the underlying certificates or private keys are identical.

No immediate signing change is required for the current Word feature work. Before signing or distribution is reintroduced, confirm whether the Word PFX was copied from another project or generated independently, and whether it was ever used to distribute a Word add-in.

The owner has now requested that signing-material extensions be added to `.gitignore`; this has been done in PR-01. The existing tracked PFX has deliberately not been untracked, deleted, replaced, decoded, or exported. Git ignore rules do not affect files already in the index. History cleanup remains a separate owner-approved operation.

## 4. Other security checks

- No application secrets, passwords, access tokens or API credentials were identified in the reviewed text files.
- The PFX binary was not inspected; no claim is made about password protection or private-key exportability.
- Review the final installer/update channel and trusted publisher model before distribution.
