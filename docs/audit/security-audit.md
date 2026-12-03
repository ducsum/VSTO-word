# Security and Signing Audit

## 1. Critical context

The repository was **public** at audit time. The project tracks `WordFontConverterAddin/WordFontConverterAddin_TemporaryKey.pfx` and the project file references that file as `ManifestKeyFile`, with `SignManifests=true`.

The PFX bytes were not decoded and no password/private-key usability test was performed. However, a PFX is a container that can include a private key. Publishing it in a public repository is a **confirmed exposure of a potentially sensitive signing artifact**. Whether it is only a disposable self-signed test certificate or a certificate trusted/used elsewhere must be established immediately.

**Do not reuse this certificate for production signing.** If it is used anywhere beyond this sample project, treat it as compromised and replace/revoke according to the certificate issuer and deployment trust model. Removing the file in a future commit does not erase it from Git history or existing clones.

## 2. Findings

| ID | Classification | Severity | Evidence | Risk | Proposed action |
|---|---|---:|---|---|---|
| SEC-001 | Confirmed issue | High | Public repository contains `WordFontConverterAddin_TemporaryKey.pfx`; `.csproj` sets `SignManifests=true` and `ManifestKeyFile` to that file | Potential private signing key exposure; anyone able to retrieve it may be able to use the key if password protection is absent/weak or known. | Project Owner should decide whether certificate is disposable. Generate a new signing certificate; keep private key outside source control or in protected secret storage; update signing configuration in a separate approved PR. Consider history rewrite only after assessing clone/fork impact. |
| SEC-002 | Confirmed issue | Medium | `ManifestCertificateThumbprint` is committed in project configuration | Thumbprint itself is not a private key, but hard-couples build to one certificate and can cause build/signing failures after key rotation. | Parameterize signing configuration for local/dev/release and document trust installation. PR-02/15 |
| SEC-003 | Improvement opportunity | Medium | `.gitignore` excludes build/temp files but has no explicit PFX/P12/private-key policy | Future signing artifacts may be accidentally committed. | Add a deny-by-default rule for signing material with explicit, documented exception only if required. PR-02 |
| SEC-004 | Improvement opportunity | Low | `AssemblyInfo.cs` has blank company/description/product metadata | Release provenance and identification are weak. | Fill metadata and establish versioning before release. PR-15 |
| SEC-005 | Improvement opportunity | Low | No license or contribution/security policy observed | Public repository reuse and disclosure expectations are unclear. | Decide repository visibility/license and add policy documents if appropriate. PR-15 |

## 3. Immediate containment decision (owner action)

Before feature refactoring:
1. Confirm whether the PFX is only a temporary, disposable Visual Studio test key.
2. Confirm whether the same certificate/private key has ever been used for a distributed add-in, trusted publisher deployment, or another project.
3. If it has been used beyond disposable local testing, stop using it and rotate/revoke as appropriate.
4. Create a replacement certificate for the intended signing model.
5. Decide whether Git history needs sanitization. This is a separate operation and must be coordinated because it rewrites commit IDs and affects clones/forks.

This audit intentionally does not delete or alter the key because the task is AUDIT ONLY.

## 4. Other security checks

- No application secrets, passwords, access tokens or API credentials were identified in the reviewed text files.
- The PFX binary was not inspected; no claim is made about whether it is password-protected or whether it contains an exportable private key.
- Review the final installer/update channel and trusted publisher model before distribution.
