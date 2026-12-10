# PR17 – Repository Hygiene & Dead Code Audit (Phase 1: Read-Only)

> **Phase 2 note:** Phase 1 was strictly read-only and its original findings below are preserved verbatim. PR #17 Phase 2 implements the approved recommendations from Section 8 (removing the duplicate root test file, removing `Ribbon2.cs`/`Ribbon2.xml`, and updating active documentation) alongside project-scoped Antigravity agent/skill configuration.

**Repository:** `ducsum/VSTO-word`  
**Audit Date:** 2026-12-10  
**Audited Baseline (`origin/main`):** `55a3fe98399799a356f5bb1a3c9d0544fab827ee` (`Merge pull request #16 from ducsum/fix/null-guards-and-diagnostics`)  
**Mode:** Strictly read-only — no existing source, test, `.csproj`, `.resx`, `.agents/`, branch, or stash was modified.

---

## 1. Executive Summary

- **Audit A (Duplicate NUnit Tests):** **VERIFIED** — Both `WordFontConverterAddin.Tests/UnderlineLayoutCalculatorTests.cs` (10 test cases) and `WordFontConverterAddin.Tests/DocumentTitle/UnderlineLayoutCalculatorTests.cs` (38 test cases) are compiled into `WordFontConverterAddin.Tests.dll`. Every scenario in the root-level file is already covered by the `DocumentTitle/` file. Removing the root duplicate is low-risk and eliminates 10 redundant executions and class-name ambiguity.
- **Audit B (`Ribbon2` Dead Code):** **VERIFIED (static) / NOT VERIFIED (live Word runtime)** — `Ribbon2.cs` and `Ribbon2.xml` are unmodified Visual Studio Ribbon (XML) template scaffolding with zero code references outside `.csproj`, no `CreateRibbonExtensibilityObject()` override in `ThisAddIn.cs` or `ThisAddIn.Designer.cs`, and an empty `<group id="MyGroup">`. Classified as **Confirmed unused (static) / requires Word Desktop smoke check after removal**.
- **Audit C (Documentation Review):** **VERIFIED** — Historical point-in-time PR-01–PR-04 audit snapshots under `docs/audit/` should be preserved as historical records (or clearly marked superseded), while active reference/planning docs (`docs/audit/feature-inventory.md`, `docs/audit/refactoring-roadmap.md`, `docs/development/folder-structure.md`, `docs/development/regression-test-matrix.md`, `docs/development/ribbon-icon-design-plan.md`, `docs/development/build-and-test-baseline.md`) are **Outdated / Partially outdated** relative to PR #10–#16.
- **Audit D (Other Hygiene):** **VERIFIED** — No duplicate production `.cs` files exist; three divergent `MM_TO_POINT` constants and 14 unpruned merged branches + 3 preserved stashes exist (out of scope for silent cleanup without explicit approval). `.agents/mcp_config.json` is intentionally tracked and preserved.

---

## 2. Repository Baseline & Workspace State

| Item | Value | Status |
|---|---|---|
| Remote `origin/main` | `55a3fe98399799a356f5bb1a3c9d0544fab827ee` (`Merge pull request #16`) | **VERIFIED** |
| Local `main` | `445b2d466648f46d38de406b7655e6f14ab3d983` (behind `origin/main` by PR #16; not switched in read-only audit) | **VERIFIED** |
| Current checked-out branch | `fix/null-guards-and-diagnostics` at `cf282f0b1b6c9992d719de1a15fe7ff8302698c8` | **VERIFIED** |
| Tree diff (`origin/main` vs `HEAD`) | Empty (`0` files changed — `cf282f0` is the exact tree merged into `origin/main` at `55a3fe9`) | **VERIFIED** |
| Working tree (before creating this audit report) | Clean (`git status --short` returned empty) | **VERIFIED** |
| Pre-existing stashes (preserved untouched) | `stash@{0}` (`vs-ribbon-designer-subtype-before-main-sync`), `stash@{1}` (`wip-pr08-unstaged-test-deletions`), `stash@{2}` (`local-csproj-change-before-pr03`) | **VERIFIED** |
| `.agents/` directory | Tracked: `.agents/mcp_config.json` (intentionally preserved) | **VERIFIED** |
| Build / NUnit run in this phase | Skipped per read-only rule (prior PR #16 baseline: 146/146 PASS Debug & Release) | **NOT VERIFIED** in this phase |

---

## 3. Audit A – Duplicate NUnit Tests

### Evidence (**VERIFIED**)
1. **Both files exist and are compiled:**
   - `WordFontConverterAddin.Tests/UnderlineLayoutCalculatorTests.cs` (66 lines, `namespace WordFontConverterAddin.Tests`, class `UnderlineLayoutCalculatorTests`).
   - `WordFontConverterAddin.Tests/DocumentTitle/UnderlineLayoutCalculatorTests.cs` (189 lines, `namespace WordFontConverterAddin.Tests.DocumentTitle`, class `UnderlineLayoutCalculatorTests`).
   - `WordFontConverterAddin.Tests/WordFontConverterAddin.Tests.csproj` uses `<Project Sdk="Microsoft.NET.Sdk">`, which implicitly includes `**/*.cs`. Both files compile into `WordFontConverterAddin.Tests.dll` and both appear in `TestResults/word-addin-tests.trx`.
2. **Case-by-case coverage comparison:**

| Root `UnderlineLayoutCalculatorTests.cs` Test | Equivalent in `DocumentTitle/UnderlineLayoutCalculatorTests.cs` | Verdict |
|---|---|---|
| `CalculateLineWidth_InvalidGeometry_ReturnsZero` (6 cases: `0` text, `0` cell, `NaN` text, `+Inf` cell, `0` fraction, `0` adjustment) | `CalculateLineWidth_InvalidGeometryReturnsZero` (7 cases: all 6 + `+Inf` text) | **100% covered** |
| `CalculateLineWidth_ClampsToUsableCellWidth` (`200`, `120`, `1`, `1` → `120`) | `CalculateLineWidth_ReturnsWidthWithinCell` (`180`, `150`, `1`, `1.22` → `150`) | **100% covered** |
| `CalculateLineWidth_AppliesRequestedFraction` (`150`, `200`, `2/3`, `1` → `100`) | `CalculateLineWidth_ReturnsWidthWithinCell` (`180`, `150`, `2/3`, `1` → `120`) | **100% covered** |
| `CalculateLineWidth_InsetShortensBothEndsByRequestedAmount` (`200`, `250`, `1`, `1`, `7.086614` → `185.82677`) | `CalculateLineWidth_InsetShortensBothEndsByRequestedAmount` (`200`, `250`, `1`, `1`, `7.0866` → `185.8268`) | **100% covered** |
| `CalculateLineWidth_ReturnsZeroWhenInsetsConsumeLine` (`10`, `100`, `1`, `1`, `5` → `0`) | `CalculateLineWidth_ReturnsZeroWhenInsetsConsumeTheLine` (`10`, `100`, `1`, `1`, `5` → `0`) | **100% covered** |
| *(Not present in root)* | `CalculateLineWidth_ClampsFractionAboveOne`, `CalculateLineWidth_RejectsOverflowToInfinity`, `TryCalculateRangeWidthFromPositions_*` (12 cases), `ConvertScreenPixelsToPoints_*` (14 cases) | **Only in `DocumentTitle/`** |

3. **References elsewhere:** Repository-wide tracked search found zero references to either test class outside their own declarations.

### **RECOMMENDATION**
- **Retain:** `WordFontConverterAddin.Tests/DocumentTitle/UnderlineLayoutCalculatorTests.cs` (matches folder convention `Tests/<Feature>/` and contains all PR #11 multi-monitor/DPI/zoom/position tests).
- **Remove in PR #17:** `WordFontConverterAddin.Tests/UnderlineLayoutCalculatorTests.cs`. Expected NUnit count after removal: `146 - 10 = 136` tests, with zero coverage loss.

---

## 4. Audit B – Ribbon2 Dead Code

### Evidence (**VERIFIED** statically)
1. **Files present:**
   - `WordFontConverterAddin/Ribbon2.cs` (83 lines): unmodified Visual Studio Ribbon (XML) template with `// TODO: Follow these steps to enable the Ribbon (XML) item` and commented-out `CreateRibbonExtensibilityObject()`.
   - `WordFontConverterAddin/Ribbon2.xml` (13 lines): empty template `<tab idMso="TabAddIns"><group id="MyGroup" label="My Group"></group></tab>`.
2. **Project registrations (`WordFontConverterAddin/WordFontConverterAddin.csproj`):**
   - Line 238: `<Compile Include="Ribbon2.cs" />`
   - Line 252: `<EmbeddedResource Include="Ribbon2.xml" />`
3. **Repository-wide search (`Ribbon2`, `CreateRibbonExtensibilityObject`, `MyGroup`, `Ribbon_Load`) across all tracked files:**
   - Zero occurrences in `ThisAddIn.cs`, `ThisAddIn.Designer.cs`, `ThisAddIn.Designer.xml`, `Ribbon1.cs`, `Ribbon1.Designer.cs`, `Ribbon1.resx`, or any helper.
   - `ThisAddIn.Designer.cs` only wires `ThisRibbonCollection` (`Ribbon1`, Ribbon Designer model) via `_factory.GetRibbonFactory()`.
   - Only non-self occurrences are historical audit docs (`docs/audit/*`, `docs/development/*`) noting `Ribbon2` as suspected template residue.

### File Classification

| File | Classification | Basis |
|---|---|---|
| `WordFontConverterAddin/Ribbon1.cs` | **Confirmed active** | Wired in `Ribbon1.Designer.cs` & `ThisRibbonCollection` (**VERIFIED** statically) |
| `WordFontConverterAddin/Ribbon1.Designer.cs` | **Confirmed active** | Declares all 31 Ribbon controls (**VERIFIED** statically) |
| `WordFontConverterAddin/Ribbon1.resx` | **Confirmed active** | Embedded button images loaded by `Ribbon1.Designer.cs` (**VERIFIED** statically) |
| `WordFontConverterAddin/Ribbon2.cs` | **Confirmed unused (static) / Requires runtime smoke check** | Unmodified VS template; no `CreateRibbonExtensibilityObject()` override anywhere in repo (**VERIFIED** statically; Word runtime load **NOT VERIFIED** statically) |
| `WordFontConverterAddin/Ribbon2.xml` | **Confirmed unused (static) / Requires runtime smoke check** | Empty `MyGroup` XML referenced only by `Ribbon2.GetCustomUI()` (**VERIFIED** statically; Word runtime load **NOT VERIFIED** statically) |

### **RECOMMENDATION**
- Remove `Ribbon2.cs` and `Ribbon2.xml` (and their two entries in `WordFontConverterAddin.csproj`) in PR #17, then run a manual Word Desktop smoke check confirming the `Sum_coder` Ribbon tab loads cleanly with all 31 buttons and no Office startup warnings.

---

## 5. Audit C – Documentation Review

| File | Current Status | Evidence (**VERIFIED**) | Recommended Action |
|---|---|---|---|
| `docs/audit/architecture-audit.md` | **Outdated** (historical snapshot) | Audited at `ba5928a` (2026-12-03); describes "six static helper files" before `Features/`, `NoiNhan/`, `ActiveDocumentGuard`, `.agents/`. | **Keep** (add 1-line historical snapshot header) |
| `docs/audit/code-quality-audit.md` | **Outdated** (historical snapshot) | Audited at `ba5928a`; lists CQ-001 (`Array.IndexOf` in `Ribbon1.cs`), CQ-002, CQ-003 already addressed in later PRs. | **Keep** (mark historical PR-01 snapshot) |
| `docs/audit/com-interop-audit.md` | **Partially outdated** (historical snapshot) | Predates PR #4, #11–#14, #16 COM hardening; general COM rules remain valid. | **Keep** (mark historical snapshot) |
| `docs/audit/com-lifetime-hardening.md` | **Accurate** (PR-04 record) | Scoped record of PR-04 fixes. | **Keep** |
| `docs/audit/error-handling-diagnostics.md` | **Partially outdated** (PR-03 record) | Scoped to PR-03; does not reflect PR #16 (`StyleBCTKHelper`, `Ribbon1`, `ActiveDocumentGuard`). | **Keep** (historical PR-03 record) or cross-link PR #16 |
| `docs/audit/feature-inventory.md` | **Outdated** | Missing `btnTieuDeDonVi`, `btnNoiNhan`, `btnCreateToc`, PR #11–#16 behavior (two-line unit title, multi-monitor underline, StyleBCTK pagination & 9-level alignment, `Nơi nhận` with `M`). | **Update** in PR #17 |
| `docs/audit/performance-audit.md` | **Partially outdated** (historical snapshot) | Lists `PERF-001` (`TCVN3ToUnicode` in `Ribbon1.cs`) and `PERF-002`, already extracted/deduplicated. | **Keep** (mark historical snapshot) |
| `docs/audit/refactoring-roadmap.md` | **Outdated** | Still lists PR-08 2.5 mm inset (superseded by PR #9/#11/#13), PR-03/04/11 as open roadmap items, and omits PR #10–#16. | **Update** or mark superseded by post-PR15 roadmap |
| `docs/audit/security-audit.md` | **Accurate** | `WordFontConverterAddin_TemporaryKey.pfx` is still tracked in repo; security context remains valid. | **Keep** |
| `docs/development/automated-test-strategy.md` | **Partially outdated** | Core two-stage model is accurate; should note current 136/146 test baseline and linked pure specs (`DiagnosticLogger`, `NoiNhanSpec`, etc.). | **Update** in PR #17 |
| `docs/development/build-and-test-baseline.md` | **Partially outdated** | Build prerequisites and no-CI rule remain accurate; test baseline count/inventory predates PR #10–#16. | **Update** in PR #17 |
| `docs/development/folder-structure.md` | **Outdated** | Lists only 4 moved helpers; omits `Features/NoiNhan/`, `Features/TextConversion/`, `Features/Typography/`, `DocumentTitleHeaderSpec`, `StyleBCTKMultilevelLayout`, `StyleBCTKPaginationOptions`, `Helper/ActiveDocumentGuard.cs`, `.agents/mcp_config.json`; contains duplicated sentence on line 14. | **Update** in PR #17 |
| `docs/development/implementation-and-folder-architecture-plan.md` | **Partially outdated** (historical plan) | Written on PR-01 branch; describes old failure `"Value does not fall within the expected range."` already fixed. | **Keep** (mark historical plan) |
| `docs/development/regression-test-matrix.md` | **Outdated** | Missing scenarios for `Tiêu đề đơn vị`, `Nơi nhận` (`M` + selection replacement), multi-monitor underline, StyleBCTK pagination + 9-level alignment, and no-document warnings (PR #16). | **Update** in PR #17 |
| `docs/development/ribbon-icon-design-plan.md` | **Outdated** | Claims "28 buttons in `Ribbon1.Designer.cs`"; actual count is **31 buttons** (`+btnTieuDeDonVi`, `+btnNoiNhan`, `+btnCreateToc`). | **Update** button count or mark historical draft |
| `resource/ribbon-icons/README.md` | **Accurate** | Describes editable SVG concept assets accurately. | **Keep** |

---

## 6. Audit D – Other Hygiene Findings

1. **No duplicate production source files (**VERIFIED**):** All 18 production `.cs` files under `WordFontConverterAddin/` are unique and registered in `WordFontConverterAddin.csproj`.
2. **Divergent `MM_TO_POINT` constants (**VERIFIED**):** `MeasurementConverter.MM_TO_POINT` (`2.83465f`), `TieuDeHelper.MM_TO_POINT` (`2.83464575f`), and `StyleBCTKHelper.MM_TO_POINT` (`72f / 25.4f`). **RECOMMENDATION:** Defer to a separate refactor PR — do not mix into PR #17 hygiene.
3. **Merged branches & old stashes (**VERIFIED**):** 14 historical/merged branches and 3 local stashes exist. **RECOMMENDATION:** Do not delete automatically; require explicit owner decision outside PR #17.
4. **`.agents/mcp_config.json` (**VERIFIED**):** Intentionally tracked and portable; preserve untouched.

---

## 7. Risk Assessment

| Proposed PR #17 Action | Risk | Mitigation |
|---|---|---|
| Delete root `WordFontConverterAddin.Tests/UnderlineLayoutCalculatorTests.cs` | **Very Low** | All 10 cases verified covered in `DocumentTitle/UnderlineLayoutCalculatorTests.cs`; run Debug/Release NUnit to confirm 136/136 PASS. |
| Remove `Ribbon2.cs`, `Ribbon2.xml`, and 2 `.csproj` entries | **Low** | Statically confirmed unreferenced; verify Debug/Release MSBuild (0 warnings/0 errors) + Word Desktop Ribbon load smoke test. |
| Update active `docs/` (`feature-inventory.md`, `folder-structure.md`, `regression-test-matrix.md`, `build-and-test-baseline.md`, `automated-test-strategy.md`) | **Very Low** | Documentation-only; zero runtime impact. |

---

## 8. Recommended Implementation Scope for PR #17

1. **Synchronize local `main`** to `origin/main` (`55a3fe9`) via fast-forward and create branch `chore/pr17-hygiene-and-docs` from `main`.
2. **Audit A:** Remove duplicate `WordFontConverterAddin.Tests/UnderlineLayoutCalculatorTests.cs`.
3. **Audit B:** Remove unused `WordFontConverterAddin/Ribbon2.cs`, `WordFontConverterAddin/Ribbon2.xml`, and their 2 entries in `WordFontConverterAddin.csproj`.
4. **Audit C:** Update the 5 active reference docs (`docs/audit/feature-inventory.md`, `docs/development/folder-structure.md`, `docs/development/regression-test-matrix.md`, `docs/development/build-and-test-baseline.md`, `docs/development/automated-test-strategy.md`) and add concise historical-snapshot notes to PR-01–PR-04 audit snapshots without deleting them.
5. **Validate:** Debug & Release MSBuild (0 warnings/0 errors) + Debug & Release NUnit (expected 136/136 PASS).

*(Explicitly out of scope for PR #17: business logic, formatting, `MM_TO_POINT` refactoring, `Ribbon1.cs` extraction, branch/stash deletion, `.agents/` changes.)*

---

## 9. Items Requiring Manual Verification

1. **Word Desktop Ribbon startup smoke test** after removing `Ribbon2.cs` / `Ribbon2.xml`: launch Word Desktop, confirm `Sum_coder` tab renders all 31 buttons cleanly with no VSTO load errors.
2. **PR #16 no-document guard smoke test** (if not already completed on `main` `55a3fe9`): confirm closing all documents and clicking `Tiêu đề`, `Tiêu đề đơn vị`, `StyleBCTK`, `A4 đứng/ngang`, and `Tạo / cập nhật` shows the Vietnamese warning without exceptions.

---

## 10. Read-Only Confirmation

**VERIFIED:** No existing source file, test file, `.csproj`, `.resx`, Ribbon designer file, `.agents/` file, `.gitignore`, Git branch, or Git stash was modified, deleted, or committed during this Phase 1 audit. The only file written is this requested audit report (`docs/audits/PR17_REPOSITORY_HYGIENE_AUDIT.md`).
