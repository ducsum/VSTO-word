# Performance Audit

> **Historical snapshot (PR-01):** Preserved as the original performance inventory; `Tcvn3Converter` extraction and shared formatting orchestration have since been merged.

## 1. Current evidence

No performance measurements, profiling traces, representative benchmark documents, or Word runtime tests were available. Therefore this report does **not** claim a measured bottleneck or quantified speedup opportunity.

The main likely cost center is Word Object Model / COM boundary traffic rather than raw C# arithmetic. This is a hypothesis to measure, not a confirmed bottleneck.

## 2. Findings and opportunities

| ID | Classification | Severity | Evidence | Potential impact | Proposed validation / action |
|---|---|---:|---|---|---|
| PERF-001 | Improvement opportunity | Medium | `Ribbon1.cs`: `TCVN3ToUnicode` uses `Array.IndexOf` for each input character | Repeated linear scans over a small mapping table; avoidable CPU work on large selections, though COM text read/write likely dominates. | Extract immutable char lookup and benchmark pure conversion separately. PR-05 |
| PERF-002 | Confirmed issue | Medium | `Ribbon1.cs`: three repeated selection/ShapeRange workflows for B&W, Times 13, Times 14 | Duplicated COM reads and repeated boilerplate increase maintenance cost; no runtime impact quantified. | Consolidate orchestration and capture Range/Shape references once where safe. PR-06/10 |
| PERF-003 | Improvement opportunity | Medium | `StyleBCTKHelper.cs`: multiple style/list/section/field operations in one command | A large number of sequential COM calls is inherent to configuring Word styles; possible opportunities to reduce repeated property access. | Profile on representative documents; optimize only hot paths. PR-10 |
| PERF-004 | Improvement opportunity | Medium | `TieuDeHelper.cs`: `AddUnderlineShape` calls `Window.GetPoint`, reads DPI and creates Shapes | Screen geometry and shape placement may be expensive and display/DPI-sensitive. | Benchmark and test at multiple display scales; consider a more stable layout approach only if output remains identical. PR-10 |
| PERF-005 | Potential issue | Low | `Ribbon1.cs`: `Console.WriteLine` in Times 13 handler | Unnecessary diagnostic output; negligible performance impact but indicates debug residue. | Remove in cleanup PR. PR-09 |
| PERF-006 | Improvement opportunity | Medium | Multiple methods set `Application.ScreenUpdating` and cursor state independently | Existing handlers restore state in finally in several paths, but duplicated implementations can diverge. | Introduce a narrowly scoped operation-state helper only after checking nested/re-entrant behavior. PR-06/10 |

## 3. Benchmark design

Use the same machine, Office build, document copies and operation settings for baseline and candidate builds.

| Scenario | Document profile | Metrics |
|---|---|---|
| Font conversion | 1, 10, 50 pages; mixed TCVN3 and Unicode | elapsed time; converted character count; output equivalence |
| Font formatting | 1, 10, 50 pages; plain text, tables, text boxes | elapsed time; skipped range count; formatting equivalence |
| Style BCTK | New and previously formatted docs; 1 and multiple sections | elapsed time; resulting styles/list definitions; numbering correctness |
| Title generator | Blank doc and document with existing content | elapsed time; table/shape count; visual and layout correctness |
| Caption | Figure/table; chapters; existing captions | elapsed time; sequence field correctness; style/placement |
| Repeated use | 20+ repeated actions and open/close cycles | latency trend; process memory trend; Word responsiveness |

Record warm-up separately from measured runs. Do not use a single stopwatch result as proof.

## 4. Optimization guardrails

- Word COM operations must remain on Word's main STA thread.
- Do not parallelize Word Interop.
- Prefer one well-defined Range operation over repeated Selection movement when behavior is equivalent.
- Batch formatting only when Word's object model supports it and the resulting document is byte/structure/visual equivalent for the relevant feature.
- Restore `ScreenUpdating`, cursor and any application-wide setting in `finally`.
- Avoid premature caching of COM objects.
- Do not trade correctness of numbering, fields, section setup or table layout for speed.
## 5. Project Owner direction: preserve button behavior; optimize execution only

The Project Owner confirms that the current business logic and visible results of the existing Ribbon buttons are correct. Future optimization must therefore be behavior-preserving: do not reinterpret the command, alter its scope, change formatting defaults, move insertion points, or simplify document structures merely to reduce code or COM calls.

### Optimization notes for future work

1. **Establish a baseline first.** Record elapsed time and document output on the same Word build, machine, and representative DOCX before and after a change. Include repeated runs, not only a single click.
2. **Reduce COM round trips, not business operations.** Reuse a locally acquired Range, ParagraphFormat, Font, PageSetup, collection, or other wrapper within one operation when safe; avoid repeatedly traversing the same property chain. Do not cache Word COM objects across button invocations.
3. **Batch equivalent formatting.** Apply formatting once to the broadest range that is semantically correct. Do not widen a range if it changes mixed formatting, table-cell alignment, selection semantics, or content outside the intended target.
4. **Prefer Range over Selection only after equivalence is proven.** Preserve the exact current insertion point, selected-text handling, cursor destination, and behavior with collapsed/non-empty selections.
5. **Keep Word Interop on the main STA thread.** No parallel tasks, background COM calls, or asynchronous access to live Word objects.
6. **Preserve application state.** Any temporary ScreenUpdating, cursor, or other application-wide state change must restore the previous value in finally, including exceptional exits and nested operations.
7. **Make COM ownership explicit.** Release only wrappers acquired and owned locally by the operation. Do not release shared Application/Selection objects or use blanket FinalReleaseComObject. Keep each cleanup scope narrow and deterministic.
8. **Do not optimize by swallowing failures.** Optional unsupported object operations may be skipped only when explicitly identified; count/report skipped items. Unexpected COM failures must reach the command's contextual error handler.
9. **Keep visual and structural regression evidence.** For formatting/layout buttons compare DOCX structure and screenshots; for numbering/fields verify field codes, numbering definitions, and refreshed results.
10. **Prioritize measured hot paths.** Candidate areas already identified are repeated ShapeRange workflows for B&W/Times 13/14, Style BCTK's repeated style/list/section calls, and title Shape geometry. Treat them as hypotheses until measured.

### Acceptance rule

A performance change is accepted only when the owner-approved button behavior is unchanged and the same test document produces equivalent content, styles, numbering, layout, and cursor/selection result. A faster operation with a behavioral difference is a regression, not an optimization.
