# Performance Audit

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
