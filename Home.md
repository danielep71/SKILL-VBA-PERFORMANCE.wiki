# ⚡ VBA Performance — measured recommendations

![Evidence](https://img.shields.io/badge/evidence-measured-2ea44f?style=flat-square)
![Excel](https://img.shields.io/badge/Excel_365-64--bit-217346?style=flat-square&logo=microsoftexcel&logoColor=white)
![Runs](https://img.shields.io/badge/benchmark_runs-A%E2%80%93M-0969da?style=flat-square)
![Method](https://img.shields.io/badge/method-median_of_5%2C_ABAB-6f42c1?style=flat-square)
![Cross-check](https://img.shields.io/badge/cross--checked-VBA_Performance_Manager-8250df?style=flat-square)
![Release](https://img.shields.io/badge/matches_release-v1.1.0-6f42c1?style=flat-square)

Advice about VBA speed is easy to find and hard to trust: much of it was written
for Visual Basic 6 on 32-bit Windows. These pages keep what was **timed on
current Excel**, explain the traps that change results while optimizing, and
list the rules of the `vba-performance` skill with their measurement status:
📏 measured, or 🧪 still to be measured.

## 🚀 Start here

| I want to | Go to |
| --- | --- |
| Install the skill and run the checker | [Quick start in the README](https://github.com/danielep71/SKILL-VBA-PERFORMANCE#quick-start) |
| Understand a checker finding | [Skill Rules](Skill-Rules) |
| Speed up a slow macro by hand | The cost table below, then the page it names |
| Optimize without changing results | [Correctness Traps](Correctness-Traps) |
| Repeat or extend a measurement | [Measurement Method](Measurement-Method) |

## 🧭 How to read the pages

| Glyph | Meaning |
| --- | --- |
| 🔴 | Costs seconds or more over 100,000 calls or loop passes: fix first |
| 🟠 | Costs tenths of a second over 100,000: worth fixing in hot loops |
| 🟢 | Nanoseconds: change only for clarity |
| ✅ / ❌ | Recommended form / form to avoid |
| ⚠️ | Correctness trap: the faster form can change results or Excel's state |
| 📏 | Measured on Excel 365 64-bit |
| 🧪 | Not yet measured: treat the figure as an estimate |

Figures are medians on one Windows desktop (run K also on a second one). Rely on **ratios** more than on
absolute times, and quote two significant figures. See
[Measurement Method](Measurement-Method).

## 🏆 The costs that matter most

| | Pattern | Measured cost | Fix | Page |
| --- | --- | --- | --- | --- |
| 🔴 | Writing cells while the workbook holds volatile cells | 5-5.6 ms per write for 500 volatile UDF cells (103x non-volatile) | Drop `Application.Volatile`; calculation manual, one `Calculate` | [Working with Excel](Working-with-Excel) |
| 🔴 | Large array passed `ByVal ... As Variant` | 3.4 ms per call (26,000x `ByRef`) | `ByRef` | [Passing Data](Passing-Data) |
| 🔴 | `Debug.Print` on every pass | 0.45-1.8 ms per line with the editor open (10,700-24,000x) | Behind a `Const` debug flag, or every 1,000 passes | [Working with Excel](Working-with-Excel) |
| 🔴 | Linear search once per row | 650 us per search in 100,000 values (1,100x binary search) | Binary search or `Dictionary` | [Searching, Sorting and Collections](Searching-Sorting-and-Collections) |
| 🔴 | `col(i)` in `For i = 1 To col.Count` | 27 us per read at 20,000 items (520x `For Each`) | `For Each` | [Searching, Sorting and Collections](Searching-Sorting-and-Collections) |
| 🔴 | Nested loops comparing every pair | 0.12 s at 5,000 items, quadratic (19x a `Dictionary`) | One `Dictionary` pass | [Searching, Sorting and Collections](Searching-Sorting-and-Collections) |
| 🔴 | `DoEvents` on every pass | 46 us per call (1,700x) | Every 1,000 passes | [Working with Excel](Working-with-Excel) |
| 🔴 | `S = S & X` in a loop | 11x a buffer at 10,000 pieces, 35x at 30,000 | `Join` or a `Mid$` buffer | [Strings](Strings) |
| 🔴 | `ADODB.Stream` `ReadText` of a large UTF-8 file | 11.3 s for 10 MB (700x `MultiByteToWideChar`) | `Get` + one API call | [Files and CSV](Files-and-CSV) |
| 🔴 | `Select` + `ActiveCell` with `ScreenUpdating` on | 1.6 ms per cell (55x a direct write) | Write through the range; screen off | [Working with Excel](Working-with-Excel) |
| 🔴 | Deleting rows in a loop | 0.86 ms per row (152x an array rebuild; a `Union` was 3.5x slower still) | Rebuild the kept rows in an array (a block of values), or sort and delete one block | [Working with Excel](Working-with-Excel) |
| 🔴 | Writing cells that formulas depend on, no guard | 0.62 ms per write (17.5x with the three guards off, 350x one block write) | Calculation manual first, then screen and events | [Working with Excel](Working-with-Excel) |
| 🔴 | `Range.Find` per lookup | 0.57 ms per call at 1,000 rows, 58 ms at 100,000 (46-106x `VLookup`) | `Match(k, keys, 1)` on sorted keys, binary search, or a `Dictionary` | [Working with Excel](Working-with-Excel) |
| 🔴 | `CreateObject("Scripting.Dictionary")` on every pass | 0.4 ms per creation (130-220x one reused) | Create it once, `RemoveAll` on each pass | [Calls, Classes and Binding](Calls-Classes-and-Binding) |
| 🔴 | `UsedRange` in a loop condition | 0.21 ms per pass (7,200-10,600x a local copy) | Read the last row once | [Working with Excel](Working-with-Excel) |
| 🔴 | Formatting cells one at a time | 184 us per cell (595x one call on the block) | Format the block once | [Working with Excel](Working-with-Excel) |
| 🔴 | The status bar set on every pass | 62-72 us per update (980-1,500x) | Every 1,000 passes | [Working with Excel](Working-with-Excel) |
| 🔴 | Reading and writing cells one at a time | 31 us per row (42-46x one block, at any size) | One `.Value2` read and one write | [Working with Excel](Working-with-Excel) |
| 🔴 | `Evaluate` or `[A1]` per row | 30 us per call (260-290x VBA) | Read once; one `Evaluate` over the block | [Working with Excel](Working-with-Excel) |
| 🔴 | Exact `VLookup` / `Match` per row | 12 us per lookup at 1,000 rows, 0.55 ms at 100,000 | Sorted keys: `Match(k, keys, 1)`; above 250 lookups: a `Dictionary` | [Working with Excel](Working-with-Excel) |
| 🟠 | `FileSystemObject` created on every pass | 7-10 us more per pass than one reused (6-10x) | Create it once | [Calls, Classes and Binding](Calls-Classes-and-Binding) |
| 🟠 | `End(xlUp)` in a loop condition | 7 us per pass (230-360x a local copy) | Read the last row once | [Working with Excel](Working-with-Excel) |
| 🟠 | `WorksheetFunction` in a loop | 2.2 us per call (25-32x VBA) | Compute in VBA | [Working with Excel](Working-with-Excel) |
| 🟠 | Calls through `As Object` | 1.4-1.6 us per call (19x typed) | Declare the type | [Calls, Classes and Binding](Calls-Classes-and-Binding) |
| 🟠 | Any `Declare` API call | 1.7 us per call (42x a VBA call) | Keep out of hot loops | [Windows API on 64-bit Office](Windows-API-on-64-bit-Office) |
| 🟠 | `RegExp` created per call | 3.6 us per creation (61x `Like`) | Create once, or `Like` / `InStr` | [Strings](Strings) |

> [!TIP]
> The pattern behind every result: VBA time goes into **copying large data**,
> **algorithms that grow with the square of the data**, **yielding to
> Windows**, and **crossing into Excel, COM objects or the Windows API** (about
> 1-3 us per call; a line in the Immediate window 0.5-1.8 ms, a new
> `Scripting.Dictionary` 0.4 ms). Variants, `Static`, `ParamArray`, `IIf`,
> `ReDim Preserve` per item and plain call overhead cost nanoseconds to a
> fraction of a microsecond; they matter only in loops of millions.

## 📚 Pages

| Topic | What it covers |
| --- | --- |
| 📏 [Measurement Method](Measurement-Method) | How every figure was obtained, how far to trust it, how to repeat a run |
| 📊 [Working with Excel](Working-with-Excel) | `WorksheetFunction`, `DoEvents`, progress output and loop conditions, cells and formatting, row deletes, lookups, `Evaluate`, calculation, volatile functions, Excel state |
| 📦 [Passing Data](Passing-Data) | `ByVal` and `ByRef` for arrays, strings, objects and class fields |
| 🔤 [Strings](Strings) | Concatenation, scanning, `Like` against `RegExp`, number parsing |
| 🔢 [Numbers and Dates](Numbers-and-Dates) | Date functions, rounding, division, precision, powers |
| 🔍 [Searching, Sorting and Collections](Searching-Sorting-and-Collections) | Search, lookups, `Collection` against `Dictionary`, sorting, growing arrays |
| 🧩 [Calls, Classes and Binding](Calls-Classes-and-Binding) | Call cost, `IIf`, late and early binding, objects created in a loop, class traps, memory leaks |
| 📄 [Files and CSV](Files-and-CSV) | Reading text files, UTF-8, CSV import and export |
| 🪟 [Windows API on 64-bit Office](Windows-API-on-64-bit-Office) | `Declare` cost, `CopyMemory`, waiting for processes, 64-bit rules |
| ⚠️ [Correctness Traps](Correctness-Traps) | Every trap in one list |
| 🧰 [Skill Rules](Skill-Rules) | The checker rules `PERF001`-`PERF042` and the skill's fix patterns, each marked 📏 measured or 🧪 to measure |

## 🔗 Sources

- Raw results and benchmark modules: [`docs/benchmarks/`](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/tree/main/docs/benchmarks)
- Running record with every figure: [`docs/RECOMMENDATIONS.md`](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/blob/main/docs/RECOMMENDATIONS.md)
- Release: these pages match the rules and severities of release `v1.1.0`
  (`PERF001`-`PERF042`); see the
  [releases](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/releases) for what changed since.
- Part of the tips measured come from Francesco Balena, *I trucchi di Visual
  Basic 6* (chapters 1-4, 9-11 and 15); the rest from the skill's own rules and
  from reviews of real VBA projects.
