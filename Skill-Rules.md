# 🧰 Skill Rules

![Rules](https://img.shields.io/badge/checker_rules-PERF001%E2%80%93PERF042-0969da?style=flat-square)
![Measured](https://img.shields.io/badge/measured-37_of_42-2ea44f?style=flat-square)
![To measure](https://img.shields.io/badge/to_measure-0_of_42-2ea44f?style=flat-square)
![Correctness](https://img.shields.io/badge/correctness_only-5-d73a49?style=flat-square)

These pages match release `v1.1.0`: 42 rules, severities as in the checker's
`--list-rules`. The `vba-performance` skill finds slow patterns with a static checker
(`check_vba_perf.py`) and fixes them with the patterns in
`references/patterns.md`. This page lists every rule with its measurement
status: 📏 timed on Excel 365 64-bit (see the linked page), or 🧪 recommended
from experience and **still to be measured**. 🧪 figures are the skill's
estimates, not measurements.

## 🗂️ On this page

- [📋 All rules at a glance](#-all-rules-at-a-glance)
- [🔬 Rules in detail](#-rules-in-detail)
  - [📏 `PERF002` — reading, writing and formatting cells one at a time](#-perf002--reading-writing-and-formatting-cells-one-at-a-time)
  - [📏 `PERF001` / `PERF006` — `Select`, `Activate` and the clipboard](#-perf001--perf006--select-activate-and-the-clipboard)
  - [📏 `PERF005` — deleting rows in a loop](#-perf005--deleting-rows-in-a-loop)
  - [📏 `PERF007` — lookups against a table, per row](#-perf007--lookups-against-a-table-per-row)
  - [📏 `PERF012` — whole columns](#-perf012--whole-columns)
  - [📏 `PERF008` / `PERF010` — `Evaluate`, `Calculate`](#-perf008--perf010--evaluate-calculate)
  - [📏 `PERF013` — volatile UDFs](#-perf013--volatile-udfs)
  - [📏 `PERF021` — sheet writes without the state guards](#-perf021--sheet-writes-without-the-state-guards)
  - [📏 `PERF004` — `ReDim Preserve` inside a loop](#-perf004--redim-preserve-inside-a-loop)
  - [📏 `PERF025` — a large array passed `ByVal`](#-perf025--a-large-array-passed-byval)
  - [📏 `PERF020` / `PERF024` / `PERF018` — output, loop conditions and `IIf`](#-perf020--perf024--perf018--output-loop-conditions-and-iif)
- [🗺️ Measurement plan](#-measurement-plan)

## 📋 All rules at a glance

### 📊 Workbook interaction

| Rule | Severity | Pattern | Status |
| --- | --- | --- | --- |
| `PERF001` | MEDIUM (HIGH in a loop); `Selection` / `ActiveCell` reads LOW (MEDIUM in a loop) | `.Select` / `.Activate`; `Selection` / `ActiveCell` reads | 📏 2.5x; 55x with `ScreenUpdating` on ([Working with Excel](Working-with-Excel)) |
| `PERF002` | HIGH | `Range` / `Cells` / `.Value` / `.Font` ... inside a loop | 📏 31 us per row, 42-46x at any size; formatting per cell 595x ([Working with Excel](Working-with-Excel)) |
| `PERF005` | HIGH | Rows or cells deleted or inserted inside a loop | 📏 0.86 ms per delete, 152x an array rebuild; `Union` no fix ([Working with Excel](Working-with-Excel)) |
| `PERF006` | LOW (HIGH in a loop) | `.Copy` / `.Paste` / `.PasteSpecial` (clipboard) | 📏 no speed cost (1.0-1.55x); side effects only ([Working with Excel](Working-with-Excel)) |
| `PERF007` | HIGH; any other `WorksheetFunction` call MEDIUM | `VLookup` / `Match` / `CountIf` / `.Find` inside a loop | 📏 `VLookup` 12 us to 0.55 ms per lookup with table size; `Find` 46-106x `VLookup`; other `WorksheetFunction` calls 2.2 us, 25-32x VBA ([Working with Excel](Working-with-Excel)) |
| `PERF008` | HIGH | `Evaluate` / `[A1]` inside a loop | 📏 30 us per call, 260-290x VBA ([Working with Excel](Working-with-Excel)) |
| `PERF010` | HIGH | `Calculate` inside a loop | 📏 11x once after the loop; 137x one block write ([Working with Excel](Working-with-Excel)) |
| `PERF012` | MEDIUM | Whole column or row (`Range("A:A")`, `.EntireColumn.Value`) | 📏 43x to read and scan in VBA; none inside `Match` / `CountIf` ([Working with Excel](Working-with-Excel)) |
| `PERF013` | HIGH | `Application.Volatile` | 📏 every write recalculates every cell: 10 us each, 103x non-volatile ([Working with Excel](Working-with-Excel)) |
| `PERF021` | MEDIUM | Sheet writes in a loop with no `ScreenUpdating = False` | 📏 with formulas: calculation manual 3.9x, screen and events 1.2x each, all three 17.5x; 1.8x formatting per row, 22x `Select` per cell ([Working with Excel](Working-with-Excel)) |
| `PERF022` | MEDIUM | `ScreenUpdating` / `Calculation` / `EnableEvents` turned off and never restored | ⚠️ correctness ([Working with Excel](Working-with-Excel)) |
| `PERF030` | MEDIUM | `Application.StatusBar` set inside a loop | 📏 62-72 us per update, 980-1,500x; every 1,000 passes is not flagged ([Working with Excel](Working-with-Excel)) |
| `PERF034` | HIGH | `End` in a procedure that turns Excel state off | ⚠️ correctness: the restore never runs ([Correctness Traps](Correctness-Traps)) |

### 🧮 Pure VBA

| Rule | Severity | Pattern | Status |
| --- | --- | --- | --- |
| `PERF003` | HIGH | `S = S & X` inside a loop | 📏 11-35x ([Strings](Strings)) |
| `PERF004` | MEDIUM | `ReDim Preserve` inside a loop; growth by doubling or by a chunk under a capacity check is not flagged | 📏 0.08-0.42 us per item, 2.4-6.7x sizing once; a `Collection` is slower still ([Searching, Sorting and Collections](Searching-Sorting-and-Collections)) |
| `PERF009` | HIGH | `DoEvents` on every iteration | 📏 46 us to 0.3 ms per call, 1,700-11,900x; under a `Mod`, `GetInputState` or clock test not flagged ([Working with Excel](Working-with-Excel)) |
| `PERF011` | LOW; `CreateObject("Scripting.Dictionary")` HIGH; `RegExp` / `FileSystemObject` MEDIUM | `CreateObject` / `New` inside a loop | 📏 `CreateObject` Dictionary 0.28-0.42 ms per pass, 130-410x one reused with `RemoveAll`; `New Scripting.Dictionary` 5 us; `FileSystemObject` 7-10 us ([Calls, Classes and Binding](Calls-Classes-and-Binding)), `RegExp` 3.6 us ([Strings](Strings)); `New Collection` 0.25 us, not flagged |
| `PERF014` | LOW | Implicit `Variant` (`Dim A, B As Long`) | 📏 a `Variant` loop counter 3.1-4.0x a `Long` when the body uses it ([run L](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/blob/v1.1.0/docs/RECOMMENDATIONS.md#book-claims-references-strings-and-removals-run-l)) |
| `PERF015` | LOW | `As Integer` | 📏 no practical gain (`Integer` 10% faster in a simple loop); overflows at 32,767 ([Numbers and Dates](Numbers-and-Dates)) |
| `PERF016` | LOW | `Left` / `Mid` / `Trim` ... without `$` in a loop | 📏 1.16x ([Strings](Strings)) |
| `PERF017` | LOW | `Dim X As New T` | 📏 no speed cost; correctness trap ([Calls, Classes and Binding](Calls-Classes-and-Binding)) |
| `PERF018` | LOW | `IIf` / `Choose` / `Switch` in a loop | 📏 3.2-3.7x `If`, about 0.1 us per call; `Switch` 5.5x ([Calls, Classes and Binding](Calls-Classes-and-Binding)) |
| `PERF019` | HIGH | `Col(i)` on a `Collection` inside `For i = 1 To Col.Count` | 📏 27 us per read at 20,000 items, 520x ([Searching, Sorting and Collections](Searching-Sorting-and-Collections)) |
| `PERF020` | HIGH | `Debug.Print` in a loop | 📏 0.45-1.8 ms per line with the editor open or closed, 10,700-46,000x; nothing behind a `False` constant or `#If` ([Working with Excel](Working-with-Excel)) |
| `PERF023` | INFO | Three or more nested loops | 📏 quadratic growth ([Searching, Sorting and Collections](Searching-Sorting-and-Collections)) |
| `PERF024` | LOW; a bound read from the sheet HIGH; `.Count` on an `As Object` variable MEDIUM | `Do While` / `While` condition re-evaluated each pass | 📏 `End(xlUp)` 7 us and `UsedRange` 0.2 ms per pass; `UBound`, `Len` and `Collection.Count` a few ns, not flagged ([Working with Excel](Working-with-Excel)) |
| `PERF025` | LOW (HIGH when the procedure walks the array or indexes it in 2-D and is called inside a loop in the same file) | `ByVal ... As Variant` (or untyped `ByVal`) indexed as an array | 📏 3.4 ms per call for 10,000 x 20, 26,000x `ByRef` ([Passing Data](Passing-Data)) |
| `PERF026` | MEDIUM | Late-bound call (`As Object`) inside a loop | 📏 1.4-1.6 us per call, 19x a typed variable ([Calls, Classes and Binding](Calls-Classes-and-Binding)) |
| `PERF027` | LOW; `Sleep` or polling with `DoEvents` MEDIUM | Windows API call inside a loop | 📏 1.7 us per call, 42x a VBA function ([Windows API on 64-bit Office](Windows-API-on-64-bit-Office)) |
| `PERF028` | MEDIUM | `Join` of the array the loop fills, inside the loop | 📏 quadratic like `S = S & X`; `InStr(Join(...))` 1.2x slower than a scan ([Strings](Strings)) |
| `PERF029` | LOW | `DateDiff` / `DatePart` / `Format$` inside a loop | 📏 0.3-0.9 us per call, 3-14x the direct form ([Numbers and Dates](Numbers-and-Dates)) |
| `PERF031` | LOW | `ADODB.Stream` `ReadText` of a UTF-8 file | 📏 11.3 s for 10 MB, 700x `Get` and one `MultiByteToWideChar` ([Files and CSV](Files-and-CSV)) |
| `PERF032` | HIGH (no `PtrSafe`); MEDIUM (a handle or pointer `As Long`) | `Declare` not safe on 64-bit Office | ⚠️ correctness: does not compile, or can crash Excel ([Windows API on 64-bit Office](Windows-API-on-64-bit-Office)) |
| `PERF033` | MEDIUM | `CopyMemory` with a 32-bit size or offset | ⚠️ correctness: can crash Excel on 64-bit ([Windows API on 64-bit Office](Windows-API-on-64-bit-Office)) |
| `PERF035` | LOW | Module without `Option Explicit` | ⚠️ correctness: a mistyped name is a new `Variant`, slower and a silent bug |
| `PERF036` | MEDIUM | Inner loop searching a value of the outer pass | 📏 linear search 1,100x a binary search; all pairs 19x one `Dictionary` pass, growing with the square ([Searching, Sorting and Collections](Searching-Sorting-and-Collections)) |
| `PERF037` | HIGH (array or object); MEDIUM (`String`, `Variant`); LOW (type not declared) | Argument in extra parentheses: `Foo (X)`, `Call Foo((X))` | 📏 a 10,000 x 20 array 6-17 ms per call, 21,000-30,000x; a 100,000-character `String` 74-95x ([run L](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/blob/v1.1.0/docs/RECOMMENDATIONS.md#book-claims-references-strings-and-removals-run-l)) |
| `PERF038` | HIGH; MEDIUM for a record or an undeclared type | `Get` / `Put` of one element in a loop | 📏 3.4-7.3 us per byte, 213-1,300x one statement for the whole block ([run L](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/blob/v1.1.0/docs/RECOMMENDATIONS.md#book-claims-references-strings-and-removals-run-l)) |
| `PERF039` | HIGH; MEDIUM when the receiver or index type is not known | `Collection.Remove` by a counted index in a loop | 📏 0.4-1 ms per `Remove`, 820-1,150x copying the kept items ([run L](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/blob/v1.1.0/docs/RECOMMENDATIONS.md#book-claims-references-strings-and-removals-run-l)) |
| `PERF040` | HIGH | String shortened by copying it to itself in a loop (`S = Mid$(S, P + 1)`) | 📏 18-31x `InStr` from a moving start at 10,000 tokens, 58-69x at 30,000 ([run L](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/blob/v1.1.0/docs/RECOMMENDATIONS.md#book-claims-references-strings-and-removals-run-l)) |
| `PERF041` | MEDIUM | `AddItem` inside a loop | 📏 12-190 us per item; 29-128x one `.List = Arr` ([run L](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/blob/v1.1.0/docs/RECOMMENDATIONS.md#book-claims-references-strings-and-removals-run-l)) |
| `PERF042` | MEDIUM | `And` / `Or` in a loop with an operand that reads the object model or calls a procedure of the file | 📏 a nested `If` 770-1,750x faster with a cell read, 7.5-9.5x with a function call ([run L](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/blob/v1.1.0/docs/RECOMMENDATIONS.md#book-claims-references-strings-and-removals-run-l)) |

> [!NOTE]
> Severities are the defaults. A finding of a rule that reports a statement
> inside a loop drops one level (HIGH to MEDIUM, MEDIUM to LOW, LOW to INFO)
> when every open loop is small and fixed: `For` with numeric literal bounds
> and at most 10 passes, or `For Each` over an `Array(...)` of at most 10
> items. A small loop inside a large one keeps its level.

> [!TIP]
> Save the first run with `--json > before.json` and re-run after the fix
> with `--baseline before.json`: only the findings that are new or more
> severe than before are listed, matched within each file by rule,
> procedure and code (line numbers do not matter), with counts of the fixed
> and unchanged ones. `--fail-on` counts only the listed findings.

## 🔬 Rules in detail

Each section gives the slow form and the fix the skill proposes, then the
measured figures (📏) or what is still to be measured (🧪).

### 📏 `PERF002` — reading, writing and formatting cells one at a time

The skill's most common finding. Every `Range`, `Cells` or `.Value` call
crosses into Excel.

```vb
' ❌ two calls into Excel per row
For RowIndex = 2 To LastRow
    Ws.Cells(RowIndex, 3).Value = Ws.Cells(RowIndex, 1).Value * 2
Next RowIndex

' ✅ one read, one write
Dim Data As Variant
Data = Ws.Range(Ws.Cells(2, 1), Ws.Cells(LastRow, 3)).Value2
For RowIndex = 1 To UBound(Data, 1)
    Data(RowIndex, 3) = Data(RowIndex, 1) * 2
Next RowIndex
Ws.Range(Ws.Cells(2, 1), Ws.Cells(LastRow, 3)).Value2 = Data
```

| | |
| --- | --- |
| Skill estimate | 10x-1,000x on thousands of rows |
| 📏 Run I | Read and write per row: **31 us per row** (about 27 us per write, 3.6 us per read); **42x / 46x / 44x** one block at 1,000 / 10,000 / 100,000 rows: the ratio stays, the cost is linear |
| 📏 Run I | Formatting 2,000 x 6 cells: per row **117x**, per cell **595x** one call on the block |
| 📏 Run H | Writing 5,000 x 8 values: per cell 1.1 s, per row 0.23 s, one `Range.Value` 51 ms (**22x** and **4.4x**) |

> [!WARNING]
> 📏 A one-cell range returns a scalar, not an array. Writing the array back
> turns formulas in the block into values. `.Value2` returns dates and
> currency as `Double`; `.Value` rounds currency cells to 4 decimals
> (1.23456 → 1.2346).

### 📏 `PERF001` / `PERF006` — `Select`, `Activate` and the clipboard

```vb
' ❌ recorder style
Sheets("Data").Select
Range("A1:D100").Select
Selection.Copy
Sheets("Out").Select
Range("A1").PasteSpecial xlPasteValues

' ✅ references, no clipboard
With ThisWorkbook.Worksheets("Data").Range("A1:D100")
    ThisWorkbook.Worksheets("Out").Range("A1").Resize(.Rows.Count, .Columns.Count).Value2 = .Value2
End With
```

| | |
| --- | --- |
| 📏 `Select` (run I) | `.Select` + `ActiveCell` per cell: **2.5x** a direct write with `ScreenUpdating` off (44 us per `Select`); **55x** with it on (1.6 ms per call) |
| 📏 Clipboard (run I) | Copying 10,000 x 5 values: `Copy Destination:=` 23 ms (fastest), `PasteSpecial` 26 ms, recorder style 32 ms, `.Value2 = .Value2` 35 ms: **no speed cost** |

> [!NOTE]
> Avoid the clipboard for its side effects, not for speed: it replaces what
> the user copied, fails when another program holds it, and leaves Excel in
> copy mode until `Application.CutCopyMode = False`. `Copy Destination:=`
> copies formats and formulas without the clipboard.

### 📏 `PERF005` — deleting rows in a loop

```vb
' ❌ the sheet shifts on every delete: 0.86 ms each
For r = LastRow To 2 Step -1
    If Ws.Cells(r, 1).Value2 = "X" Then Ws.Rows(r).Delete
Next r

' ✅ an isolated block of values: keep the rows you want in an array, write once
Dim Block As Range, Data As Variant, Kept() As Variant, r As Long, c As Long, k As Long
Set Block = Ws.Range("A2", Ws.Cells(LastRow, LastCol))
Data = Block.Value2
ReDim Kept(1 To UBound(Data, 1), 1 To UBound(Data, 2))
For r = 1 To UBound(Data, 1)
    If Data(r, 1) <> "X" Then
        k = k + 1
        For c = 1 To UBound(Data, 2)
            Kept(k, c) = Data(r, c)
        Next c
    End If
Next r
Block.ClearContents
If k > 0 Then Block.Resize(k).Value2 = Kept
```

📏 Run I, 2,500 scattered rows deleted out of 5,000:

| Method | Median | Ratio |
| --- | --- | --- |
| ✅ array: keep rows, clear, one write | 14 ms | 1.0x |
| `Rows(r).Delete` in a loop, bottom up | 2.1 s | 152x |
| `AutoFilter`, delete the visible rows | 2.2 s | 157x |
| ❌ one `Union` of the rows, one `Delete` | **7.6 s** | **538x** |

> [!WARNING]
> `Union` and `AutoFilter` are **not** faster than the loop when the rows
> are scattered: `Union` of 2,500 areas was 3.5x slower. Use them only when
> the rows already form a few blocks. The array rebuild rewrites values in
> place: it fits only an isolated block of values. With formulas, row
> formatting or other columns on the same rows, sort so the rows to delete
> form one block and delete it in one call. A top-down `For` loop skips rows
> (📏 N N Y N N Y left N Y N Y).

### 📏 `PERF007` — lookups against a table, per row

`VLookup` and `Match` scan the table, so their cost grows with its size;
`Find` is far slower still.

```vb
' ❌ rows x table
For RowIndex = 1 To UBound(Data, 1)
    Data(RowIndex, 2) = Application.VLookup(Data(RowIndex, 1), Table, 2, False)
Next RowIndex

' ✅ index the table once (first match wins, case-insensitive, like VLookup)
Dim Index As Object, TableData As Variant, T As Long
Set Index = CreateObject("Scripting.Dictionary")
Index.CompareMode = vbTextCompare
TableData = Table.Value2
For T = 1 To UBound(TableData, 1)
    If Not Index.Exists(TableData(T, 1)) Then Index.Add TableData(T, 1), TableData(T, 2)
Next T
For RowIndex = 1 To UBound(Data, 1)
    If Index.Exists(Data(RowIndex, 1)) Then
        Data(RowIndex, 2) = Index(Data(RowIndex, 1))
    Else
        Data(RowIndex, 2) = CVErr(xlErrNA)          ' what Application.VLookup returns
    End If
Next RowIndex
```

| | |
| --- | --- |
| 📏 Run J | Exact `VLookup`: **12 us** per lookup at 1,000 rows, **53 us** at 10,000, **0.55 ms** at 100,000 (half the keys missing) |
| 📏 Run J | `Range.Find`: **46-106x** `VLookup` (0.57 ms to 58 ms per lookup) |
| 📏 Run J | `Match(k, keys, 1)` on sorted keys, then a check: **15 us** at any size; one read and a binary search: the fastest up to 10,000 rows |
| 📏 Run J | `Dictionary`: building it costs about **1.4 us per row**, so it pays off above about **250 lookups** (3.3x faster at 1,000 lookups in 1,000 rows, 2.5x slower at 100 in 100,000) |

### 📏 `PERF012` — whole columns

```vb
Data = Ws.Range("A:A").Value2                              ' ❌ 1,048,576 cells
Data = Ws.Range("A1", Ws.Cells(Ws.Rows.Count, 1).End(xlUp)).Value2   ' ✅ the used block
```

| | |
| --- | --- |
| 📏 Run I | Reading 10,000 values and summing them in a loop to `UBound`: `Range("A:A").Value2` 63 ms, used block 1.5 ms (**43x**, read and scan timed together) |
| 📏 Run I | 200 `Match` and `CountIf` over `A:A` against the used block: **same time**. Excel stops at the used range: a whole column inside a worksheet function costs nothing |

### 📏 `PERF008` / `PERF010` — `Evaluate`, `Calculate`

```vb
' ❌
For r = 1 To n
    Results(r) = Evaluate("SUM(A" & r & ":J" & r & ")")   ' parses a formula per row
    Ws.Calculate                                           ' recalculates per row
Next r

' ✅
Ws.Calculate                                               ' once, after the loop
```

| | |
| --- | --- |
| 📏 Run J | `Evaluate` per row **30-33 us**, `[B1]` per row 30 us: **260-290x** the same arithmetic in VBA; one array `Evaluate` over the block 1.4x |
| 📏 Run J | `Application.Calculate` after each of 300 writes: **11x** once after the loop, **137x** one block write; with 500 volatile UDF cells elsewhere, 13.5x more |

> [!WARNING]
> 📏 `[A1]` and `Application.Evaluate` read the **active** sheet. `Range.Calculate`
> leaves dependants outside the range stale; `Worksheet.Calculate` leaves
> volatile cells on other sheets stale.

### 📏 `PERF013` — volatile UDFs

```vb
' ❌ recalculates on every change anywhere in the workbook
Public Function RateFor(ByVal Tenor As Double) As Double
    Application.Volatile
    RateFor = ThisWorkbook.Worksheets("Curve").Range("B2").Value2 * Tenor
End Function

' ✅ every input is an argument, so Excel's dependency tree tracks it
Public Function RateFor(ByVal Tenor As Double, ByVal BaseRate As Double) As Double
    RateFor = BaseRate * Tenor
End Function
```

| | |
| --- | --- |
| 📏 Run J | One write to an unrelated cell recalculated all 500 volatile UDF cells (0 when not volatile): about **10 us per cell**, 5.1 ms per write, **103x** |
| 📏 Run J | The same 500 cells with calculation manual during the writes and one `Calculate` at the end: 1.7x the non-volatile case |

> [!WARNING]
> Removing `Application.Volatile` changes **when** the function recalculates:
> if it reads anything not passed as an argument, it will show stale values.

### 📏 `PERF021` — sheet writes without the state guards

| | |
| --- | --- |
| 📏 Run H | One `Range.Value` of 5,000 x 8 values: 76 ms with `ScreenUpdating` on, 51 ms off (**1.5x**). Writing in one block matters far more (22x) than the guard |
| 📏 Run I | Formatting per row with `ScreenUpdating` on: **1.8x** off |
| 📏 Run J | 1,000 writes feeding formulas, a change handler on: no guard 0.62 s; calculation manual alone **3.9x**; `ScreenUpdating` or `EnableEvents` off alone **1.2x** each; all three **17.5x**; one block write **350x** |
| 📏 Run J | The same with 500 volatile UDF cells on another sheet and no guard: **5.6 s**, 9x |

Turn calculation to manual first; it is the guard that pays. Restore all
three on the clean exit and in the error handler (`PERF022`).

### 📏 `PERF004` — `ReDim Preserve` inside a loop

```vb
' ❌ copies the whole array on every pass
For i = 1 To n
    ReDim Preserve Items(1 To i)
    Items(i) = Value(i)
Next i

' ✅ grow by doubling, trim once at the end
Dim nItems As Long
ReDim Items(1 To 16)
For i = 1 To n
    If nItems = UBound(Items) Then ReDim Preserve Items(1 To 2 * UBound(Items))
    nItems = nItems + 1
    Items(nItems) = Value(i)
Next i
ReDim Preserve Items(1 To nItems)
```

| | |
| --- | --- |
| 📏 Run K | Per item: **0.08-0.42 us**, **2.4-6.7x** sizing to the input and trimming once (10,000 and 100,000 items, `Long` and `String`, two machines); 10-40 ms in all for 100,000 items |
| 📏 Run K | Doubling and chunks of 1,000 within 1.5x of sizing once; a counting pass first 1.2-2x |
| 📏 Run K | `Collection.Add`, then a copy into an array: **4-6.5x**, the slowest form |

Not the quadratic cost it is said to be on 64-bit Excel: worth fixing in hot
code, but MEDIUM rather than HIGH is the severity the figures support. Since
v1.1.0 the rule is MEDIUM, and growth by doubling or by a chunk under a
capacity check is not flagged.
Sizing to an upper bound, such as the rows of the source, is the simplest fix.

### 📏 `PERF025` — a large array passed `ByVal`

```vb
' ❌ copies the whole table on every call from the loop
Private Function FindRow(ByVal Data As Variant, ByVal Key As String) As Long

' ✅ passes a reference; the callee only reads the table
Private Function FindRow(ByRef Data As Variant, ByVal Key As String) As Long
```

| | |
| --- | --- |
| 📏 Runs A, C | 10,000 x 20 `Variant` array: **3.4 ms per call** `ByVal`, 131 ns `ByRef` (**26,000x**); 100,000 calls spend about 340 s copying |
| 📏 Run A | 100,000-character `String`: 4.9 us `ByVal`, 48 ns `ByRef` (100x): no rule, small unless the strings are very long |

The checker cannot know how large the array is, so the severity comes from
how the parameter is used: HIGH when the procedure walks it
(`For ... To UBound(X)`) or indexes it in 2-D **and** is called inside a loop
in the same file; LOW for a 2-3 item tuple read by constant index or a
procedure never called in a loop. In a scan of 18 public VBA projects, only 1 of
148 such parameters was a real cost (see [Passing Data](Passing-Data)). Keep
`ByVal` when the callee assigns into the array; then copy only what it changes.

### 📏 `PERF020` / `PERF024` / `PERF018` — output, loop conditions and `IIf`

```vb
' ❌
For i = 1 To n
    Debug.Print i                                   ' writes to the Immediate window
    x = IIf(a(i) > 0, a(i), 0)                      ' evaluates both branches
Next i
Do While i <= UBound(a)                             ' UBound re-evaluated every pass
    i = i + 1
Loop

' ✅
For i = 1 To n
    If a(i) > 0 Then x = a(i) Else x = 0
Next i
last = UBound(a)
Do While i <= last
    i = i + 1
Loop
```

| | |
| --- | --- |
| 📏 Run K | `Debug.Print` per pass: **0.45-1.8 ms** per line with the editor open, **10,700-24,000x**; behind `If` on a `False` constant or inside `#If`: no cost |
| 📏 Run K | `Application.StatusBar` per pass: **62-72 us**, 980-1,500x: `PERF030` since v1.1.0 |
| 📏 Run K | `Do While i <= UBound(a)` or `Len(s)`: at most 4 ns per pass; `col.Count` 2x; late-bound `d.Count` 17-26x; **`End(xlUp)` 7 us**, **`UsedRange` 0.21 ms** per pass |
| 📏 Run K | `IIf`: **3.2-3.7x** `If`, about 0.1 us per call; with a function in the other branch, 2.8-2.9x, as it runs every time |

`PERF020` is HIGH since v1.1.0: one line costs of the order of a row delete,
and run M found the same cost with the editor closed (0.45-1.8 ms, up to
46,000x). `PERF024` matters only when the condition calls into Excel or a
late-bound object: HIGH for a bound read from the sheet, MEDIUM for `.Count` on
an `As Object` variable; `UBound` and `Len` are not worth a finding. `IIf` stays
LOW: replace it because both branches run (see
[Correctness Traps](Correctness-Traps)).

## 🗺️ Measurement plan

| Run | Covers | Status |
| --- | --- | --- |
| H | CSV read and decode, parsing, one `Range.Value` with `ScreenUpdating` on and off, per-row and per-cell writes, export (`M_BookBench7.bas`) | ✅ done |
| I | `PERF002` at three sizes, `.Value` against `.Value2`, formatting; `PERF001` / `PERF006` clipboard; `PERF005` row deletes; `PERF012` whole columns (`M_BookBench8.bas`) | ✅ done |
| J | `PERF007` lookups against table size; `PERF008` `Evaluate`; `PERF010` `Calculate`; `PERF013` volatile UDFs; `PERF021` state guards with formulas and events (`M_BookBench9.bas`, `cBench9Events.cls`) | ✅ done |
| K | `PERF004` `ReDim Preserve`; `PERF020` `Debug.Print` and the status bar; `PERF024` loop conditions; `PERF018` `IIf`; `PERF011` other objects (`M_BookBench10.bas`) | ✅ done |
| L | Claims of a second VB6 book and of older tip collections: cross-process calls, ADO, `UserForm` lists, arithmetic, `And` against nested `If`, parentheses around arguments, shrinking strings, removals, file reads, `Variant` counters (`M_BookBench11.bas`); rules `PERF037`-`PERF042` | ✅ done |
| M | Follow-ups of runs A, I and K: `Debug.Print` with the editor closed, a `Dictionary` per pass, `Range("A:A").Value2` alone, `DoEvents` on a clock, a 2-D array grown on its last dimension (`M_BookBench12.bas`) | ✅ done |

Each run follows the [Measurement Method](Measurement-Method), and each result
moves its rule from 🧪 to 📏 on this page.
