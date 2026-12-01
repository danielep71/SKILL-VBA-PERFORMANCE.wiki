# 🧰 Skill Rules

![Rules](https://img.shields.io/badge/checker_rules-PERF001%E2%80%93PERF025-0969da?style=flat-square)
![Measured](https://img.shields.io/badge/measured-13_of_25-2ea44f?style=flat-square)
![To measure](https://img.shields.io/badge/to_measure-11_of_25-dbab09?style=flat-square)
![Correctness](https://img.shields.io/badge/correctness_only-1-d73a49?style=flat-square)

The `vba-performance` skill finds slow patterns with a static checker
(`check_vba_perf.py`) and fixes them with the patterns in
`references/patterns.md`. This page lists every rule with its measurement
status: 📏 timed on Excel 365 64-bit (see the linked page), or 🧪 recommended
from experience and **still to be measured**. 🧪 figures are the skill's
estimates, not measurements.

## 📋 All rules at a glance

### 📊 Workbook interaction

| Rule | Severity | Pattern | Status |
| --- | --- | --- | --- |
| `PERF001` | MEDIUM (HIGH in a loop) | `.Select` / `.Activate`; `Selection` / `ActiveCell` reads | 🧪 |
| `PERF002` | HIGH | `Range` / `Cells` / `.Value` / `.Font` ... inside a loop | 📏 writes: 22x per cell, 4.4x per row ([Files and CSV](Files-and-CSV)); 🧪 reads, sizes, formatting |
| `PERF005` | HIGH | Rows or cells deleted or inserted inside a loop | 🧪 |
| `PERF006` | MEDIUM | `.Copy` / `.Paste` / `.PasteSpecial` (clipboard) | 🧪 |
| `PERF007` | HIGH | `VLookup` / `Match` / `CountIf` / `.Find` inside a loop | 📏 per call ([Working with Excel](Working-with-Excel)); 🧪 against table size |
| `PERF008` | MEDIUM | `Evaluate` / `[A1]` inside a loop | 🧪 |
| `PERF010` | HIGH | `Calculate` inside a loop | 🧪 |
| `PERF012` | MEDIUM | Whole column or row (`Range("A:A")`, `.EntireColumn.Value`) | 🧪 |
| `PERF013` | MEDIUM | `Application.Volatile` | 🧪 |
| `PERF021` | MEDIUM | Sheet writes in a loop with no `ScreenUpdating = False` | 📏 1.5x on one bulk write ([Files and CSV](Files-and-CSV)); 🧪 with formulas and events |
| `PERF022` | MEDIUM | `ScreenUpdating` / `Calculation` / `EnableEvents` turned off and never restored | ⚠️ correctness ([Working with Excel](Working-with-Excel)) |

### 🧮 Pure VBA

| Rule | Severity | Pattern | Status |
| --- | --- | --- | --- |
| `PERF003` | HIGH | `S = S & X` inside a loop | 📏 11-35x ([Strings](Strings)) |
| `PERF004` | HIGH | `ReDim Preserve` inside a loop | 🧪 |
| `PERF009` | MEDIUM | `DoEvents` on every iteration | 📏 1,700x ([Working with Excel](Working-with-Excel)) |
| `PERF011` | LOW | `CreateObject` / `New` inside a loop | 📏 for `RegExp`: 3.6 us per creation ([Strings](Strings)); 🧪 other objects |
| `PERF014` | LOW | Implicit `Variant` (`Dim A, B As Long`) | 📏 not slower in a simple loop; test to repeat ([Numbers and Dates](Numbers-and-Dates)) |
| `PERF015` | LOW | `As Integer` | 📏 no speed gain; overflow risk ([Numbers and Dates](Numbers-and-Dates)) |
| `PERF016` | LOW | `Left` / `Mid` / `Trim` ... without `$` in a loop | 📏 1.16x ([Strings](Strings)) |
| `PERF017` | LOW | `Dim X As New T` | 📏 no speed cost; correctness trap ([Calls, Classes and Binding](Calls-Classes-and-Binding)) |
| `PERF018` | LOW | `IIf` in a loop | 📏 for `Switch`: 5.5x ([Calls, Classes and Binding](Calls-Classes-and-Binding)); 🧪 `IIf` itself |
| `PERF019` | MEDIUM | `Col(i)` on a `Collection` inside `For i = 1 To Col.Count` | 📏 520x ([Searching, Sorting and Collections](Searching-Sorting-and-Collections)) |
| `PERF020` | LOW | `Debug.Print` in a loop | 🧪 |
| `PERF023` | INFO | Three or more nested loops | 📏 quadratic growth ([Searching, Sorting and Collections](Searching-Sorting-and-Collections)) |
| `PERF024` | LOW | `Do While` / `While` condition with `.Count` / `UBound` / `Len` | 🧪 |
| `PERF025` | planned | `ByVal ... As Variant` indexed as an array | 📏 26,000x ([Passing Data](Passing-Data)) |

## 🧪 Rules still to be measured

Each section gives the slow form, the fix the skill proposes, the skill's
estimate, and what the measurement will compare.

### 🧪 `PERF002` — reading and writing cells one at a time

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
| 📏 Run H | Writing 5,000 x 8 values: per cell 1.1 s, per row 0.23 s, one `Range.Value` 51 ms (**22x** and **4.4x**) |
| To measure (run I) | Per-cell reads; read and write at 1,000, 10,000 and 100,000 rows; `.Value` against `.Value2`; per-row against per-block formatting |

> [!WARNING]
> `Range.Value` returns a 1-based 2-D array even for one column, and a scalar
> for a single cell. Writing the array back turns formulas in the block into
> values. `.Value2` returns dates and currency as `Double`.

### 🧪 `PERF001` / `PERF006` — `Select`, `Activate` and the clipboard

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
| To measure | `Select` + `Copy` + `PasteSpecial` against a direct `Value2` assignment, and against `Copy Destination:=` (formats and formulas, no clipboard) |

### 🧪 `PERF005` — deleting rows in a loop

```vb
' ❌ the sheet shifts on every delete
For r = LastRow To 2 Step -1
    If Ws.Cells(r, 1).Value = "X" Then Ws.Rows(r).Delete
Next r

' ✅ collect, delete once
Dim Doomed As Range
For r = 2 To LastRow
    If Ws.Cells(r, 1).Value2 = "X" Then
        If Doomed Is Nothing Then Set Doomed = Ws.Cells(r, 1) Else Set Doomed = Union(Doomed, Ws.Cells(r, 1))
    End If
Next r
If Not Doomed Is Nothing Then Doomed.EntireRow.Delete
```

| | |
| --- | --- |
| To measure | Row-by-row delete against one `Union` delete, against rewriting the kept rows as an array, against `AutoFilter` + delete visible rows; with scattered and with contiguous rows (`Union` slows down with thousands of areas) |

### 🧪 `PERF007` — lookups against a table, per row

📏 Already measured: any `WorksheetFunction` call costs about 2.2 us. Still
open: `VLookup` and `Match` also scan the table, so their cost grows with its
size.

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
| To measure | `Application.VLookup` and `Match` per row, with tables of 1,000, 10,000 and 100,000 rows, against a `Dictionary` index and against `XLOOKUP` / `MATCH` on a sorted range |

### 🧪 `PERF008` / `PERF010` / `PERF012` — `Evaluate`, `Calculate`, whole columns

```vb
' ❌
For r = 1 To n
    Results(r) = Evaluate("SUM(A" & r & ":J" & r & ")")   ' parses a formula per row
    Ws.Calculate                                           ' recalculates per row
Next r
Data = Ws.Range("A:A").Value                               ' 1,048,576 cells

' ✅
Ws.Calculate                                               ' once, after the loop
Data = Ws.Range("A1", Ws.Cells(Ws.Rows.Count, 1).End(xlUp)).Value2
```

| | |
| --- | --- |
| To measure | `Evaluate` per row against VBA arithmetic and against one array `Evaluate`; `Calculate` per row against once; `Range("A:A").Value` against the used block |

### 🧪 `PERF013` — volatile UDFs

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
| To measure | Recalculation time after editing an unrelated cell, with 10,000 volatile and non-volatile UDF calls |

> [!WARNING]
> Removing `Application.Volatile` changes **when** the function recalculates:
> if it reads anything not passed as an argument, it will show stale values.

### 🧪 `PERF021` — sheet writes without `ScreenUpdating = False`

| | |
| --- | --- |
| 📏 Run H | One `Range.Value` of 5,000 x 8 values: 76 ms with `ScreenUpdating` on, 51 ms off (**1.5x**). Writing in one block matters far more (22x) than the guard |
| To measure (run J) | Per-cell formatting with `ScreenUpdating` on and off; `Calculation` automatic against manual with dependent formulas; `EnableEvents` with a `Worksheet_Change` handler |

### 🧪 `PERF004` — `ReDim Preserve` inside a loop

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
| To measure | `ReDim Preserve` per item against doubling against a count-first pass, at 10,000 and 100,000 items; `Long` and `String` elements |

### 🧪 `PERF020` / `PERF024` / `IIf` — small costs in hot loops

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
| To measure | `Debug.Print` per pass against none; `IIf` against `If`; a `Do While` condition with `UBound` / `.Count` / `Len` against a local copy |

## 🗺️ Measurement plan

| Run | Covers | Status |
| --- | --- | --- |
| H | CSV read and decode, parsing, one `Range.Value` with `ScreenUpdating` on and off, per-row and per-cell writes, export (`M_BookBench7.bas`) | ✅ done |
| I | `PERF002` at three sizes, `.Value` against `.Value2`, formatting; `PERF001` / `PERF006` clipboard; `PERF005` row deletes; `PERF012` whole columns | 🧪 planned |
| J | `PERF007` lookups against table size; `PERF008` `Evaluate`; `PERF010` `Calculate`; `PERF013` volatile UDFs; `PERF021` state guards with formulas and events | 🧪 planned |
| K | `PERF004` `ReDim Preserve`; `PERF020` `Debug.Print`; `PERF024` loop conditions; `IIf`; `PERF011` other objects | 🧪 planned |

Each run follows the [Measurement Method](Measurement-Method), and each result
moves its rule from 🧪 to 📏 on this page.
