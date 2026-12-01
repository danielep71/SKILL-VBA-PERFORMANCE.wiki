# 📊 Working with Excel

![Evidence](https://img.shields.io/badge/evidence-runs_A%2C_B%2C_C%2C_E%2C_F%2C_H-2ea44f?style=flat-square)
![Scope](https://img.shields.io/badge/scope-Excel_object_model-217346?style=flat-square&logo=microsoftexcel&logoColor=white)

Every call into Excel crosses a boundary. The checker rules `PERF001`-`PERF022`
find the cell-by-cell patterns; this page adds the measured costs.

## 🔴 `DoEvents` on every pass

📏 46 us per call: **1,700x** a loop without it; about **4.6 s** over 100,000 passes.

```vb
' ❌ yields to Windows 100,000 times
For i = 1 To n
    Total = Total + Values(i)
    DoEvents
Next i

' ✅ yields every 1,000 passes: cost close to zero, Excel stays responsive
For i = 1 To n
    Total = Total + Values(i)
    If i Mod 1000 = 0 Then DoEvents
Next i
```

| Variant (20,000 passes) | Median | Ratio |
| --- | --- | --- |
| No `DoEvents` | 0.54 ms | 1.0x |
| `DoEvents` every pass | 917 ms | 1,700x |
| `If i Mod 1000 = 0 Then DoEvents` | 1.4 ms | 2.6x |
| `DoEvents` every 0.1 s by a clock | 1.5 ms | 2.8x |

> [!WARNING]
> A clock-based variant built on `Timer` breaks at midnight, when `Timer`
> returns to 0. Use a pass counter, or `QueryPerformanceCounter`.

## 🟠 `WorksheetFunction` inside a loop

📏 About **2.2 us per call**, whatever the function: **25-32x** the same logic
in VBA.

```vb
' ❌ one call into Excel per row
m = Application.WorksheetFunction.Min(a, b, c)

' ✅ plain VBA
m = a
If b < m Then m = b
If c < m Then m = c
```

| Task (per call) | VBA | `WorksheetFunction` | Ratio |
| --- | --- | --- | --- |
| Minimum of three `Double` | 69 ns | 2,180 ns | 32x |
| Round to 2 decimals | 86 ns (`Round`) | 2,164 ns | 25x |

✅ One call over a whole array is fine: a single `WorksheetFunction.Sort` of
50,000 values ran at 1.14x a QuickSort written in VBA.

For rounding that matches Excel's `ROUND`, see
[Numbers and Dates](Numbers-and-Dates#-rounding-like-excel).

## 🟠 `Range.Value` gives `Variant` arrays

📏 Summing a `Variant()` costs **34 ns** per element, **2x** a `Double()`
(17 ns); a `Double()` passed `As Variant` costs 2.8x.

```vb
Dim v As Variant, d() As Double, r As Long, c As Long
v = ws.Range("A2:T20001").Value2            ' one read: a 2-D Variant array

' ✅ worth copying to a typed array only when the data is read several times
ReDim d(1 To UBound(v, 1), 1 To UBound(v, 2))
For r = 1 To UBound(v, 1)
    For c = 1 To UBound(v, 2)
        d(r, c) = v(r, c)
    Next c
Next r
```

🟢 Loop order over a 2-D `Variant` block (rows or columns outer, or one
`For Each`) made less than 12% difference.

## ⚠️ Excel state and errors

```vb
Public Sub RunHeavyWork()
    Dim su As Boolean, ev As Boolean, calc As XlCalculation
    su = Application.ScreenUpdating
    ev = Application.EnableEvents
    calc = Application.Calculation
    On Error GoTo Fail

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' ... read with one Range.Value, compute in arrays, write with one Range.Value ...

Finish:
    Application.Calculation = calc         ' restored on every path
    Application.EnableEvents = ev
    Application.ScreenUpdating = su
    Exit Sub
Fail:
    MsgBox "Error " & Err.Number & ": " & Err.Description
    Resume Finish
End Sub
```

| Trap | Why it matters |
| --- | --- |
| ⚠️ `End` | Stops at once and skips the handler: `Calculation`, `ScreenUpdating` and `EnableEvents` stay off |
| ⚠️ A missing `Set` | 📏 `v = Range("A1")` silently copies the default `.Value` (here `Empty`) instead of raising an error |
| ⚠️ `Debug.Assert False` left in code | VBA always runs inside its editor: it stops the user's macro |

## 🔴 Writing cells one at a time

📏 Run H, 5,000 x 8 values:

| Method | Median | Ratio |
| --- | --- | --- |
| ✅ one `Range.Value` = 2-D array, `ScreenUpdating` off | 51 ms | 1.0x |
| one `Range.Value`, `ScreenUpdating` on | 76 ms | 1.5x |
| one `Range.Value` per row | 0.23 s | 4.4x |
| `Cells(r, c).Value` per cell | 1.1 s | 22x |

> [!NOTE]
> With a single `Range.Value` write, turning `ScreenUpdating` off saves a
> third; writing in one block saves far more. Text written to cells is
> converted with US rules: see [Files and CSV](Files-and-CSV).
