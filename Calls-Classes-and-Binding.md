# 🧩 Calls, Classes and Binding

![Evidence](https://img.shields.io/badge/evidence-runs_A%2C_C%2C_F%2C_G-2ea44f?style=flat-square)
![Late binding](https://img.shields.io/badge/late_binding-19x-e36209?style=flat-square)

## 📏 What one call costs

| Call | Per call | Note |
| --- | --- | --- |
| Code inline (no call) | 11-12 ns | baseline |
| Local variable read | 11 ns | |
| Class `Public` field read | 31 ns | |
| VBA `Sub` or `Function` call | 41-70 ns | `Friend` 13% faster than `Public` |
| `Property Get`, early bound | 45-85 ns | |
| `GoSub` | 15 ns | faster than a call, but avoid: hard to read |
| 🟠 Method call through `As Object` (late bound) | **1,360 ns** | 19x the same call through a typed variable |
| 🟠 `Property Get` through `As Object` | **1,590 ns** | |
| 🟠 `Scripting.Dictionary.Exists` | 1,600 ns early bound, 2,200-2,900 ns late bound | |
| 🟠 `WorksheetFunction` call | 2,200 ns | |
| 🟠 Windows API call through `Declare` | 1,700 ns | |
| 🔴 `Application.Run` | 24,000 ns | |

> [!TIP]
> A call inside VBA costs tens of nanoseconds. A call that leaves VBA (late
> binding, a COM object, Excel, the Windows API) costs 1-3 microseconds:
> 20-50 times more. Keep those out of hot loops.

## 🟠 Late binding inside a loop

```vb
' ❌ every call goes through IDispatch: 1.4 us each
Dim calc As Object
Set calc = New cPricer
For i = 1 To n
    Total = Total + calc.Price(Trades(i))
Next i

' ✅ declare the class: 19x faster per call
Dim calc As cPricer
Set calc = New cPricer
```

✅ For a library object, add the reference and declare its type
(`Dim d As Scripting.Dictionary`): 📏 1.5x faster for `Dictionary` calls.

## 🟠 Helpers called once per row

| Pattern | 📏 Per call | Fix |
| --- | --- | --- |
| `ParamArray` helper (`Max(a, b, c)`) | 415 ns, 6x inline `If` | Inline `If`, or a typed function with fixed arguments (2.2x) |
| `Switch(...)` | 380 ns, 5.5x `If`/`ElseIf` | `If`/`ElseIf` or `Select Case` |
| `For Each p In Array(...)` inside a large loop | 77 ns per element, 5x | Build a typed array once |
| `Property Get` read in a loop of millions | 45-85 ns | Copy to a local before the loop (11 ns) |

> [!WARNING]
> `IIf`, `Choose` and `Switch` evaluate **every** argument:
> `Switch(y = 0, 0, True, x / y)` divides by zero.

## ⚠️ Class traps

| Trap | 📏 Evidence | What to do |
| --- | --- | --- |
| Circular references | A parent and child that point to each other: `Class_Terminate` ran **0 of 2** times after both were set to `Nothing`; memory grows with every run | Break the link before releasing (below) |
| `Dim x As New C` | `Set x = Nothing` then `x Is Nothing` returned `False`: every reference recreates the object. No measurable speed cost | `Dim x As C` and `Set x = New C` |
| A `Public` field passed `ByRef` | The callee changed a copy | See [Passing Data](Passing-Data) |
| A missing `Set` with a default member | The default value is copied silently | See [Working with Excel](Working-with-Excel) |

```vb
' Parent and child hold each other: break the cycle explicitly
Public Sub Dispose()                    ' in the parent class
    Dim c As cChild
    For Each c In m_Children
        Set c.Parent = Nothing
    Next c
    Set m_Children = Nothing
End Sub
```
