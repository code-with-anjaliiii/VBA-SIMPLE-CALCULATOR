# Excel VBA Simple Calculator

This is a simple desktop calculator built using Excel VBA and UserForms.

```vba
Private Sub Add_Click()
Dim a, b As Double
a = Val(t1.Value)
b = Val(t2.Value)
t3.Value = a + b
End Sub
Private Sub clear_Click()
t1.Value = ""
t2.Value = ""
t3.Value = ""
End Sub

Private Sub div_Click()
Dim a, b As Double
a = Val(t1.Value)
b = Val(t2.Value)
t3.Value = a / b
End Sub

Private Sub Minus_Click()
Dim a, b As Double
a = Val(t1.Value)
b = Val(t2.Value)
t3.Value = a - b
End Sub

Private Sub mul_Click()
Dim a, b As Double
a = Val(t1.Value)
b = Val(t2.Value)
t3.Value = a * b
End Sub
```
