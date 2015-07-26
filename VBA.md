# 各種VBA マクロ
## 列ごと切り分け

``


Sub Macro3()
'
' Macro2 Macro
'
Dim i As Integer
'
For i = 2 To 5

    If Cells(i, 3).Value = Cells(i - 1, 3).Value Then
    Else
    Range(Cells(i, 3), Cells(i, 40)).Select
    
    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    Selection.Borders(xlEdgeLeft).LineStyle = xlNone
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = xlAutomatic
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    Selection.Borders(xlEdgeBottom).LineStyle = xlNone
    Selection.Borders(xlEdgeRight).LineStyle = xlNone
'内部セルには手を付けない
'    Selection.Borders(xlInsideVertical).LineStyle = xlContinuous
'    Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
    End If
Next
    

End Sub

``
