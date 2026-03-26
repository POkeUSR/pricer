' VBA Macros for Price List
' Сохраните этот код в модуле Excel (Alt+F11)

Sub ExpandAll()
    ' Развернуть все категории и подкатегории
    Dim ws As Worksheet
    Set ws = ActiveSheet
    On Error Resume Next
    ws.Outline.ShowLevels RowLevels:=3
    ws.Outline.ShowLevels RowLevels:=2
    ws.Outline.ShowLevels RowLevels:=1
    On Error GoTo 0
End Sub

Sub CollapseAll()
    ' Свернуть все подкатегории (оставить только категории)
    Dim ws As Worksheet
    Set ws = ActiveSheet
    On Error Resume Next
    ws.Outline.ShowLevels RowLevels:=1
    On Error GoTo 0
End Sub

Sub ToggleCategory()
    ' Переключить состояние текущей группы
    Dim ws As Worksheet
    Dim targetRow As Long
    Set ws = ActiveSheet
    targetRow = ActiveCell.Row
    If targetRow > 1 Then
        On Error Resume Next
        ws.Rows(targetRow).OutlineLevel = ws.Rows(targetRow).OutlineLevel
        On Error GoTo 0
    End If
End Sub
