Option Explicit
Private Sub UserForm_Initialize()
    Dim item As ListRow, report As ListObject, i As Long
    Set report = DataTable("VALIDATION_REPORT")
    For Each item In report.ListRows
        results.AddItem item.Range.Cells(1, 1).Value2
        For i = 1 To report.ListColumns.Count - 1
            results.List(results.ListCount - 1, i) = item.Range.Cells(1, i + 1).Value2
        Next i
    Next item
End Sub
Private Sub cmdOpen_Click()
    Dim entity As String, recordId As String, rowNumber As Long
    If results.ListIndex < 0 Then Exit Sub
    entity = CStr(results.List(results.ListIndex, 0))
    recordId = CStr(results.List(results.ListIndex, 1))
    If Len(recordId) > 0 Then
        OpenEditor entity, recordId
    Else
        rowNumber = CLng(results.List(results.ListIndex, 6))
        Application.Goto ThisWorkbook.Worksheets(entity).Cells(rowNumber, 1), True
        Unload Me
        Unload frmMainMenu
    End If
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
