Option Explicit
Private Sub UserForm_Initialize()
    Dim entity As Variant
    For Each entity In Split(EntityList & "|VALIDATION_REPORT", "|")
        recordType.AddItem entity
    Next entity
    If Len(ThisWorkbook.Path) > 0 Then directory.Value = ThisWorkbook.Path
End Sub
Private Sub cmdBrowse_Click()
    With Application.FileDialog(msoFileDialogFolderPicker)
        If .Show = -1 Then directory.Value = .SelectedItems(1)
    End With
End Sub
Private Sub cmdExport_Click()
    Dim lower As Date, upper As Date, result As String
    If filtered.Value Then
        If Len(Trim$(filter_from.Value & filter_to.Value)) = 0 Then
            MsgBox "Enter at least one date bound.", vbExclamation
            Exit Sub
        End If
        If Not SearchDates(filter_from.Value, filter_to.Value, lower, upper) Then
            MsgBox "Enter a valid date range as YYYY-MM-DD.", vbExclamation
            Exit Sub
        End If
    End If
    result = ExportBatch(CStr(directory.Value), CStr(recordType.Value), CBool(filtered.Value), lower, upper)
    If Len(result) > 0 Then MsgBox "CSV files saved to " & result, vbInformation
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
