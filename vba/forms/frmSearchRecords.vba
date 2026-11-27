Option Explicit
Private Sub UserForm_Initialize()
    Dim entity As Variant
    For Each entity In Split(EntityList, "|")
        recordType.AddItem entity
    Next entity
End Sub
Private Sub cmdSearch_Click()
    PopulateSearch Me
End Sub
Private Sub cmdEdit_Click()
    If results.ListIndex < 0 Then Exit Sub
    OpenEditor CStr(results.List(results.ListIndex, 0)), CStr(results.List(results.ListIndex, 1))
    PopulateSearch Me
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
