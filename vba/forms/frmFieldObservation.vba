Option Explicit
Private Sub UserForm_Initialize()
    PrepareEditor Me, "FIELD_OBSERVATIONS"
End Sub

Private Sub cmdSave_Click()
    SaveEditor Me, "FIELD_OBSERVATIONS", False
End Sub

Private Sub cmdUpdate_Click()
    SaveEditor Me, "FIELD_OBSERVATIONS", True
End Sub

Private Sub cmdValidate_Click()
    ValidateEditor Me, "FIELD_OBSERVATIONS"
End Sub

Private Sub cmdClear_Click()
    ClearEditor Me, "FIELD_OBSERVATIONS"
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSearch_Click()
    OpenSearch "FIELD_OBSERVATIONS"
End Sub
