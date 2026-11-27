Option Explicit
Private Sub UserForm_Initialize()
    PrepareEditor Me, "SURVEY_SESSIONS"
End Sub

Private Sub cmdSave_Click()
    SaveEditor Me, "SURVEY_SESSIONS", False
End Sub

Private Sub cmdUpdate_Click()
    SaveEditor Me, "SURVEY_SESSIONS", True
End Sub

Private Sub cmdValidate_Click()
    ValidateEditor Me, "SURVEY_SESSIONS"
End Sub

Private Sub cmdClear_Click()
    ClearEditor Me, "SURVEY_SESSIONS"
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSearch_Click()
    OpenSearch "SURVEY_SESSIONS"
End Sub
