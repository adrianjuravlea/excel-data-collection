Option Explicit
Private Sub UserForm_Initialize()
    PrepareEditor Me, "CAMERA_DISTURBANCES"
End Sub

Private Sub cmdSave_Click()
    SaveEditor Me, "CAMERA_DISTURBANCES", False
End Sub

Private Sub cmdUpdate_Click()
    SaveEditor Me, "CAMERA_DISTURBANCES", True
End Sub

Private Sub cmdValidate_Click()
    ValidateEditor Me, "CAMERA_DISTURBANCES"
End Sub

Private Sub cmdClear_Click()
    ClearEditor Me, "CAMERA_DISTURBANCES"
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSearch_Click()
    OpenSearch "CAMERA_DISTURBANCES"
End Sub
