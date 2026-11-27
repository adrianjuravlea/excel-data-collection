Option Explicit
Private Sub UserForm_Initialize()
    PrepareEditor Me, "CAMERA_DEPLOYMENTS"
End Sub

Private Sub cmdSave_Click()
    SaveEditor Me, "CAMERA_DEPLOYMENTS", False
End Sub

Private Sub cmdUpdate_Click()
    SaveEditor Me, "CAMERA_DEPLOYMENTS", True
End Sub

Private Sub cmdValidate_Click()
    ValidateEditor Me, "CAMERA_DEPLOYMENTS"
End Sub

Private Sub cmdClear_Click()
    ClearEditor Me, "CAMERA_DEPLOYMENTS"
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSearch_Click()
    OpenSearch "CAMERA_DEPLOYMENTS"
End Sub
