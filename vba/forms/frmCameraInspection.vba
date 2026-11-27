Option Explicit
Private Sub UserForm_Initialize()
    PrepareEditor Me, "CAMERA_INSPECTIONS"
End Sub

Private Sub cmdSave_Click()
    SaveEditor Me, "CAMERA_INSPECTIONS", False
End Sub

Private Sub cmdUpdate_Click()
    SaveEditor Me, "CAMERA_INSPECTIONS", True
End Sub

Private Sub cmdValidate_Click()
    ValidateEditor Me, "CAMERA_INSPECTIONS"
End Sub

Private Sub cmdClear_Click()
    ClearEditor Me, "CAMERA_INSPECTIONS"
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSearch_Click()
    OpenSearch "CAMERA_INSPECTIONS"
End Sub

Private Sub cmdSpecies_Click()
    If Len(Me.Controls("f_inspection_id").Value) > 0 Then
        OpenEditor "CAMERA_SPECIES", "", Me.Controls("f_inspection_id").Value
    End If
End Sub

Private Sub cmdDisturbances_Click()
    If Len(Me.Controls("f_inspection_id").Value) > 0 Then
        OpenEditor "CAMERA_DISTURBANCES", "", Me.Controls("f_inspection_id").Value
    End If
End Sub

Private Sub cmdSummary_Click()
    Dim summary As String
    summary = CameraSpeciesSummary(CStr(Me.Controls("f_inspection_id").Value))
    If Len(summary) = 0 Then summary = "No active species records for this inspection."
    MsgBox summary, vbInformation
End Sub
