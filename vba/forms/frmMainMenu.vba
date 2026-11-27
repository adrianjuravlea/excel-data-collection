Option Explicit
Private Sub cmdSurvey_Click()
    OpenEditor "SURVEY_SESSIONS"
End Sub
Private Sub cmdField_Click()
    OpenEditor "FIELD_OBSERVATIONS"
End Sub
Private Sub cmdDeployment_Click()
    OpenEditor "CAMERA_DEPLOYMENTS"
End Sub
Private Sub cmdInspection_Click()
    OpenEditor "CAMERA_INSPECTIONS"
End Sub
Private Sub cmdSearch_Click()
    OpenSearch
End Sub
Private Sub cmdValidation_Click()
    ValidateWorkbook
    frmValidationReport.Show
End Sub
Private Sub cmdDashboard_Click()
    Hide
    RefreshDashboard
    Unload Me
End Sub
Private Sub cmdExport_Click()
    frmExport.Show
End Sub
Private Sub cmdHelp_Click()
    MsgBox "Use YYYY-MM-DD for dates. Enter coordinates in the selected format. " & _
        "Open existing records in Search. Uncheck Active and update to deactivate. " & _
        "For full instructions see docs/user_guide.md.", vbInformation
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
