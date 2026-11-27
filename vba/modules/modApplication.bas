Attribute VB_Name = "modApplication"
Option Explicit

Public Sub ShowMainMenu()
    frmMainMenu.Show
End Sub

Public Sub OpenEditor(ByVal entity As String, Optional ByVal recordId As String = "", Optional ByVal parentId As String = "")
    Dim form As Object, formName As String
    On Error GoTo Failed
    Select Case entity
        Case "SURVEY_SESSIONS": formName = "frmSurveySession"
        Case "FIELD_OBSERVATIONS": formName = "frmFieldObservation"
        Case "CAMERA_DEPLOYMENTS": formName = "frmCameraDeployment"
        Case "CAMERA_INSPECTIONS": formName = "frmCameraInspection"
        Case "CAMERA_SPECIES": formName = "frmCameraSpecies"
        Case "CAMERA_DISTURBANCES": formName = "frmCameraDisturbance"
        Case Else: Err.Raise vbObjectError + 100, , "Unknown record type."
    End Select
    Set form = VBA.UserForms.Add(formName)
    If Len(recordId) > 0 Then LoadEditor form, entity, recordId
    If Len(parentId) > 0 Then form.Controls("f_inspection_id").Value = parentId
    form.Show
    Exit Sub
Failed:
    MsgBox "The editor could not open: " & Err.Description, vbExclamation
End Sub

Public Sub OpenSearch(Optional ByVal entity As String = "")
    Dim form As Object
    Set form = VBA.UserForms.Add("frmSearchRecords")
    If Len(entity) > 0 Then form.Controls("recordType").Value = entity
    form.Show
End Sub

Public Sub RefreshDashboard()
    Application.CalculateFull
    ThisWorkbook.Worksheets("DASHBOARD").Activate
End Sub
