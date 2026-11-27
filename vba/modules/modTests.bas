Attribute VB_Name = "modTests"
Option Explicit

Private Sub Require(ByVal condition As Boolean, ByVal message As String)
    If Not condition Then Err.Raise vbObjectError + 199, , message
End Sub

Public Function RunSmokeTests() As String
    Dim day As Date, form As Object, row As ListRow, record As Object, issues As Collection
    Dim entity As Variant, item As Variant, key As Variant
    Require ParseDate("2024-02-29", day), "Valid ISO date rejected"
    Require Not ParseDate("2026-02-29", day), "Invalid ISO date accepted"
    For Each item In Array("frmMainMenu", "frmSurveySession", "frmFieldObservation", "frmCameraDeployment", _
                           "frmCameraInspection", "frmCameraSpecies", "frmCameraDisturbance", _
                           "frmSearchRecords", "frmValidationReport", "frmExport")
        Set form = VBA.UserForms.Add(CStr(item))
        Unload form
    Next item
    For Each entity In Split(EntityList, "|")
        For Each row In DataTable(CStr(entity)).ListRows
            If HasContent(row) Then
                Set record = ReadRow(row, DataTable(CStr(entity)))
                Set issues = CheckRecord(CStr(entity), record, row.Range.Row)
                For Each item In issues
                    Require item(1) <> "ERROR", CStr(entity) & ": " & item(3)
                Next item
            End If
        Next row
    Next entity
    Set row = FindRow("FIELD_OBSERVATIONS", "SYN-O-01")
    If Not row Is Nothing Then
        Set record = ReadRow(row, DataTable("FIELD_OBSERVATIONS"))
        record("session_id") = "MISSING"
        record("coordinate_format") = "Decimal degrees"
        record("individual_count") = -1
        record("front_length_cm") = 7.3
        Set issues = CheckRecord("FIELD_OBSERVATIONS", record, row.Range.Row)
        Require issues.Count >= 4, "Invalid demonstration row was not fully detected"
    End If
    RunSmokeTests = "PASS"
End Function
