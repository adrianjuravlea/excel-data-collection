Attribute VB_Name = "modCameraReporting"
Option Explicit

Public Function CameraSpeciesSummary(ByVal inspectionId As String) As String
    Dim observations As ListObject, item As ListRow, record As Object
    Dim part As String, text As String
    Set observations = DataTable("CAMERA_SPECIES")
    For Each item In observations.ListRows
        Set record = ReadRow(item, observations)
        If RecordActive(record) And StrComp(Field(record, "inspection_id"), inspectionId, vbTextCompare) = 0 Then
            part = Field(record, "individual_count") & Field(record, "species_code")
            If Field(record, "species_code") = "OTHER" Then part = part & " (" & Field(record, "species_other") & ")"
            If Len(text) > 0 Then text = text & "; "
            text = text & part
        End If
    Next item
    CameraSpeciesSummary = text
End Function
