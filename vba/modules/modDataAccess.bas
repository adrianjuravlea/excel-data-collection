Attribute VB_Name = "modDataAccess"
Option Explicit

Public Const EntityList As String = "SURVEY_SESSIONS|FIELD_OBSERVATIONS|CAMERA_DEPLOYMENTS|CAMERA_INSPECTIONS|CAMERA_SPECIES|CAMERA_DISTURBANCES"

Public Function DataTable(ByVal entity As String) As ListObject
    Set DataTable = ThisWorkbook.Worksheets(entity).ListObjects(1)
End Function

Public Function NewMap() As Object
    Set NewMap = CreateObject("Scripting.Dictionary")
    NewMap.CompareMode = vbTextCompare
End Function

Public Function ReadRow(ByVal item As ListRow, ByVal records As ListObject) As Object
    Dim result As Object, column As ListColumn
    Set result = NewMap()
    For Each column In records.ListColumns
        result.Add column.Name, item.Range.Cells(1, column.Index).Value2
    Next column
    Set ReadRow = result
End Function

Public Function ValueText(ByVal value As Variant) As String
    If IsError(value) Then
        ValueText = "#CELL_ERROR"
    ElseIf Not IsNull(value) And Not IsEmpty(value) Then
        ValueText = Trim$(CStr(value))
    End If
End Function

Public Function Field(ByVal record As Object, ByVal key As String) As String
    If record.Exists(key) Then Field = ValueText(record(key))
End Function

Public Function FindRow(ByVal entity As String, ByVal recordId As String) As ListRow
    Dim item As ListRow
    If Len(recordId) = 0 Then Exit Function
    For Each item In DataTable(entity).ListRows
        If StrComp(ValueText(item.Range.Cells(1, 1).Value2), recordId, vbTextCompare) = 0 Then
            Set FindRow = item
            Exit Function
        End If
    Next item
End Function

Public Function Related(ByVal entity As String, ByVal recordId As String) As Object
    Dim item As ListRow
    Set item = FindRow(entity, recordId)
    If Not item Is Nothing Then Set Related = ReadRow(item, DataTable(entity))
End Function

Public Function RecordActive(ByVal record As Object) As Boolean
    RecordActive = (LCase$(Field(record, "active")) = "true" Or Field(record, "active") = "1")
End Function

Public Function NextId(ByVal entity As String) As String
    ' IDs remain stable after deactivation. One editor should write to the workbook at a time.
    Dim candidate As String, sequence As Long, item As ListRow
    Dim prefix As String
    prefix = Split(entity, "_")(0) & "-" & Format$(Now, "yyyymmddhhnnss") & "-"
    Do
        sequence = sequence + 1
        candidate = prefix & Format$(sequence, "000")
        Set item = FindRow(entity, candidate)
    Loop Until item Is Nothing
    NextId = candidate
End Function

Public Function FieldDefinitions(ByVal entity As String) As Collection
    Dim entries As New Collection, item As ListRow
    For Each item In DataTable("DATA_DICTIONARY").ListRows
        If item.Range.Cells(1, 1).Value2 = entity Then
            entries.Add Array(CStr(item.Range.Cells(1, 2).Value2), CStr(item.Range.Cells(1, 3).Value2), _
                              CStr(item.Range.Cells(1, 4).Value2), CStr(item.Range.Cells(1, 5).Value2))
        End If
    Next item
    Set FieldDefinitions = entries
End Function

Public Function LookupRange(ByVal source As String) As Range
    Set LookupRange = ThisWorkbook.Names("list_" & LCase$(source)).RefersToRange
End Function

Public Function AppendRow(ByVal records As ListObject, ByVal values As Variant) As ListRow
    Dim target As ListRow
    Set target = records.ListRows.Add
    target.Range.Value2 = values
    Set AppendRow = target
End Function

Public Function HasContent(ByVal item As ListRow) As Boolean
    HasContent = Application.WorksheetFunction.CountA(item.Range) > 0
End Function
