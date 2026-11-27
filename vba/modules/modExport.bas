Attribute VB_Name = "modExport"
Option Explicit

Private Function CsvCell(ByVal value As Variant) As String
    Dim text As String
    If IsEmpty(value) Or IsNull(value) Then Exit Function
    text = CStr(value)
    If Len(text) > 0 Then CsvCell = """" & Replace(text, """", """""") & """"
End Function

Private Function ExportValue(ByVal value As Variant, ByVal kind As String) As String
    Dim parsed As Date
    If Len(ValueText(value)) = 0 Then Exit Function
    If IsError(value) Then Err.Raise vbObjectError + 110, , "Correct the Excel cell error before exporting."
    Select Case kind
        Case "date"
            If Not ParseDate(value, parsed) Then Err.Raise vbObjectError + 111, , "Correct invalid dates before exporting."
            ExportValue = Format$(parsed, "yyyy-mm-dd")
        Case "bool"
            Select Case LCase$(ValueText(value))
                Case "true", "1": ExportValue = "true"
                Case "false", "0": ExportValue = "false"
                Case Else: Err.Raise vbObjectError + 112, , "Correct invalid Boolean values before exporting."
            End Select
        Case "integer", "nonneg", "half"
            If Not IsNumeric(value) Then Err.Raise vbObjectError + 113, , "Correct invalid numbers before exporting."
            ExportValue = Trim$(Str$(CDbl(value)))
        Case "coord"
            If VarType(value) <> vbString And IsNumeric(value) Then
                ExportValue = Trim$(Str$(CDbl(value)))
            Else
                ExportValue = CStr(value)
            End If
        Case Else: ExportValue = CStr(value)
    End Select
End Function

Private Sub SaveUtf8(ByVal stream As Object, ByVal path As String)
    Dim binary As Object
    Set binary = CreateObject("ADODB.Stream")
    binary.Type = 1
    binary.Open
    stream.Position = 0
    stream.Type = 1
    stream.Position = 3  ' Drop the UTF-8 BOM for PostgreSQL COPY.
    stream.CopyTo binary
    binary.SaveToFile path, 1
    binary.Close
End Sub

Private Function MatchesDate(ByVal entity As String, ByVal record As Object, ByVal lower As Date, ByVal upper As Date) As Boolean
    Dim context As Object, day As Date
    Set context = SearchContext(entity, record)
    If ParseDate(context("date"), day) Then MatchesDate = (day >= lower And day <= upper)
End Function

Private Function SelectedRow(ByVal entity As String, ByVal record As Object, ByVal filter As Boolean, _
                             ByVal lower As Date, ByVal upper As Date) As Boolean
    Dim origin As String, source As ListRow, sourceTable As ListObject, rowNumber As Long
    If Not filter Then
        SelectedRow = True
    ElseIf entity <> "VALIDATION_REPORT" Then
        SelectedRow = MatchesDate(entity, record, lower, upper)
    Else
        origin = Field(record, "record_type")
        If Len(origin) = 0 Or Len(Field(record, "sheet_row")) = 0 Then Exit Function
        Set sourceTable = DataTable(origin)
        rowNumber = CLng(record("sheet_row")) - sourceTable.HeaderRowRange.Row
        If rowNumber > 0 And rowNumber <= sourceTable.ListRows.Count Then
            Set source = sourceTable.ListRows(rowNumber)
            If StrComp(ValueText(source.Range.Cells(1, 1).Value2), Field(record, "record_id"), vbTextCompare) = 0 Then
                SelectedRow = MatchesDate(origin, ReadRow(source, sourceTable), lower, upper)
            End If
        End If
    End If
End Function

Private Sub ExportEntity(ByVal entity As String, ByVal path As String, ByVal filter As Boolean, _
                         ByVal lower As Date, ByVal upper As Date)
    Dim records As ListObject, item As ListRow, column As ListColumn, definitions As Object
    Dim stream As Object, definition As Variant, line() As String, record As Object, kind As String
    Dim failureNumber As Long, failureMessage As String, normalised As Variant
    On Error GoTo Failed
    Set records = DataTable(entity)
    Set definitions = NewMap()
    For Each definition In FieldDefinitions(entity)
        definitions.Add definition(0), definition(2)
    Next definition
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    ReDim line(0 To records.ListColumns.Count - 1)
    For Each column In records.ListColumns
        line(column.Index - 1) = CsvCell(column.Name)
    Next column
    stream.WriteText Join(line, ",") & vbCrLf
    For Each item In records.ListRows
        If HasContent(item) Then
            Set record = ReadRow(item, records)
            If SelectedRow(entity, record, filter, lower, upper) Then
                For Each column In records.ListColumns
                    kind = ""
                    normalised = record(column.Name)
                    If definitions.Exists(column.Name) Then kind = definitions(column.Name)
                    If kind = "coord" And StrComp(Field(record, "coordinate_format"), "Unspecified", vbTextCompare) <> 0 Then
                        If Len(ValueText(normalised)) > 0 And IsNumeric(normalised) Then normalised = CDbl(normalised)
                    End If
                    line(column.Index - 1) = CsvCell(ExportValue(normalised, kind))
                Next column
                stream.WriteText Join(line, ",") & vbCrLf
            End If
        End If
    Next item
    SaveUtf8 stream, path
    stream.Close
    Exit Sub
Failed:
    failureNumber = Err.Number: failureMessage = Err.Description
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    On Error GoTo 0
    Err.Raise failureNumber, , failureMessage
End Sub

Public Function ExportBatch(ByVal directory As String, ByVal recordType As String, ByVal filter As Boolean, _
                            ByVal lower As Date, ByVal upper As Date) As String
    Dim fs As Object, entity As Variant, prefix As String, candidate As String, sequence As Long
    Dim created As Boolean, detail As String
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(directory) Then Err.Raise vbObjectError + 114, , "Choose an existing directory."
    prefix = fs.BuildPath(directory, "wildlife-" & Format$(Now, "yyyymmdd-hhnnss"))
    Do
        sequence = sequence + 1
        candidate = prefix & "-" & Format$(sequence, "000")
    Loop While fs.FolderExists(candidate) Or fs.FileExists(candidate)
    fs.CreateFolder candidate
    created = True
    For Each entity In Split(EntityList & "|VALIDATION_REPORT", "|")
        If Len(recordType) = 0 Or recordType = entity Then
            ExportEntity CStr(entity), fs.BuildPath(candidate, LCase$(entity) & ".csv"), filter, lower, upper
        End If
    Next entity
    WriteAudit "WORKBOOK", "", "EXPORT", "", "", candidate, IIf(filter, "Date filtered", "All dates")
    ExportBatch = candidate
    Exit Function
Failed:
    detail = Err.Description
    On Error Resume Next
    If created Then fs.DeleteFolder candidate, True
    On Error GoTo 0
    MsgBox "Export failed: " & detail, vbCritical
End Function
