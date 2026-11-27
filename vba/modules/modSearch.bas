Attribute VB_Name = "modSearch"
Option Explicit

Public Function SearchContext(ByVal entity As String, ByVal record As Object) As Object
    Dim result As Object, parent As Object, child As ListRow
    Set result = NewMap()
    result.Add "session", Field(record, "session_id")
    result.Add "plot", Field(record, "plot_code")
    result.Add "species", Field(record, "species_code")
    result.Add "camera", Field(record, "camera_code")
    result.Add "date", vbNullString
    Select Case entity
        Case "SURVEY_SESSIONS"
            result("date") = record("survey_date")
            For Each child In DataTable("FIELD_OBSERVATIONS").ListRows
                Set parent = ReadRow(child, DataTable("FIELD_OBSERVATIONS"))
                If RecordActive(parent) And StrComp(Field(parent, "session_id"), Field(record, "session_id"), vbTextCompare) = 0 Then
                    result("species") = result("species") & "|" & Field(parent, "species_code")
                End If
            Next child
        Case "FIELD_OBSERVATIONS"
            Set parent = Related("SURVEY_SESSIONS", Field(record, "session_id"))
            If Not parent Is Nothing Then
                result("plot") = Field(parent, "plot_code")
                result("date") = parent("survey_date")
            End If
        Case "CAMERA_DEPLOYMENTS"
            result("date") = record("installation_date")
        Case "CAMERA_INSPECTIONS"
            result("date") = record("inspection_date")
            Set parent = Related("CAMERA_DEPLOYMENTS", Field(record, "deployment_id"))
            If Not parent Is Nothing Then result("plot") = Field(parent, "plot_code")
            For Each child In DataTable("CAMERA_SPECIES").ListRows
                Set parent = ReadRow(child, DataTable("CAMERA_SPECIES"))
                If RecordActive(parent) And StrComp(Field(parent, "inspection_id"), Field(record, "inspection_id"), vbTextCompare) = 0 Then
                    result("species") = result("species") & "|" & Field(parent, "species_code")
                End If
            Next child
        Case "CAMERA_SPECIES", "CAMERA_DISTURBANCES"
            Set parent = Related("CAMERA_INSPECTIONS", Field(record, "inspection_id"))
            If Not parent Is Nothing Then
                Set parent = SearchContext("CAMERA_INSPECTIONS", parent)
                result("plot") = parent("plot")
                result("camera") = parent("camera")
                result("date") = parent("date")
            End If
    End Select
    Set SearchContext = result
End Function

Public Function SearchDates(ByVal lowerText As String, ByVal upperText As String, _
                            ByRef lower As Date, ByRef upper As Date) As Boolean
    lower = DateSerial(1900, 1, 1): upper = DateSerial(9999, 12, 31)
    If Len(Trim$(lowerText)) > 0 Then
        If Not ParseDate(lowerText, lower) Then Exit Function
    End If
    If Len(Trim$(upperText)) > 0 Then
        If Not ParseDate(upperText, upper) Then Exit Function
    End If
    SearchDates = (lower <= upper)
End Function

Public Function ContextMatches(ByVal context As Object, ByVal form As Object, ByVal lower As Date, ByVal upper As Date) As Boolean
    Dim filter As String, key As Variant, day As Date
    For Each key In Array("session", "plot", "camera", "species")
        filter = Trim$(form.Controls("filter_" & key).Value)
        If Len(filter) > 0 Then
            If key = "species" Then
                If InStr(1, "|" & Field(context, "species") & "|", "|" & filter & "|", vbTextCompare) = 0 Then Exit Function
            ElseIf StrComp(Field(context, CStr(key)), filter, vbTextCompare) <> 0 Then
                Exit Function
            End If
        End If
    Next key
    If Len(Trim$(form.filter_from.Value & form.filter_to.Value)) > 0 Then
        If Not ParseDate(context("date"), day) Then Exit Function
        If day < lower Or day > upper Then Exit Function
    End If
    ContextMatches = True
End Function

Public Sub PopulateSearch(ByVal form As Object)
    Dim lower As Date, upper As Date, entity As Variant, record As Object, context As Object
    Dim item As ListRow, records As ListObject, results As Object, index As Long, parsed As Date
    If Not SearchDates(form.filter_from.Value, form.filter_to.Value, lower, upper) Then
        MsgBox "Enter a valid date range as YYYY-MM-DD.", vbExclamation
        Exit Sub
    End If
    Set results = form.results
    results.Clear
    For Each entity In Split(EntityList, "|")
        If Len(form.recordType.Value) = 0 Or form.recordType.Value = entity Then
            Set records = DataTable(CStr(entity))
            For Each item In records.ListRows
                If HasContent(item) And Len(ValueText(item.Range.Cells(1, 1).Value2)) > 0 Then
                    Set record = ReadRow(item, records)
                    Set context = SearchContext(CStr(entity), record)
                    If ContextMatches(context, form, lower, upper) Then
                        results.AddItem CStr(entity)
                        index = results.ListCount - 1
                        results.List(index, 1) = ValueText(item.Range.Cells(1, 1).Value2)
                        results.List(index, 2) = Field(context, "plot")
                        If ParseDate(context("date"), parsed) Then results.List(index, 3) = Format$(parsed, "yyyy-mm-dd")
                        results.List(index, 4) = IIf(RecordActive(record), "Active", "Inactive")
                    End If
                End If
            Next item
        End If
    Next entity
End Sub
