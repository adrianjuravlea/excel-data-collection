Attribute VB_Name = "modValidation"
Option Explicit

Public Sub AddIssue(ByVal issues As Collection, ByVal rule As String, ByVal key As String, _
                    ByVal message As String, Optional ByVal severity As String = "ERROR")
    issues.Add Array(rule, severity, key, message)
End Sub

Public Function ParseDate(ByVal inputValue As Variant, ByRef parsed As Date) As Boolean
    Dim value As String, yearPart As Long, monthPart As Long, dayPart As Long
    On Error GoTo InvalidDate
    value = ValueText(inputValue)
    If Len(value) = 0 Then Exit Function
    If VarType(inputValue) = vbDate Then
        parsed = inputValue
    ElseIf VarType(inputValue) <> vbString And IsNumeric(inputValue) Then
        If CDbl(inputValue) <> Fix(CDbl(inputValue)) Or CDbl(inputValue) = 60 Then Exit Function
        If CDbl(inputValue) < 60 Then
            parsed = DateSerial(1899, 12, 31) + CDbl(inputValue)
        Else
            parsed = CDate(inputValue)
        End If
    Else
        If Not value Like "####-##-##" Then Exit Function
        yearPart = CLng(Left$(value, 4))
        monthPart = CLng(Mid$(value, 6, 2))
        dayPart = CLng(Right$(value, 2))
        parsed = DateSerial(yearPart, monthPart, dayPart)
        If Format$(parsed, "yyyy-mm-dd") <> value Then Exit Function
    End If
    ParseDate = (parsed >= DateSerial(1900, 1, 1))
InvalidDate:
End Function

Public Function DateSerialExcel(ByVal dateValue As Date) As Double
    DateSerialExcel = CDbl(dateValue)
    If dateValue < DateSerial(1900, 3, 1) Then DateSerialExcel = DateSerialExcel - 1
End Function

Private Function IsNumber(ByVal value As Variant) As Boolean
    If IsError(value) Or VarType(value) = vbBoolean Then Exit Function
    IsNumber = IsNumeric(value) And Len(ValueText(value)) > 0
End Function

Private Function ContainsCode(ByVal source As String, ByVal code As String) As Boolean
    Dim cell As Range, values As Range, parent As Object
    If InStr(1, EntityList, source, vbTextCompare) > 0 Then
        Set parent = Related(source, code)
        If Not parent Is Nothing Then ContainsCode = RecordActive(parent)
        Exit Function
    End If
    Set values = LookupRange(source)
    For Each cell In values.Cells
        If StrComp(ValueText(cell.Value2), code, vbTextCompare) = 0 Then
            ContainsCode = True
            Exit Function
        End If
    Next cell
End Function

Private Sub RequireOther(ByVal record As Object, ByVal issues As Collection, ByVal codeField As String, _
                         ByVal code As String, ByVal otherField As String)
    If StrComp(Field(record, codeField), code, vbTextCompare) = 0 And Len(Field(record, otherField)) = 0 Then
        AddIssue issues, "OTHER", otherField, "Enter a description for Other."
    End If
End Sub

Private Sub Paired(ByVal record As Object, ByVal issues As Collection, ByVal first As String, ByVal second As String, _
                   Optional ByVal severity As String = "ERROR")
    If (Len(Field(record, first)) = 0) Xor (Len(Field(record, second)) = 0) Then
        AddIssue issues, "PAIR", first & " / " & second, "Enter both paired values.", severity
    End If
End Sub

Private Sub CheckCoordinates(ByVal record As Object, ByVal issues As Collection)
    Dim northern As String, eastern As String, notation As String
    northern = Field(record, "coordinate_n")
    eastern = Field(record, "coordinate_e")
    notation = Field(record, "coordinate_format")
    Paired record, issues, "coordinate_n", "coordinate_e"
    If Len(northern & eastern) = 0 Then Exit Sub
    If Len(notation) = 0 Then
        AddIssue issues, "COORDINATE", "coordinate_format", "Choose the coordinate format."
    ElseIf StrComp(notation, "Projected", vbTextCompare) = 0 Or StrComp(notation, "Decimal degrees", vbTextCompare) = 0 Then
        If Not IsNumber(northern) Or Not IsNumber(eastern) Then
            AddIssue issues, "COORDINATE", "coordinate_n / coordinate_e", "Enter both coordinates as numbers."
        ElseIf StrComp(notation, "Decimal degrees", vbTextCompare) = 0 Then
            If Abs(CDbl(northern)) > 90 Or Abs(CDbl(eastern)) > 180 Then
                AddIssue issues, "COORDINATE", "coordinate_n / coordinate_e", "Latitude must be -90 to 90 and longitude -180 to 180."
            End If
        End If
        If StrComp(notation, "Projected", vbTextCompare) = 0 And Len(Field(record, "coordinate_crs")) = 0 Then
            AddIssue issues, "COORDINATE", "coordinate_crs", "Identify the projected coordinate reference system."
        End If
    End If
End Sub

Private Sub CheckDuplicate(ByVal entity As String, ByVal record As Object, ByVal recordId As String, _
                           ByVal currentRow As Long, ByVal issues As Collection)
    Dim records As ListObject, item As ListRow, other As Object, key As Variant, matching As Boolean
    Dim keys As String, otherId As String
    Set records = DataTable(entity)
    Select Case entity
        Case "FIELD_OBSERVATIONS": keys = "session_id|species_code|species_other|presence_code|gps_point_code"
        Case "CAMERA_DEPLOYMENTS": keys = "camera_code|installation_date"
    End Select
    For Each item In records.ListRows
        If item.Range.Row <> currentRow And HasContent(item) Then
            otherId = ValueText(item.Range.Cells(1, 1).Value2)
            If Len(recordId) > 0 And StrComp(otherId, recordId, vbTextCompare) = 0 Then
                AddIssue issues, "DUPLICATE_ID", records.ListColumns(1).Name, "Identifier already in use."
                Exit Sub
            End If
            If Len(keys) > 0 And RecordActive(record) Then
                Set other = ReadRow(item, records)
                matching = RecordActive(other)
                For Each key In Split(keys, "|")
                    If StrComp(Field(record, CStr(key)), Field(other, CStr(key)), vbTextCompare) <> 0 Then matching = False
                Next key
                If matching Then
                    If entity = "CAMERA_DEPLOYMENTS" Then
                        AddIssue issues, "DUPLICATE", Replace(keys, "|", " / "), "Camera already has a deployment on this date."
                    Else
                        AddIssue issues, "DUPLICATE", Replace(keys, "|", " / "), "Review possible duplicate field observation.", "WARNING"
                    End If
                    Exit Sub
                End If
            End If
        End If
    Next item
End Sub

Private Sub CheckRelationships(ByVal entity As String, ByVal record As Object, ByVal issues As Collection)
    Dim parent As Object, startDate As Date, endDate As Date, installDate As Date, inspectionDate As Date
    Dim item As ListRow, childSheet As String, childField As String, recordId As String
    Select Case entity
        Case "SURVEY_SESSIONS"
            childSheet = "FIELD_OBSERVATIONS": childField = "session_id"
        Case "FIELD_OBSERVATIONS"
            CheckCoordinates record, issues
            RequireOther record, issues, "species_code", "OTHER", "species_other"
            RequireOther record, issues, "presence_code", "A", "presence_other"
            Paired record, issues, "sex_age_code", "sex_age_count"
            Paired record, issues, "front_length_cm", "front_width_cm", "WARNING"
            Paired record, issues, "hind_length_cm", "hind_width_cm", "WARNING"
            If IsNumber(Field(record, "individual_count")) And IsNumber(Field(record, "sex_age_count")) Then
                If CDbl(Field(record, "sex_age_count")) > CDbl(Field(record, "individual_count")) Then
                    AddIssue issues, "COUNT", "sex_age_count", "Sex or age count exceeds the reported total."
                End If
            End If
        Case "CAMERA_DEPLOYMENTS"
            childSheet = "CAMERA_INSPECTIONS": childField = "deployment_id"
            CheckCoordinates record, issues
            Paired record, issues, "monitoring_start", "monitoring_end"
            If ParseDate(record("monitoring_start"), startDate) And ParseDate(record("monitoring_end"), endDate) Then
                If endDate < startDate Then AddIssue issues, "PERIOD", "monitoring_end", "End precedes start."
                If ParseDate(record("installation_date"), installDate) Then
                    If startDate < installDate Then AddIssue issues, "PERIOD", "monitoring_start", "Start precedes installation."
                End If
            End If
            If Len(Field(record, "deployment_id")) > 0 Then
                For Each item In DataTable("CAMERA_INSPECTIONS").ListRows
                    Set parent = ReadRow(item, DataTable("CAMERA_INSPECTIONS"))
                    If RecordActive(parent) And StrComp(Field(parent, "deployment_id"), Field(record, "deployment_id"), vbTextCompare) = 0 Then
                        If StrComp(Field(parent, "camera_code"), Field(record, "camera_code"), vbTextCompare) <> 0 Then
                            AddIssue issues, "CAMERA", "camera_code", "The new camera code would conflict with an existing inspection."
                        End If
                        If ParseDate(parent("inspection_date"), inspectionDate) And ParseDate(record("installation_date"), installDate) Then
                            If installDate > inspectionDate Then AddIssue issues, "DATE_ORDER", "installation_date", "The new installation date follows an existing inspection."
                        End If
                    End If
                Next item
            End If
        Case "CAMERA_INSPECTIONS"
            childSheet = "CAMERA_SPECIES": childField = "inspection_id"
            Set parent = Related("CAMERA_DEPLOYMENTS", Field(record, "deployment_id"))
            If Not parent Is Nothing Then
                If StrComp(Field(record, "camera_code"), Field(parent, "camera_code"), vbTextCompare) <> 0 Then
                    AddIssue issues, "CAMERA", "camera_code", "Camera code must match the deployment."
                End If
                If ParseDate(record("inspection_date"), inspectionDate) And ParseDate(parent("installation_date"), installDate) Then
                    If inspectionDate < installDate Then AddIssue issues, "DATE_ORDER", "inspection_date", "Inspection precedes installation."
                    If ParseDate(parent("monitoring_start"), startDate) And ParseDate(parent("monitoring_end"), endDate) Then
                        If inspectionDate < startDate Or inspectionDate > endDate Then
                            AddIssue issues, "PERIOD", "inspection_date", "Inspection falls outside the planned monitoring period.", "WARNING"
                        End If
                    End If
                End If
            End If
        Case "CAMERA_SPECIES": RequireOther record, issues, "species_code", "OTHER", "species_other"
        Case "CAMERA_DISTURBANCES": RequireOther record, issues, "disturbance_code", "OTHER", "disturbance_other"
    End Select
    If entity = "SURVEY_SESSIONS" Then Paired record, issues, "weather_duration", "weather_duration_unit"
    If Len(childSheet) > 0 And Not RecordActive(record) Then
        recordId = Field(record, CStr(DataTable(entity).ListColumns(1).Name))
        If Len(recordId) = 0 Then Exit Sub
        CheckActiveChildren childSheet, childField, recordId, issues
        If entity = "CAMERA_INSPECTIONS" Then CheckActiveChildren "CAMERA_DISTURBANCES", childField, recordId, issues
    End If
End Sub

Private Sub CheckActiveChildren(ByVal entity As String, ByVal key As String, ByVal recordId As String, ByVal issues As Collection)
    Dim item As ListRow, child As Object
    For Each item In DataTable(entity).ListRows
        Set child = ReadRow(item, DataTable(entity))
        If RecordActive(child) And StrComp(Field(child, key), recordId, vbTextCompare) = 0 Then
            AddIssue issues, "ACTIVE_CHILD", "active", "Deactivate the related " & Replace(LCase$(entity), "_", " ") & " first."
            Exit Sub
        End If
    Next item
End Sub

Public Function CheckRecord(ByVal entity As String, ByVal record As Object, ByVal currentRow As Long) As Collection
    Dim issues As New Collection, definition As Variant, kind As String, key As String, value As String
    Dim number As Double, parsed As Date, optionValue As Variant, accepted As Boolean
    For Each definition In FieldDefinitions(entity)
        key = definition(0): kind = definition(2): value = Field(record, key)
        If IsError(record(key)) Then
            AddIssue issues, "CELL_ERROR", key, "Correct the Excel cell error."
        ElseIf Len(value) = 0 Then
            If Len(definition(3)) > 0 Or kind = "id" Then AddIssue issues, "REQUIRED", key, definition(1) & " is required."
        ElseIf Left$(kind, 4) = "ref/" Then
            ' Inactive historical records retain their parent references.
            If RecordActive(record) Or InStr(1, EntityList, Mid$(kind, 5), vbTextCompare) = 0 Then
                If Not ContainsCode(Mid$(kind, 5), value) Then AddIssue issues, "REFERENCE", key, "Select an existing code or active parent record."
            ElseIf Related(Mid$(kind, 5), value) Is Nothing Then
                AddIssue issues, "REFERENCE", key, "The historical parent record is missing."
            End If
        ElseIf kind = "date" Then
            If Not ParseDate(record(key), parsed) Then AddIssue issues, "DATE", key, "Enter a real date as YYYY-MM-DD."
        ElseIf kind = "bool" Then
            If LCase$(value) <> "true" And LCase$(value) <> "false" And value <> "0" And value <> "1" Then
                AddIssue issues, "BOOLEAN", key, "Use TRUE or FALSE."
            End If
        ElseIf kind = "integer" Or kind = "nonneg" Or kind = "half" Then
            If Not IsNumber(record(key)) Then
                AddIssue issues, "NUMBER", key, "Enter a number."
            Else
                number = CDbl(record(key))
                If number < 0 Or number > 999999999999999# Then
                    AddIssue issues, "NUMBER", key, "Enter a nonnegative value within Excel's exact precision."
                ElseIf kind = "integer" And Fix(number) <> number Then
                    AddIssue issues, "INTEGER", key, "Enter a whole number."
                ElseIf kind = "half" And (number = 0 Or Fix(number * 2) <> number * 2) Then
                    AddIssue issues, "MEASUREMENT", key, "Enter a positive multiple of 0.5 cm."
                End If
            End If
        ElseIf InStr(kind, ",") > 0 Then
            accepted = False
            For Each optionValue In Split(kind, ",")
                If StrComp(value, CStr(optionValue), vbTextCompare) = 0 Then accepted = True
            Next optionValue
            If Not accepted Then AddIssue issues, "OPTION", key, "Choose a listed option."
        End If
    Next definition
    CheckRelationships entity, record, issues
    CheckDuplicate entity, record, Field(record, CStr(DataTable(entity).ListColumns(1).Name)), currentRow, issues
    Set CheckRecord = issues
End Function

Public Function IssueMessage(ByVal issues As Collection, ByRef blocked As Boolean) As String
    Dim item As Variant, output As String
    For Each item In issues
        If item(1) = "ERROR" Then blocked = True
        output = output & item(1) & " | " & item(2) & " | " & item(3) & vbCrLf
    Next item
    IssueMessage = output
End Function

Public Sub ValidateWorkbook()
    Dim entity As Variant, records As ListObject, report As ListObject, item As ListRow
    Dim issues As Collection, detail As Variant, record As Object, output As ListRow
    On Error GoTo Failed
    Set report = DataTable("VALIDATION_REPORT")
    Do While report.ListRows.Count > 0
        report.ListRows(1).Delete
    Loop
    For Each entity In Split(EntityList, "|")
        Set records = DataTable(CStr(entity))
        For Each item In records.ListRows
            If HasContent(item) Then
                Set record = ReadRow(item, records)
                Set issues = CheckRecord(CStr(entity), record, item.Range.Row)
                For Each detail In issues
                    Set output = AppendRow(report, Array(entity, Field(record, CStr(records.ListColumns(1).Name)), _
                        detail(0), detail(1), detail(2), detail(3), item.Range.Row))
                Next detail
            End If
        Next item
    Next entity
    WriteAudit "WORKBOOK", "", "VALIDATE", "", "", "", CStr(report.ListRows.Count) & " issues"
    Application.Calculate
    Exit Sub
Failed:
    MsgBox "Validation could not finish: " & Err.Description, vbCritical
End Sub
