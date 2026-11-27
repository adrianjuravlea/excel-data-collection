Attribute VB_Name = "modEditor"
Option Explicit

Public Sub PrepareEditor(ByVal form As Object, ByVal entity As String)
    Dim definition As Variant, control As Object, kind As String, cell As Range
    Dim source As String, code As String, optionValue As Variant, parent As Object
    For Each definition In FieldDefinitions(entity)
        Set control = form.Controls("f_" & definition(0))
        kind = definition(2)
        If Left$(kind, 4) = "ref/" Then
            source = Mid$(kind, 5)
            control.Clear
            For Each cell In LookupRange(source).Cells
                code = ValueText(cell.Value2)
                If Len(code) > 0 Then
                    If InStr(1, EntityList, source, vbTextCompare) > 0 Then
                        Set parent = Related(source, code)
                        If Not parent Is Nothing Then
                            If RecordActive(parent) Then control.AddItem code
                        End If
                    Else
                        control.AddItem code
                    End If
                End If
            Next cell
        ElseIf InStr(kind, ",") > 0 Then
            control.Clear
            For Each optionValue In Split(kind, ",")
                control.AddItem optionValue
            Next optionValue
        End If
    Next definition
    ClearEditor form, entity
End Sub

Public Sub ClearEditor(ByVal form As Object, ByVal entity As String)
    Dim definition As Variant
    For Each definition In FieldDefinitions(entity)
        If definition(2) = "bool" Then
            form.Controls("f_" & definition(0)).Value = (definition(0) = "active")
        Else
            form.Controls("f_" & definition(0)).Value = vbNullString
        End If
    Next definition
End Sub

Public Sub LoadEditor(ByVal form As Object, ByVal entity As String, ByVal recordId As String)
    Dim definition As Variant, current As Object, control As Object, parsed As Date
    Dim key As String, text As String, position As Long, present As Boolean
    Set current = Related(entity, recordId)
    If current Is Nothing Then Err.Raise vbObjectError + 101, , "Record ID was not found."
    For Each definition In FieldDefinitions(entity)
        key = definition(0)
        Set control = form.Controls("f_" & key)
        text = Field(current, key)
        Select Case definition(2)
            Case "bool": control.Value = (LCase$(text) = "true" Or text = "1")
            Case "date"
                If ParseDate(current(key), parsed) Then text = Format$(parsed, "yyyy-mm-dd")
                control.Value = text
            Case Else
                If TypeName(control) = "ComboBox" And Len(text) > 0 Then
                    present = False
                    For position = 0 To control.ListCount - 1
                        If StrComp(control.List(position), text, vbTextCompare) = 0 Then
                            present = True
                            text = control.List(position)
                            Exit For
                        End If
                    Next position
                    If Not present Then control.AddItem text
                End If
                control.Value = text
        End Select
    Next definition
End Sub

Private Function ReadEditor(ByVal form As Object, ByVal entity As String) As Object
    Dim record As Object, definition As Variant, value As Variant, parsed As Date, key As String
    Set record = NewMap()
    For Each definition In FieldDefinitions(entity)
        key = definition(0)
        value = form.Controls("f_" & key).Value
        If definition(2) = "date" Then
            If ParseDate(value, parsed) Then value = DateSerialExcel(parsed)
        ElseIf definition(2) = "integer" Or definition(2) = "nonneg" Or definition(2) = "half" Then
            If Len(ValueText(value)) > 0 And IsNumeric(value) Then value = CDbl(value)
        End If
        record.Add key, value
    Next definition
    If entity = "CAMERA_INSPECTIONS" And Len(Field(record, "camera_code")) = 0 Then
        Dim deployment As Object
        Set deployment = Related("CAMERA_DEPLOYMENTS", Field(record, "deployment_id"))
        If Not deployment Is Nothing Then record("camera_code") = Field(deployment, "camera_code")
    End If
    If entity = "FIELD_OBSERVATIONS" Or entity = "CAMERA_DEPLOYMENTS" Then
        If StrComp(Field(record, "coordinate_format"), "Unspecified", vbTextCompare) <> 0 Then
            For Each value In Array("coordinate_n", "coordinate_e")
                If IsNumeric(record(value)) And Len(Field(record, CStr(value))) > 0 Then record(value) = CDbl(record(value))
            Next value
        End If
    End If
    Set ReadEditor = record
End Function

Public Sub ValidateEditor(ByVal form As Object, ByVal entity As String)
    Dim record As Object, item As ListRow, issues As Collection, key As String, rowNumber As Long, message As String, blocked As Boolean
    On Error GoTo Failed
    Set record = ReadEditor(form, entity)
    key = DataTable(entity).ListColumns(1).Name
    Set item = FindRow(entity, Field(record, key))
    If Not item Is Nothing Then rowNumber = item.Range.Row
    If Len(Field(record, key)) = 0 Then record(key) = NextId(entity)
    Set issues = CheckRecord(entity, record, rowNumber)
    message = IssueMessage(issues, blocked)
    If Len(message) = 0 Then message = "No validation issues were found."
    MsgBox message, IIf(blocked, vbExclamation, vbInformation)
    Exit Sub
Failed:
    MsgBox "Validation failed: " & Err.Description, vbCritical
End Sub

Public Sub SaveEditor(ByVal form As Object, ByVal entity As String, ByVal updateExisting As Boolean)
    Dim record As Object, records As ListObject, audit As ListObject, item As ListRow
    Dim issues As Collection, key As String, rowNumber As Long, message As String, blocked As Boolean
    Dim beforeValues As Variant, afterValues() As Variant, i As Long, column As ListColumn
    Dim auditCount As Long, changed As Boolean, created As Boolean, operation As String
    On Error GoTo Failed
    Set records = DataTable(entity): Set audit = DataTable("AUDIT_LOG")
    auditCount = audit.ListRows.Count
    Set record = ReadEditor(form, entity)
    key = records.ListColumns(1).Name
    Set item = FindRow(entity, Field(record, key))
    If updateExisting Then
        If item Is Nothing Then
            MsgBox "Open an existing record before updating.", vbExclamation
            Exit Sub
        End If
        rowNumber = item.Range.Row
        beforeValues = item.Range.Value2
    Else
        If Not item Is Nothing Then
            MsgBox "Clear the form before adding a new record.", vbExclamation
            Exit Sub
        End If
        record(key) = NextId(entity)
    End If
    Set issues = CheckRecord(entity, record, rowNumber)
    message = IssueMessage(issues, blocked)
    If blocked Then
        MsgBox message, vbExclamation
        Exit Sub
    ElseIf issues.Count > 0 Then
        If MsgBox(message & vbCrLf & "Save with these warnings?", vbYesNo + vbDefaultButton2 + vbExclamation) <> vbYes Then Exit Sub
    End If
    ReDim afterValues(1 To 1, 1 To records.ListColumns.Count)
    For Each column In records.ListColumns
        afterValues(1, column.Index) = record(column.Name)
    Next column
    If Not updateExisting Then
        Set item = records.ListRows.Add
        created = True
    End If
    changed = True
    item.Range.Value2 = afterValues
    If updateExisting Then
        For i = 2 To records.ListColumns.Count
            If ValueText(beforeValues(1, i)) <> ValueText(afterValues(1, i)) Then
                operation = "UPDATE"
                If records.ListColumns(i).Name = "active" And Not RecordActive(record) Then operation = "DEACTIVATE"
                WriteAudit entity, Field(record, key), operation, records.ListColumns(i).Name, _
                           ValueText(beforeValues(1, i)), ValueText(afterValues(1, i)), message
            End If
        Next i
    Else
        WriteAudit entity, Field(record, key), "CREATE", "", "", "", message
    End If
    changed = False
    form.Controls("f_" & key).Value = record(key)
    If entity = "CAMERA_INSPECTIONS" Then form.Controls("f_camera_code").Value = record("camera_code")
    MsgBox "Saved " & Field(record, key), vbInformation
    Exit Sub
Failed:
    message = Err.Description
    If changed Then
        On Error Resume Next
        If created Then
            item.Delete
        Else
            item.Range.Value2 = beforeValues
        End If
        Do While audit.ListRows.Count > auditCount
            audit.ListRows(audit.ListRows.Count).Delete
            If Err.Number <> 0 Then Exit Do
        Loop
        On Error GoTo 0
    End If
    MsgBox "The save operation failed: " & message, vbCritical
End Sub
