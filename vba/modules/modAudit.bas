Attribute VB_Name = "modAudit"
Option Explicit

Public Sub WriteAudit(ByVal entity As String, ByVal recordId As String, ByVal action As String, _
                      ByVal fieldName As String, ByVal previousValue As String, ByVal newValue As String, _
                      Optional ByVal notes As String = "")
    Dim records As ListObject, output As ListRow, userName As String
    Set records = DataTable("AUDIT_LOG")
    userName = Environ$("USERNAME")
    If Len(userName) = 0 Then userName = Application.UserName
    Set output = records.ListRows.Add
    output.Range.NumberFormat = "@"
    output.Range.Value2 = Array(NextId("AUDIT_LOG"), Format$(Now, "yyyy-mm-dd\Thh:nn:ss"), userName, _
                                entity, recordId, action, fieldName, previousValue, newValue, notes)
End Sub
