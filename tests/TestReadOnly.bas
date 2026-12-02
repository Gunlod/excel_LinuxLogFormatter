Attribute VB_Name = "TestReadOnly"
Option Explicit

Public Sub RunReadOnlyTest(ByVal root As String)
    Dim book As Excel.Workbook, path As String, fs As Object, description As String
    Dim rejected As Boolean
    path = root & "\tests\results\readonly-test.xlsx"
    Set fs = CreateObject("Scripting.FileSystemObject")
    On Error GoTo Failed
    Set book = Application.Workbooks.Add(xlWBATWorksheet)
    book.Worksheets(1).Range("A1").Value2 = "root@host:~# pwd"
    book.SaveAs path, xlOpenXMLWorkbook
    book.Close False
    Set book = Application.Workbooks.Open(path, ReadOnly:=True)
    rejected = ReadOnlyRejected(book.Worksheets(1).Range("A1"))
    TestAssert rejected, "Read-only workbook refusal"
    book.Close False
    fs.DeleteFile path
    Exit Sub
Failed:
    description = Err.Description
    If Not book Is Nothing Then book.Close False
    If fs.FileExists(path) Then fs.DeleteFile path
    Err.Raise vbObjectError + 211, , description
End Sub

Private Function ReadOnlyRejected(ByVal target As Excel.Range) As Boolean
    On Error GoTo Expected
    FormatRange target, False
    Exit Function
Expected:
    ReadOnlyRejected = True
End Function
