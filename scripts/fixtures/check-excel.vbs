' Invoked by scripts/excel.mjs on generated files in a private temp folder.
' Use late-bound COM as in make-fixtures.vbs. Never attach to a user's Excel.
Option Explicit
Const xlOpenXMLWorkbook = 51
Dim xl, folder, i, problem
folder = WScript.Arguments(0)
Set xl = CreateObject("Excel.Application")

' Errors inside RunChecks propagate here, stopping the check immediately.
' Always close the private instance before reporting the failure.
On Error Resume Next
RunChecks
If Err.Number <> 0 Then
  problem = Err.Number & " " & Err.Description
  Err.Clear
End If
xl.DisplayAlerts = False
xl.Quit
If Err.Number <> 0 Then problem = problem & " Excel shutdown failed: " & Err.Description
Set xl = Nothing
On Error GoTo 0
If Len(problem) > 0 Then
  WScript.Echo problem
  WScript.Quit 1
End If

Sub RunChecks()
  Dim stem, book
  xl.DisplayAlerts = False
  xl.EnableEvents = False
  xl.AutomationSecurity = 3
  xl.Visible = False
  WScript.Echo "Microsoft Excel " & xl.Version & " build " & xl.Build
  For i = 1 To WScript.Arguments.Count - 1
    stem = folder & "\" & WScript.Arguments(i)
    WScript.Echo "Checking " & stem
    ' Ordinary load, link updates off. Never retry in repair or extract mode.
    Set book = xl.Workbooks.Open(stem & ".xlsx", 0, False)
    CheckBook book, 3, WScript.Arguments(i)
    book.Worksheets(1).Range("C1").Value2 = 5
    book.Worksheets(1).Calculate
    CheckBook book, 5, WScript.Arguments(i)
    book.RemovePersonalInformation = True
    book.SaveAs stem & "-excel.xlsx", xlOpenXMLWorkbook
    book.Close False
    Set book = xl.Workbooks.Open(stem & "-excel.xlsx", 0, True)
    CheckBook book, 5, WScript.Arguments(i)
    book.Close False
  Next
End Sub

Sub CheckBook(book, quantity, kind)
  Dim sheet, label
  label = "Price & <Tax>"
  If kind = "edited" Then label = "Edited & <Tax>"
  Set sheet = book.Worksheets(1)
  If sheet.Name <> "Totals" Then Err.Raise 513, , "Unexpected sheet name"
  If kind = "batch" Or kind = "edited" Then
    If sheet.ChartObjects.Count <> 1 Then Err.Raise 521, , "Chart missing"
    If sheet.ChartObjects(1).Chart.ChartTitle.Text <> "Total" Then Err.Raise 522, , "Chart title changed"
  End If
  If sheet.Range("A1").Value2 <> label Then Err.Raise 514, , "Text changed"
  If Not sheet.Range("A1").Font.Bold Then Err.Raise 515, , "Bold missing"
  If sheet.Range("B1").Value2 <> 12.5 Then Err.Raise 516, , "Price changed"
  If sheet.Range("B1").NumberFormat <> "0.00" Then Err.Raise 517, , "Format changed"
  If sheet.Range("C1").Value2 <> quantity Then Err.Raise 518, , "Quantity changed"
  If sheet.Range("E1").Value2 <> "_x0041_" Then Err.Raise 523, , "Literal text changed"
  If sheet.Range("D1").Formula <> "=B1*C1" Then Err.Raise 519, , "Formula changed"
  If sheet.Range("D1").Value2 <> 12.5 * quantity Then Err.Raise 520, , "Total changed"
End Sub
