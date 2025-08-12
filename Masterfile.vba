Sub copydata_to_masterfile()

Dim FolderPath As String, Filepath As String, Filename As String
FolderPath = "C:\Users\ABCDE\Desktop\stuff\to master\"
Filepath = FolderPath & "*.xlsx"
Filename = Dir(Filepath)
Dim erow As Long, lastrow As Long, lastcolumn As Long

With Application
    .ScreenUpdating = False
    .EnableEvents = False
End With

Do While Filename <> ""
Dim wb As Workbook
Set wb = Workbooks.Open(FolderPath & Filename)
For counter = 1 To 3
  'Sheets("Sheet1").Select
  wb.Worksheets(counter).Activate
  lastrow = ActiveSheet.Cells(Rows.Count, 1).End(xlUp).Row
  lastcolumn = ActiveSheet.Cells(1, Columns.Count).End(xlToLeft).Column
  Range(Cells(2, 1), Cells(lastrow, lastcolumn)).Copy
  
  'Sheets("Sheet1").Select
  Workbooks("to master.xlsm").Worksheets(counter).Activate
  erow = ActiveSheet.Cells(Rows.Count, 1).End(xlUp).Offset(1, 0).Row
  Cells(erow, 1).Select
  ActiveSheet.Paste
  
  Next
  wb.Close savechanges:=False

Filename = Dir

Loop

erow = ActiveSheet.Cells(Rows.Count, 1).End(xlUp).Offset(1, 0).Row
Cells(erow, 1).Select

End Sub
