Sub whereTOSave(sheetname)
Dim sFilename As String
sFilename = sheetname & ".xlsx" 'You can give a nem to save
Workbooks.Add
'Saving the Workbook
ActiveWorkbook.SaveAs ThisWorkbook.Path & "\" & sFilename
Sheets("Sheet1").Name = "Table_info"
End Sub

Sub Button1_Click()
 Set sh1 = ThisWorkbook.Sheets("SRC TO STG Test Cases")
 sh1.Range("A:Z").ClearContents
 MsgBox ("Sheet Cleared")
End Sub
Sub Button4_Click()
 Set sh1 = ThisWorkbook.Sheets("STGTOODS Test Cases")
 sh1.Range("A:Z").ClearContents
 MsgBox ("STG TO ODS Sheet Cleared")
End Sub

Sub STG_TO_TGT()
 Dim sh As Worksheet
 Dim sh1 As Worksheet
 Dim sh2 As Worksheet
 Dim tname As String
 Dim row As String
 Dim j As Integer
 Dim n As Integer
 Dim wb As Workbook
Dim ws As Worksheet

    Set sh = ThisWorkbook.Sheets("Table Names")
    Dim k As Long
    k = sh.Range("B1", sh.Range("B1").End(xlDown)).Rows.Count
    sheetname = sh.Cells(1, 5)
    'MsgBox sheetname
    Call whereTOSave(sheetname)
   
  ' Workbooks.Open Filename:=ThisWorkbook.Path & "\" & sheetname
    Set wb = ActiveWorkbook
    'MsgBox ActiveWorkbook.Name
    
    'Set sh1 = ThisWorkbook.Sheets(ThisWorkbook.Path & "\" & sheetname)
     j = 2
     For i = 2 To k
    tname = sh.Cells(i, 9)
    Sname = sh.Cells(i, 10)
    Trule_Count = sh.Cells(i, 11)
    
Set sh1 = wb.Sheets.Add(After:=Sheets(Sheets.Count))
'MsgBox tname
sh1.Name = tname
Set sh2 = wb.Sheets("Table_info")
'sh2.Cells(i + 5, 10) = tname
wb.Sheets("Table_info").Cells(6, 10) = "Table Name"
wb.Sheets("Table_info").Cells(6, 10).Font.Bold = True
wb.Sheets("Table_info").Cells(6, 10).Interior.ColorIndex = 4
    '  End
        
 wb.Sheets(sh1.Name).Hyperlinks.Add Anchor:=Sheets("Table_info").Cells(i + 5, 10), Address:="", SubAddress:= _
                    sh1.Name & "!A1", TextToDisplay:=tname

   'Set sh1 = wb.Sheets(ws.Name)
   'row = ActiveCell.row
    ' Set sh1 = wb.Sheets(activeworksheet.Name)
     sh1.Cells(j, 1).Formula = "TS_01_TC_" & j - 1 & "_" & tname
     sh1.Cells(j, 2).Value = "Data Validation"
     sh1.Cells(j + 1, 1).Formula = "TS_02_TC_" & j & "_" & tname
     sh1.Cells(j + 1, 2).Value = "Record Count"
     sh1.Cells(j + 1, 3).Value = "select count(*) from " & tname & Chr(10) & " select Count(*) from " & Sname
      
     sh1.Cells(j + 2, 1).Formula = "TS_03_TC_" & j + 1 & "_" & tname
     sh1.Cells(j + 2, 2).Value = "Data Comapare"
     sh1.Cells(j + 3, 1).Formula = "TS_04_TC_" & j + 2 & "_" & tname
     sh1.Cells(j + 3, 2).Value = "Data Quality"
     sh1.Cells(j + 4, 1).Formula = "TS_04_TC_" & j + 3 & "_" & tname
     sh1.Cells(j + 4, 2).Value = "Data Quality"
       For S = 1 To Trule_Count
       sh1.Cells(j + 4 + S, 1).Formula = "TS_05_TC_" & j + 4 & "_" & tname
     sh1.Cells(j + 4 + S, 2).Value = "Transformation Rules"

     Next S
     'j = j + 5 + S
     
     
     
 
Next i
 wb.Worksheets("Table_info").Activate
 wb.Save
'wb.Close
MsgBox ("Test Cases Are Generated Champ ! Check in STGTOODS Test Cases ;)")
End Sub