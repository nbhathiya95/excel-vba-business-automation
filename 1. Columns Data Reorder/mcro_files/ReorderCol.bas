Attribute VB_Name = "Module1"
Sub ReorderCol()
    Dim currentWorkbook As Workbook
    Dim dataWorkbook As Workbook
    Dim newWorkbook As Workbook
    Dim columnNames As Range
    Dim cell As Range
    Dim columnName As String
    Dim dataSheet As Worksheet
    Dim currentSheet As Worksheet
    Dim newSheet As Worksheet
    Dim columnToCopy As Range
    Dim destinationColumn As Range
    Dim lastColumn As Long
    Dim yesterdayDate As String
    Dim dataFilePath As String
    Dim saveFolderPath As String
    Dim saveFileName As String
    Dim foundColumn As Range
    
    Set currentWorkbook = ThisWorkbook
    Set currentSheet = currentWorkbook.Sheets("Sheet1")
    Set columnNames = currentSheet.Range("A1:A24")
    
    dataFilePath = "..\sample_datafiles\sample_raw_files.xlsx"
    Set dataWorkbook = Workbooks.Open(dataFilePath)
    Set dataSheet = dataWorkbook.Sheets(1)
    
    ' Create a new workbook
    Set newWorkbook = Workbooks.Add
    Set newSheet = newWorkbook.Sheets(1)
    
    For Each cell In columnNames
        columnName = cell.Value
        
        ' Find the column in the data file
        Set foundColumn = dataSheet.Rows(1).Find(What:=columnName, LookIn:=xlValues, LookAt:=xlWhole)
        
        If Not foundColumn Is Nothing Then
            ' Copy the entire column
            Set columnToCopy = dataSheet.Columns(foundColumn.Column)
            'lastColumn = newSheet.Cells(1, newSheet.Columns.count).End(xlToLeft).Column
            'Set destinationColumn = newSheet.Columns(lastColumn + 1)
            ' Set the destination column in the new sheet
            lastColumn = lastColumn + 1
            Set destinationColumn = newSheet.Columns(lastColumn)
            
            columnToCopy.Copy Destination:=destinationColumn
        End If
    Next cell
    
    ' Close the data workbook without saving
    dataWorkbook.Close SaveChanges:=False
    
    ' Save the new workbook with yesterday's date
    yesterdayDate = Format(Date - 1, "yyyy.mm.dd")
    saveFolderPath = "..\After Reorder\"
    saveFileName = "reorderedFile " & yesterdayDate & ".xlsx"
    newWorkbook.SaveAs Filename:=saveFolderPath & saveFileName
    
    ' Close the new workbook
    newWorkbook.Close SaveChanges:=True
    
    ' Notify the user that the task is complete
    MsgBox "Columns copied and new workbook saved as " & saveFileName
    
End Sub
