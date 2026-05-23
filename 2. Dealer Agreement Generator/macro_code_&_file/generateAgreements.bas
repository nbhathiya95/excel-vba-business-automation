Attribute VB_Name = "Module1"
Sub DivideAgreemetFiles()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim folderPath As String
    Dim sourceFilePath As String
    Dim targetFolderPath As String
    Dim nameColumn As Range
    Dim Cell As Range
    Dim newName As String

    Set wb = ThisWorkbook
    Set ws = wb.Sheets("Sheet1")

    Set nameColumn = ws.Range("A:A")

    
    sourceFilePath = "..\sample_agreement\sample_dealer_agreement.docx"
    targetFolderPath = "..\sample_output_agreements\"

    For Each Cell In nameColumn
        If Cell.Value <> "" Then
            newName = Cell.Value & ".docx"

            FileCopy sourceFilePath, targetFolderPath & newName
        End If
    Next Cell

    MsgBox "Files saved successfully!"

End Sub

Sub ReplaceAgreementsValus()

    Dim folderPath As String
    Dim ws As Worksheet
    Dim docApp As Object ' Word.Application
    Dim doc As Object ' Word.Document
    Dim dealerName As String
    Dim uniqueCode As String
    Dim newValue As String
    
    ' Set the folder path containing the DOCX files
    folderPath = "..\sample_output_agreements\"
    
    ' Set reference to your Excel worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1") ' Update sheet name as needed
    
    ' Create a new instance of Word Application
    Set docApp = CreateObject("Word.Application")
    docApp.Visible = False ' Hide Word application
    
    ' Loop through each row in the Excel table
    For Each Row In ws.Range("A2:A" & ws.Cells(ws.Rows.Count, "A").End(xlUp).Row)
        ' Get the dealer name from column A
        dealerName = Row.Value
        
        ' Open the corresponding DOCX file
        Set doc = docApp.Documents.Open(folderPath & dealerName & ".docx")
        
        ' Loop through each column (starting from column B)
        For Each Cell In Row.Offset(0, 1).Resize(1, ws.Cells(Row.Row, ws.Columns.Count).End(xlToLeft).Column - 1)
            ' Get the unique code from the column header
            uniqueCode = ws.Cells(1, Cell.Column).Value
            ' Get the new value from the cell
            newValue = Cell.Text
            
            ' Find and replace unique code with new value in the document
            With doc.Content.Find
                .Text = uniqueCode
                .Replacement.Text = newValue
                .Execute Replace:=2 ' wdReplaceAll
            End With
        Next Cell
        
        ' Save and close the document
        doc.Save
        doc.Close
    Next Row
    
    ' Quit Word application
    docApp.Quit
    
    ' Clean up objects
    Set doc = Nothing
    Set docApp = Nothing

End Sub
