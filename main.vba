Sub FillWordTemplatesFromExcel()
    '=====================================================================
    ' Excel to Word Template Automation
    ' This macro reads data from Excel and fills Word templates
    '=====================================================================
    
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim field1Value As String
    Dim field2Value As String
    Dim wordTemplatePath As String
    Dim outputFolderPath As String
    Dim outputFileName As String
    Dim wordApp As Object
    Dim wordDoc As Object
    
    ' Configuration - UPDATE THESE PATHS
    wordTemplatePath = "C:\Templates\YourTemplate.docx"  ' Path to your Word template
    outputFolderPath = "C:\Output\"  ' Folder where generated documents will be saved
    
    ' Set the active worksheet (or specify by name)
    Set ws = ActiveSheet
    ' Alternative: Set ws = ThisWorkbook.Worksheets("SheetName")
    
    ' Find the last row with data (assumes data starts in row 2, headers in row 1)
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Check if template file exists
    If Dir(wordTemplatePath) = "" Then
        MsgBox "Word template not found at: " & wordTemplatePath, vbCritical
        Exit Sub
    End If
    
    ' Check if output folder exists, create if it doesn't
    If Dir(outputFolderPath, vbDirectory) = "" Then
        MkDir outputFolderPath
    End If
    
    ' Create Word application object
    Set wordApp = CreateObject("Word.Application")
    wordApp.Visible = False  ' Set to True if you want to see Word working
    
    ' Loop through each row of data (starting from row 2, assuming row 1 has headers)
    For i = 2 To lastRow
        ' Read values from Excel columns (adjust column letters as needed)
        field1Value = ws.Cells(i, "A").Value  ' Column A
        field2Value = ws.Cells(i, "B").Value  ' Column B
        
        ' Skip empty rows
        If field1Value <> "" Or field2Value <> "" Then
            ' Generate unique output filename
            outputFileName = outputFolderPath & "Document_" & i - 1 & "_" & _
                           Replace(field1Value, " ", "_") & ".docx"
            
            ' Fill the Word template
            If FillWordTemplate(wordApp, wordTemplatePath, outputFileName, field1Value, field2Value) Then
                Debug.Print "Successfully created: " & outputFileName
            Else
                Debug.Print "Failed to create: " & outputFileName
            End If
        End If
    Next i
    
    ' Close Word application
    wordApp.Quit
    Set wordApp = Nothing
    
    MsgBox "Document generation completed! Check the output folder: " & outputFolderPath, vbInformation
End Sub

Function FillWordTemplate(wordApp As Object, templatePath As String, outputPath As String, field1 As String, field2 As String) As Boolean
    '=====================================================================
    ' Function to fill Word template with data using Content Controls
    ' Optimized for Content Controls method
    '=====================================================================
    
    On Error GoTo ErrorHandler
    
    Dim wordDoc As Object
    Dim cc As Object
    
    ' Open the template document
    Set wordDoc = wordApp.Documents.Open(templatePath)
    
    ' Fill Content Controls by Title
    ' Loop through all content controls and fill based on title
    For Each cc In wordDoc.ContentControls
        Select Case LCase(cc.Title)  ' Convert to lowercase for case-insensitive matching
            Case "field1", "name", "firstname"  ' Common variations - UPDATE to match your template
                cc.Range.Text = field1
                Debug.Print "Filled '" & cc.Title & "' with: " & field1
                
            Case "field2", "position", "title", "role"  ' Common variations - UPDATE to match your template
                cc.Range.Text = field2
                Debug.Print "Filled '" & cc.Title & "' with: " & field2
                
            Case Else
                Debug.Print "Unmatched Content Control: '" & cc.Title & "'"
        End Select
    Next cc
    
    ' Save the document
    wordDoc.SaveAs2 outputPath
    wordDoc.Close
    
    FillWordTemplate = True
    Exit Function
    
ErrorHandler:
    FillWordTemplate = False
    Debug.Print "Error filling template: " & Err.Description
    If Not wordDoc Is Nothing Then
        wordDoc.Close SaveChanges:=False
    End If
End Function

Function FillWordTemplateWithBookmarks(wordApp As Object, templatePath As String, outputPath As String, field1 As String, field2 As String) As Boolean
    '=====================================================================
    ' Alternative function to fill Word template using Bookmarks
    '=====================================================================
    
    On Error GoTo ErrorHandler
    
    Dim wordDoc As Object
    
    ' Open the template document
    Set wordDoc = wordApp.Documents.Open(templatePath)
    
    ' Fill bookmarks (UPDATE bookmark names to match your template)
    If wordDoc.Bookmarks.Exists("Bookmark1") Then
        wordDoc.Bookmarks("Bookmark1").Range.Text = field1
    End If
    
    If wordDoc.Bookmarks.Exists("Bookmark2") Then
        wordDoc.Bookmarks("Bookmark2").Range.Text = field2
    End If
    
    ' Save the document
    wordDoc.SaveAs2 outputPath
    wordDoc.Close
    
    FillWordTemplateWithBookmarks = True
    Exit Function
    
ErrorHandler:
    FillWordTemplateWithBookmarks = False
    If Not wordDoc Is Nothing Then
        wordDoc.Close SaveChanges:=False
    End If
End Function

Function FillWordTemplateWithFind(wordApp As Object, templatePath As String, outputPath As String, field1 As String, field2 As String) As Boolean
    '=====================================================================
    ' Alternative function using Find & Replace for placeholders
    '=====================================================================
    
    On Error GoTo ErrorHandler
    
    Dim wordDoc As Object
    
    ' Open the template document
    Set wordDoc = wordApp.Documents.Open(templatePath)
    
    ' Replace placeholders with actual values
    ' UPDATE these placeholder text strings to match your template
    With wordDoc.Content.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        
        ' Replace first field placeholder
        .Text = "{{FIELD1}}"  ' UPDATE this placeholder
        .Replacement.Text = field1
        .Execute Replace:=2  ' Replace all occurrences
        
        ' Replace second field placeholder
        .Text = "{{FIELD2}}"  ' UPDATE this placeholder
        .Replacement.Text = field2
        .Execute Replace:=2  ' Replace all occurrences
    End With
    
    ' Save the document
    wordDoc.SaveAs2 outputPath
    wordDoc.Close
    
    FillWordTemplateWithFind = True
    Exit Function
    
ErrorHandler:
    FillWordTemplateWithFind = False
    If Not wordDoc Is Nothing Then
        wordDoc.Close SaveChanges:=False
    End If
End Function

Sub ConvertWordToPDF()
    '=====================================================================
    ' Optional: Convert generated Word documents to PDF
    ' Run this after generating Word documents if you need PDFs
    '=====================================================================
    
    Dim folderPath As String
    Dim fileName As String
    Dim wordApp As Object
    Dim wordDoc As Object
    Dim pdfPath As String
    
    ' UPDATE this path to your output folder
    folderPath = "C:\Output\"
    
    ' Create Word application
    Set wordApp = CreateObject("Word.Application")
    wordApp.Visible = False
    
    ' Process all .docx files in the output folder
    fileName = Dir(folderPath & "*.docx")
    
    Do While fileName <> ""
        ' Open the Word document
        Set wordDoc = wordApp.Documents.Open(folderPath & fileName)
        
        ' Define PDF output path
        pdfPath = folderPath & Replace(fileName, ".docx", ".pdf")
        
        ' Export to PDF
        wordDoc.ExportAsFixedFormat OutputFileName:=pdfPath, _
                                   ExportFormat:=17, _
                                   OpenAfterExport:=False, _
                                   OptimizeFor:=0, _
                                   BitmapMissingFonts:=True, _
                                   DocStructureTags:=False, _
                                   CreateBookmarks:=False, _
                                   UseDocumentRanges:=True
        
        ' Close the document
        wordDoc.Close
        Debug.Print "Converted to PDF: " & pdfPath
        
        ' Get next file
        fileName = Dir
    Loop
    
    ' Close Word application
    wordApp.Quit
    Set wordApp = Nothing
    
    MsgBox "PDF conversion completed!", vbInformation
End Sub

Sub ListContentControlsInTemplate()
    '=====================================================================
    ' Helper function to discover Content Controls in your Word template
    ' Run this first to identify the titles/tags you need to use
    '=====================================================================
    
    Dim templatePath As String
    Dim wordApp As Object
    Dim wordDoc As Object
    Dim cc As Object
    Dim i As Integer
    
    ' UPDATE THIS PATH to your Word template
    templatePath = "C:\Templates\YourTemplate.docx"
    
    Set wordApp = CreateObject("Word.Application")
    wordApp.Visible = False
    
    Set wordDoc = wordApp.Documents.Open(templatePath)
    
    Debug.Print "Content Controls found in template:"
    Debug.Print "===================================="
    
    i = 1
    For Each cc In wordDoc.ContentControls
        Debug.Print "Control " & i & ":"
        Debug.Print "  Title: " & cc.Title
        Debug.Print "  Tag: " & cc.Tag
        Debug.Print "  Type: " & cc.Type
        Debug.Print "  Current Text: " & cc.Range.Text
        Debug.Print "  ---"
        i = i + 1
    Next cc
    
    If i = 1 Then
        Debug.Print "No Content Controls found. Consider using bookmarks or placeholders instead."
    End If
    
    wordDoc.Close SaveChanges:=False
    wordApp.Quit
    
    Set wordDoc = Nothing
    Set wordApp = Nothing
    
    MsgBox "Content Controls listed in Immediate Window (Ctrl+G)", vbInformation
End Sub