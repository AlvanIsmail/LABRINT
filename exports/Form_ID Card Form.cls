VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_ID Card Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Combo26_Click()

End Sub

Private Sub Command13_Click()

End Sub

Private Sub BackBtn_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "ID Card Database"
End Sub

Private Sub CheckActive_AfterUpdate()
    If Me.CheckActive.Value = False Then
        Me.ActiveField.Value = "Inactive"
    Else
        Me.ActiveField.Value = "Active"
    End If
End Sub

Private Sub CheckPrinted_AfterUpdate()
    If Me.CheckPrinted.Value = False Then
        Me.PrintedField.Value = False
        Me![Date Printed] = Null
        
    Else
        Me.PrintedField.Value = True
    End If

End Sub

Private Sub Command30_Click()
    On Error GoTo ErrorHandler
    
    DoCmd.GoToRecord , , acNext
    
    Exit Sub
    
ErrorHandler:
    If Err.Number = 2105 Then
        MsgBox "You are already on the last record.", vbInformation
    Else
        MsgBox "Error: " & Err.Description, vbCritical
    End If
End Sub

Private Sub Command31_Click()
    On Error GoTo ErrorHandler
    
    DoCmd.GoToRecord , , acPrevious
    
    Exit Sub
    
ErrorHandler:
    If Err.Number = 2105 Then
        MsgBox "You are already on the first record.", vbInformation
    Else
        MsgBox "Error: " & Err.Description, vbCritical
    End If
End Sub

Private Sub Command32_Click()
     DoCmd.OpenForm "ID Card Spreadsheet", acFormDS
End Sub

Private Sub Command42_Click()
    Dim fd As FileDialog
    Dim filePath As String

    ' Create a FileDialog object as a File Picker dialog box
    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    ' Set the title of the dialog box
    fd.Title = "Select an Image"

    ' Set the filter to only show image files
    fd.Filters.Clear
    fd.Filters.Add "Images", "*.bmp; *.jpg; *.jpeg; *.gif; *.png"
    
    ' Show the dialog box and get the file path
    If fd.Show = -1 Then
        filePath = fd.SelectedItems(1)
        
        ' Set the text box value to the selected file path
        Me.Text43.Value = filePath
        
        ' Optionally, save the record to ensure the path is saved in the table
        Me.Dirty = False
    Else
        MsgBox "No file selected.", vbInformation
    End If

    ' Clean up
    Set fd = Nothing
End Sub

Private Sub Command65_Click()
    Dim currentID As Variant

    currentID = Me![Personnel ID]

    Me.Requery

    If Not IsNull(currentID) Then
        Me.Recordset.FindFirst "[Personnel ID]=" & currentID
        If Me.Recordset.NoMatch Then
            MsgBox "Record not found!", vbExclamation
        End If
    End If
End Sub



Private Sub Command77_Click()
Dim strFilter As String
    
   
End Sub

Private Sub Command78_Click()
    DoCmd.OpenReport "ID Card Front", acViewPreview
    DoCmd.OpenReport "ID Card Back", acViewPreview
End Sub
Private Sub EmployeeUpload_Click()
    Dim fd As FileDialog
    Dim filePath As String
    Dim tableName As String
    
    tableName = "Employee Data"

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.AllowMultiSelect = False
    fd.Title = "Select Excel File"
    fd.Filters.Clear
    fd.Filters.Add "Excel Files", "*.xls; *.xlsx"
    
    If fd.Show = -1 Then
        filePath = fd.SelectedItems(1)
        
        DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel12Xml, tableName, filePath, True
    
        Me.Requery

        MsgBox "Data successfully imported from " & filePath, vbInformation

    Else
        MsgBox "No file was selected.", vbExclamation
    End If
    
    Set fd = Nothing
End Sub

Private Sub IndReport_Click()
    Dim strReportName As String
    Dim strFilter As String
    Dim lngID As Long
    Dim strSQL As String
    Dim strTable As String
    
    strReportName = "ID Card Full"
    
    lngID = Me![Personnel ID]
    
    With Me.RecordsetClone
        .FindFirst "[Personnel ID] = " & lngID
        If Not .NoMatch Then
            Me.Bookmark = .Bookmark
        Else
            Me.FilterOn = False
        End If
    End With
    
    strFilter = "[Personnel ID] = " & lngID

    DoCmd.OpenReport strReportName, acViewPreview, , strFilter
    
    strTable = Me.RecordSource
    strSQL = "UPDATE [" & strTable & "] " & _
             "SET [Date Printed] = Date(), [Print Status] = True " & _
             "WHERE [Personnel ID] = " & lngID & ";"
             
    CurrentDb.Execute strSQL, dbFailOnError
    
    With Me.RecordsetClone
        .FindFirst "[Personnel ID] = " & lngID
        If Not .NoMatch Then
            Me.Bookmark = .Bookmark
        Else
            Me.FilterOn = False
        End If
    End With
    

End Sub

Private Sub LogoutBtn_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "Login Page"
End Sub

Private Sub PrintQR_Click()
    Dim strReportName As String
    Dim strFilter As String
    Dim lngID As Long
    Dim strSQL As String
    Dim strTable As String
    
    strReportName = "ID QR"
    
    lngID = Me![Personnel ID]
    
    With Me.RecordsetClone
        .FindFirst "[Personnel ID] = " & lngID
        If Not .NoMatch Then
            Me.Bookmark = .Bookmark
        Else
            Me.FilterOn = False
        End If
    End With
    
    strFilter = "[Personnel ID] = " & lngID

    DoCmd.OpenReport strReportName, acViewPreview, , strFilter
    
    strTable = Me.RecordSource
    strSQL = "UPDATE [" & strTable & "] " & _
             "SET [Date Printed] = Date(), [Print Status] = True " & _
             "WHERE [Personnel ID] = " & lngID & ";"
             
    CurrentDb.Execute strSQL, dbFailOnError
    
    With Me.RecordsetClone
        .FindFirst "[Personnel ID] = " & lngID
        If Not .NoMatch Then
            Me.Bookmark = .Bookmark
        Else
            Me.FilterOn = False
        End If
    End With
End Sub

Private Sub Text51_DblClick(Cancel As Integer)
    ' Get the primary key value of the selected record
    Dim selectedID As Long
    selectedID = Me![Personnel ID]
    
    ' Close the datasheet form
    DoCmd.Close acForm, Me.Name
    
    ' Find and display the selected record on the original form
    Forms![ID Card Form].Recordset.FindFirst "[Personnel ID]=" & selectedID
End Sub
