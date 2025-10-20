VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_ID Card Database"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub BackBtn_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "Main Menu"
End Sub

Private Sub BackReportBtn_Click()
    Dim strFilter As String
    
    If Me.DatabaseEmploice.Form.FilterOn Then
        DoCmd.OpenReport "ID Card Back", acViewPreview, , Me.DatabaseEmploice.Form.Filter
    Else
        DoCmd.OpenReport "ID Card Back", acViewPreview
    End If
End Sub

Private Sub FileChangeBtn_Click()
    Dim FileDialog As FileDialog
    Dim selectedFile As String
    Dim tableName As String
    Dim currentRecordSource As String
    Dim sqlCreateTable As String
    Dim formList As Variant
    Dim formName As Variant
    Dim reportName As Variant
    Dim reportList As Variant
    
    reportList = Array("ID Card Front", "ID Card Back", "ID Card Full")
    formList = Array("ID Card Database", "ID Card Form", "ID Card Spreadsheet", "ID Card Database")
    
    ' Create file dialog for selecting Excel file
    Set FileDialog = Application.FileDialog(msoFileDialogFilePicker)
    
    ' Configure file dialog properties
    FileDialog.Title = "Select an Excel File"
    FileDialog.Filters.Clear
    FileDialog.Filters.Add "Excel Files", "*.xlsx; *.xls"
    FileDialog.AllowMultiSelect = False
    
    ' Show the file dialog and check if the user selected a file
    If FileDialog.Show = -1 Then
        ' File selected, get the file path
        selectedFile = FileDialog.SelectedItems(1)
        
        ' Prompt for a table name (you can automate or define the name as needed)
        tableName = InputBox("Enter a name for the imported table:", "Table Name")
        
        ' Import the selected Excel file into Access as a table
        DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel12Xml, tableName, selectedFile, True
        
        currentRecordSource = tableName
        
        ' Update the record source of forms and reports
        'UpdateRecordSourceForAllFormsAndReports currentRecordSource, tableName
        
       
        For i = LBound(formList) To UBound(formList)
            If IsLoaded(formList(i)) Then
                ' If the form is open, just update the RecordSource directly
                Forms(formList(i)).RecordSource = currentRecordSource
                Forms(formList(i)).Requery
            Else
            ' If the form is not open, open it hidden, update, and close
                DoCmd.OpenForm formList(i), acDesign, , , , acHidden
                Forms(formList(i)).RecordSource = currentRecordSource
                DoCmd.Close acForm, formList(i), acSaveYes
            End If
        Next i
        
        For Each reportName In reportList
            If SysCmd(acSysCmdGetObjectState, acReport, reportName) = acObjStateOpen Then
                DoCmd.Close acReport, reportName
            End If
        Next reportName

            ' Reopen only the specific reports
        For Each reportName In reportList
            DoCmd.OpenReport reportName, acViewReport
        Next reportName
        
        MsgBox "Excel file imported and forms/reports updated successfully.", vbInformation
        
    Else
        ' User canceled the file selection
        MsgBox "No file selected.", vbExclamation
        Exit Sub
    End If
    
    Set fd = Nothing
End Sub
Private Sub UpdateRecordSourceForAllFormsAndReports(currentTableName As String, newTableName As String)
    Dim formList As Variant
    Dim reportList As Variant
    Dim i As Integer
    
    
    formList = Array("ID Card Database", "ID Card Form", "ID Card Spreadsheet")
    For i = LBound(formList) To UBound(formList)
        If IsLoaded(formList(i)) Then
            ' If the form is open, just update the RecordSource directly
            Forms(formList(i)).RecordSource = newTableName
            Forms(formList(i)).Requery
        Else
            ' If the form is not open, open it hidden, update, and close
            DoCmd.OpenForm formList(i), acDesign, , , , acHidden
            Forms(formList(i)).RecordSource = newTableName
            DoCmd.Close acForm, formList(i), acSaveYes
        End If
    Next i
   ' For i = LBound(formList) To UBound(formList)
    '    DoCmd.OpenForm formList(i), acDesign
     '   If Forms(formList(i)).RecordSource <> newTableName Then
      '      Forms(formList(i)).RecordSource = newTableName
       ' End If
        'DoCmd.Close acForm, formList(i), acSaveYes
    'Next i
    
    reportList = Array("ID Card Full", "ID Card Front", "ID Card Back")
    For i = LBound(reportList) To UBound(reportList)
        DoCmd.OpenReport reportList(i), acViewDesign
        Reports(reportList(i)).RecordSource = newTableName
        DoCmd.Close acReport, reportList(i), acSaveYes
    Next i
    'For i = LBound(reportList) To UBound(reportList)
     '   DoCmd.OpenReport reportList(i), acViewDesign
      '  If Reports(reportList(i)).RecordSource <> newTableName Then
       '     Reports(reportList(i)).RecordSource = newTableName
        'End If
        'DoCmd.Close acReport, reportList(i), acSaveYes
   ' Next i
    
End Sub
Private Function IsLoaded(ByVal formName As String) As Boolean
    IsLoaded = (SysCmd(acSysCmdGetObjectState, acForm, formName) <> 0)
End Function
Private Sub LogoutBtn_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "Main Menu"
End Sub

Private Sub IDCardForm_Click()
    DoCmd.OpenForm "ID Card Form"
End Sub

Private Sub FileSwitch_Click()
    Dim selectedTable As String
    Dim formList As Variant
    Dim reportList As Variant
    Dim i As Integer
    
    selectedTable = Me.FilesCombo.Value
    
    formList = Array("Main Menu", "ID Card Database", "ID Card Form", "ID Card Spreadsheet", "ID Card Database")
    For i = LBound(formList) To UBound(formList)
        If IsLoaded(formList(i)) Then
            ' If the form is open, just update the RecordSource directly
            Forms(formList(i)).RecordSource = selectedTable
            Forms(formList(i)).Requery
        Else
            ' If the form is not open, open it hidden, update, and close
            DoCmd.OpenForm formList(i), acDesign, , , , acHidden
            Forms(formList(i)).RecordSource = selectedTable
            DoCmd.Close acForm, formList(i), acSaveYes
        End If
    Next i
    
    reportList = Array("ID Card Full", "ID Card Front", "ID Card Back")
    For i = LBound(reportList) To UBound(reportList)
        DoCmd.OpenReport reportList(i), acViewDesign
        Reports(reportList(i)).RecordSource = selectedTable
        DoCmd.Close acReport, reportList(i), acSaveYes
    Next i
End Sub

Private Sub Form_Load()
    Me.DepartmentCombo = "[No Filter]"
End Sub

Private Sub PrintQR_Click()
    Dim db As DAO.Database
    Dim rst As DAO.Recordset
    Dim strFilter As String
    Dim currentDate As String
    Dim recordSourceTable As String
    
    currentDate = Date
    Set db = CurrentDb()
    
    If Me.RecordSource <> "" Then
        ' Enclose the RecordSource in brackets in case of special characters
        recordSourceTable = "[" & Me.RecordSource & "]"
    
        If Me.DatabaseEmploice.Form.FilterOn Then
            strFilter = Me.DatabaseEmploice.Form.Filter
            Set rst = db.OpenRecordset("SELECT * FROM " & recordSourceTable & " WHERE " & strFilter)
            DoCmd.OpenReport "ID QR", acViewPreview, , Me.DatabaseEmploice.Form.Filter
        Else
            Set rst = db.OpenRecordset("SELECT * FROM " & recordSourceTable)
            DoCmd.OpenReport "ID QR", acViewPreview
        End If
    
        With rst
            If .RecordCount > 0 Then
            .MoveFirst
                Do Until .EOF
                    .Edit
                    ![Date Printed] = currentDate  ' Set "Date Printed" to today
                    ![Print Status] = True              ' Mark as printed
                    .Update
                    .MoveNext
                Loop
            End If
        End With
    Else
        MsgBox "RecordSource is empty or invalid.", vbExclamation
    End If
    
    rst.Close
    Set rst = Nothing
    Set db = Nothing
    Me.Requery
End Sub

Private Sub RefreshBtn_Click()
    Forms![ID Card Database].Requery
End Sub

Private Sub ReportBtn_Click()
    Dim db As DAO.Database
    Dim rst As DAO.Recordset
    Dim strFilter As String
    Dim currentDate As String
    Dim recordSourceTable As String
    
    currentDate = Date
    Set db = CurrentDb()
    
    If Me.RecordSource <> "" Then
        ' Enclose the RecordSource in brackets in case of special characters
        recordSourceTable = "[" & Me.RecordSource & "]"
    
        If Me.DatabaseEmploice.Form.FilterOn Then
            strFilter = Me.DatabaseEmploice.Form.Filter
            Set rst = db.OpenRecordset("SELECT * FROM " & recordSourceTable & " WHERE " & strFilter)
            DoCmd.OpenReport "ID Card Front", acViewPreview, , Me.DatabaseEmploice.Form.Filter
        Else
            Set rst = db.OpenRecordset("SELECT * FROM " & recordSourceTable)
            DoCmd.OpenReport "ID Card Front", acViewPreview
        End If
    
        With rst
            If .RecordCount > 0 Then
            .MoveFirst
                Do Until .EOF
                    .Edit
                    ![Date Printed] = currentDate  ' Set "Date Printed" to today
                    ![Print Status] = True              ' Mark as printed
                    .Update
                    .MoveNext
                Loop
            End If
        End With
    Else
        MsgBox "RecordSource is empty or invalid.", vbExclamation
    End If
    
    rst.Close
    Set rst = Nothing
    Set db = Nothing
    Me.Requery
End Sub

Private Sub RevertBtn_Click()
    Dim formList As Variant
    Dim reportList As Variant
    Dim i As Integer
    
    Dim mainTableName As String
    mainTableName = "All Employee Data"
    
    
    formList = Array("ID Card Database", "ID Card Form", "ID Card Spreadsheet", "ID Card Database")
    For i = LBound(formList) To UBound(formList)
        If IsLoaded(formList(i)) Then
           
            Forms(formList(i)).RecordSource = mainTableName
            Forms(formList(i)).Requery
        Else
            DoCmd.OpenForm formList(i), acDesign, , , , acHidden
            Forms(formList(i)).RecordSource = mainTableName
            DoCmd.Close acForm, formList(i), acSaveYes
        End If
    Next i
    
    reportList = Array("ID Card Full", "ID Card Front", "ID Card Back")
    For i = LBound(reportList) To UBound(reportList)
        DoCmd.OpenReport reportList(i), acViewDesign
        Reports(reportList(i)).RecordSource = mainTableName
        DoCmd.Close acReport, reportList(i), acSaveYes
    Next i
    
End Sub

Private Sub TemplateDownload_Click()
    Dim FileDialog As Object
    Dim DestinationPath As String

    ' Open a file dialog to prompt the user where to save the file
    Set FileDialog = Application.FileDialog(2) ' 2 represents the SaveAs dialog

    With FileDialog
        .Title = "Save Template As"
        .InitialFileName = "EmployeeDataTemplate.xlsx"
        If .Show = -1 Then
            ' User chose a location and filename
            DestinationPath = .SelectedItems(1)

            ' Export the empty table to the selected file as an Excel spreadsheet
            DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, "Empty Data", DestinationPath, True
            MsgBox "Template exported successfully!", vbInformation
        Else
            ' User canceled the dialog
            MsgBox "Download canceled.", vbExclamation
        End If
    End With
End Sub

Private Sub UnfilteringBtn_Click()
    Dim lngID As Long
    
    If Not IsNull(Me.DepartmentCombo) Then
        Me.DepartmentCombo = "[No Filter]"
        Me.DatabaseEmploice.Form.FilterOn = False
    'Else
        ' Apply the filter based on the selected department
        'strFilter = "[Department Name] = '" & Me.DepartmentCombo & "'"
        'Me.Filter = strFilter
        'Me.FilterOn = True
     End If
End Sub

Private Sub FilteringBtn_Click()
    Dim strFilter As String
    Dim strFilterCriteria As String
    Dim lngID As Long
    
    If Me.DepartmentCombo = "[No Filter]" Then
        strFilter = ""
        Me.DatabaseEmploice.Form.FilterOn = False
    ElseIf Not IsNull(Me.DepartmentCombo) Then
        strFilterCriteria = Me.DepartmentCombo
        strFilter = "[Department Name] = '" & strFilterCriteria & "'"
        Me.DatabaseEmploice.Form.Filter = strFilter
        Me.DatabaseEmploice.Form.FilterOn = True
    Else
        strFilter = ""
        MsgBox "Record not found!", vbExclamation
        Me.DatabaseEmploice.Form.FilterOn = False
    End If
    
End Sub
