VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Visitor Card Database"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database


Private Sub Back1_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "Main Menu"
End Sub

Private Sub DownloadExcelTemplateBtn_Click()
     Dim FileDialog As Object
    Dim DestinationPath As String

    Set FileDialog = Application.FileDialog(2) ' 2 represents the SaveAs dialog

    With FileDialog
        .Title = "Save Template As"
        .InitialFileName = "VisitorDataTemplate.xlsx"
        If .Show = -1 Then
            ' User chose a location and filename
            DestinationPath = .SelectedItems(1)

            ' Export the empty table to the selected file as an Excel spreadsheet
            DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, "Empty Visitor Table", DestinationPath, True
            MsgBox "Template exported successfully!", vbInformation
        Else
            ' User canceled the dialog
            MsgBox "Download canceled.", vbExclamation
        End If
    End With
End Sub

Private Sub FileSwitch_Click()
    Dim selectedTable As String
    Dim formList As Variant
    Dim reportList As Variant
    Dim i As Integer
    
    selectedTable = Me.FileCombo.Value
    
    formList = Array("Visitor Card Database", "Visitor Form", "Visitor Spreadsheet", "Visitor Card Database")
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
    
    reportList = Array("Visitor Card")
    For i = LBound(reportList) To UBound(reportList)
        DoCmd.OpenReport reportList(i), acViewDesign
        Reports(reportList(i)).RecordSource = selectedTable
        DoCmd.Close acReport, reportList(i), acSaveYes
    Next i
End Sub

Private Sub UploadFileBtn_Click()
    Dim fd As FileDialog
    Dim filePath As String
    Dim tableName As String
    Dim importQuery As String
    Dim reportName As Variant
    Dim reportList As Variant
    Dim formList As Variant
    Dim formName As String
    Dim i As Integer
    Dim currentRecordSource As String
    
    'reportList = Array("Visitor Card", "Visitor Card Front", "Visitor Card Back")
    formList = Array("Visitor Spreadsheet", "Visitor Form", "Visitor Card Database", "Visitor Spreadsheet")
    ' Use the built-in file dialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    
    With fd
        .Title = "Select an Excel File"
        .Filters.Clear
        .Filters.Add "Excel Files", "*.xls; *.xlsx; *.xlsm", 1
        .AllowMultiSelect = False

        If .Show = -1 Then ' If a file was selected
            filePath = .SelectedItems(1)

            ' Set a temporary table name
            tableName = InputBox("Enter a name for the imported table:", "Table Name")

            ' Delete the old temp table if it exists
            On Error Resume Next
            DoCmd.DeleteObject acTable, tableName
            On Error GoTo 0

            ' Import the Excel file into Access
            DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel12Xml, tableName, filePath, True
            
            currentRecordSource = tableName
            
            If IsEmpty(formList) Then
                MsgBox "formList is empty! Check form names.", vbExclamation, "Error"
                Exit Sub
            End If

            ' Change the record source of the Visitor Spreadsheet form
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
            
            reportList = Array("Visitor Card")
            For i = LBound(reportList) To UBound(reportList)
                DoCmd.OpenReport reportList(i), acViewDesign
                Reports(reportList(i)).RecordSource = selectedTable
                DoCmd.Close acReport, reportList(i), acSaveYes
            Next i
            
            MsgBox "File imported successfully and visitor-related forms and reports updated!", vbInformation, "Success"
            
        Else
            MsgBox "No file was selected.", vbExclamation, "Cancelled"
        End If
    End With
    ' Clean up
    Set fd = Nothing
End Sub

Private Sub VisitorCardsPrintBtn_Click()

    Dim reportName As String
    
    reportName = "Visitor Card"
    
    DoCmd.OpenReport reportName, acViewPreview
    
End Sub

Private Function IsLoaded(ByVal formName As String) As Boolean
    IsLoaded = (SysCmd(acSysCmdGetObjectState, acForm, formName) <> 0)
End Function
