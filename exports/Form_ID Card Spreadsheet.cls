VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_ID Card Spreadsheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Combo26_Click()

End Sub

Private Sub Command13_Click()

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

Private Sub Form_DblClick(Cancel As Integer)
  ' Declare variable to store EmployeeID (or your unique field)
    Dim EmployeeID As Long
    Dim DepartmentName As String
    Dim FilterCondition As String

    ' Get the EmployeeID of the clicked row (make sure to adjust the field name)
    EmployeeID = Me.[Personnel ID]
    DepartmentName = Nz(Forms![ID Card Database]!DepartmentCombo, "")
    
    If DepartmentName = "" Or DepartmentName = "[No Filter]" Then
        ' Only filter by DepartmentName, don't filter by EmployeeID
        FilterCondition = "[Personnel ID]=" & EmployeeID
    Else
        FilterCondition = "[Department Name]='" & DepartmentName & "'"
    End If
    
    DoCmd.OpenForm "ID Card Form", , , FilterCondition
    
    If DepartmentName <> "" And DepartmentName <> "[No Filter]" Then
        With Forms![ID Card Form].RecordsetClone
            .FindFirst "[Personnel ID]=" & EmployeeID
            If Not .NoMatch Then
                Forms![ID Card Form].Bookmark = .Bookmark
            End If
        End With
    End If
    
    'If IsNull(FilterDepartment) Or FilterDepartment = "" Then
        ' No department filter is applied, show only the selected row based on EmployeeID
     '   DoCmd.OpenForm "ID Card Form", , , "[Personnel ID]=" & lngEmployeeID
    'Else
        ' Department filter is applied, filter the form by both EmployeeID and DepartmentName
     '   DoCmd.OpenForm "ID Card Form", , , "[Department Name]='" & FilterDepartment & "'"
    'End If
    
    'If IsNull(DepartmentName) Then
    ' If the department name is empty, just filter by EmployeeID
     '   DoCmd.OpenForm "ID Card Form", , , "[Personnel ID]=" & lngEmployeeID
    'Else
    ' Department name exists, filter by both EmployeeID and DepartmentName
     '   DoCmd.OpenForm "ID Card Form", , , "[Personnel ID]=" & lngEmployeeID & " AND [Department Name]='" & DepartmentName & "'"
    'End If
    
    If CurrentProject.AllForms("ID Card Database").IsLoaded Then
        FilterDepartment = Forms![ID Card Database]!DepartmentCombo
    Else
        MsgBox "Employee Database is not open.", vbExclamation
    End If
    
    'DoCmd.OpenForm "ID Card Form", , , "[Personnel ID] = " & lngEmployeeID
End Sub


Private Sub Form_Open(Cancel As Integer)
   ' If Forms![ID Card Form].FilterOn Then
    '    Me.Filter = Forms![ID Card Form].Filter
    '    Me.FilterOn = True
    'End If
End Sub
