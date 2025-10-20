VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Visitor Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Back_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "Visitor Card Database"
End Sub

Private Sub Command17_Click()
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
        Me.VisitorPhotoPath.Value = filePath
        
        ' Optionally, save the record to ensure the path is saved in the table
        Me.Dirty = False
    Else
        MsgBox "No file selected.", vbInformation
    End If

    ' Clean up
    Set fd = Nothing
End Sub

Private Sub PrintVisitorCard_Click()
     Dim visitorID As String
    Dim reportName As String
    
    reportName = "Visitor Card"

    visitorID = Me.No

    DoCmd.OpenReport reportName, acViewPreview, , "[No] = " & visitorID
End Sub
