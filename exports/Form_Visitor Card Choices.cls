VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Visitor Card Choices"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub BackBtn_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "Main Menu"
End Sub

Private Sub VIPCardBlueBtn_Click()
    Dim numCopies As Integer
    Dim i As Integer
    Dim db As DAO.Database
    
    numCards = InputBox("Enter number of copies:", "Print Copies", 1)
    
    If numCards <= 0 Then
        MsgBox "Invalid number of copies!", vbExclamation, "Error"
        Exit Sub
    ElseIf numCards = "" Or Not IsNumeric(numCards) Then
        MsgBox "Card printing canceled", vbExclamation, "Canceled"
        Exit Sub
    End If
    
    Set db = CurrentDb
    db.Execute "DELETE FROM TempVisitorCards"
    
    For i = 1 To numCards
        db.Execute "INSERT INTO TempVisitorCards (DummyField) VALUES ('VISITOR')"
    Next i
    
    DoCmd.OpenReport "VIP Card Blue", acViewPreview
    
    Set db = Nothing
End Sub

Private Sub VIPCardGreenBtn_Click()
    Dim numCopies As Integer
    Dim i As Integer
    Dim db As DAO.Database
    
    numCards = InputBox("Enter number of copies:", "Print Copies", 1)
    
    If numCards <= 0 Then
        MsgBox "Invalid number of copies!", vbExclamation, "Error"
        Exit Sub
    ElseIf numCards = "" Or Not IsNumeric(numCards) Then
        MsgBox "Card printing canceled", vbExclamation, "Canceled"
        Exit Sub
    End If
    
    Set db = CurrentDb
    db.Execute "DELETE FROM TempVisitorCards"
    
    For i = 1 To numCards
        db.Execute "INSERT INTO TempVisitorCards (DummyField) VALUES ('VISITOR')"
    Next i
    
    DoCmd.OpenReport "VIP Card Green", acViewPreview
    
    Set db = Nothing
End Sub

Private Sub VIPCardRedBtn_Click()
    Dim numCopies As Integer
    Dim i As Integer
    Dim db As DAO.Database
    
    numCards = InputBox("Enter number of copies:", "Print Copies", 1)
    
    If numCards <= 0 Then
        MsgBox "Invalid number of copies!", vbExclamation, "Error"
        Exit Sub
    ElseIf numCards = "" Or Not IsNumeric(numCards) Then
        MsgBox "Card printing canceled", vbExclamation, "Canceled"
        Exit Sub
    End If
    
    Set db = CurrentDb
    db.Execute "DELETE FROM TempVisitorCards"
    
    For i = 1 To numCards
        db.Execute "INSERT INTO TempVisitorCards (DummyField) VALUES ('VISITOR')"
    Next i
    
    DoCmd.OpenReport "VIP Card Red", acViewPreview
    
    Set db = Nothing
End Sub

Private Sub VisitorCardBlueBtn_Click()
    Dim numCopies As Integer
    Dim i As Integer
    Dim db As DAO.Database
    
    numCards = InputBox("Enter number of copies:", "Print Copies", 1)
    
    If numCards <= 0 Then
        MsgBox "Invalid number of copies!", vbExclamation, "Error"
        Exit Sub
    ElseIf numCards = "" Or Not IsNumeric(numCards) Then
        MsgBox "Card printing canceled", vbExclamation, "Canceled"
        Exit Sub
    End If
    
    Set db = CurrentDb
    db.Execute "DELETE FROM TempVisitorCards"
    
    For i = 1 To numCards
        db.Execute "INSERT INTO TempVisitorCards (DummyField) VALUES ('VISITOR')"
    Next i
    
    DoCmd.OpenReport "Visitor Card Blue", acViewPreview
    
    Set db = Nothing
End Sub

Private Sub VisitorCardGreenBtn_Click()
    Dim numCopies As Integer
    Dim i As Integer
    Dim db As DAO.Database
    
    numCards = InputBox("Enter number of copies:", "Print Copies", 1)
    
    If numCards <= 0 Then
        MsgBox "Invalid number of copies!", vbExclamation, "Error"
        Exit Sub
    ElseIf numCards = "" Or Not IsNumeric(numCards) Then
        MsgBox "Card printing canceled", vbExclamation, "Canceled"
        Exit Sub
    End If
    
    Set db = CurrentDb
    db.Execute "DELETE FROM TempVisitorCards"
    
    For i = 1 To numCards
        db.Execute "INSERT INTO TempVisitorCards (DummyField) VALUES ('VISITOR')"
    Next i
    
    DoCmd.OpenReport "Visitor Card Green", acViewPreview
    
    Set db = Nothing
End Sub

Private Sub VisitorCardRedBtn_Click()
    Dim numCopies As Integer
    Dim i As Integer
    Dim db As DAO.Database
    
    numCards = InputBox("Enter number of copies:", "Print Copies", 1)
    
    If numCards <= 0 Then
        MsgBox "Invalid number of copies!", vbExclamation, "Error"
        Exit Sub
    ElseIf numCards = "" Or Not IsNumeric(numCards) Then
        MsgBox "Card printing canceled", vbExclamation, "Canceled"
        Exit Sub
    End If
    
    Set db = CurrentDb
    db.Execute "DELETE FROM TempVisitorCards"
    
    For i = 1 To numCards
        db.Execute "INSERT INTO TempVisitorCards (DummyField) VALUES ('VISITOR')"
    Next i
    
    DoCmd.OpenReport "Visitor Card Red", acViewPreview
    
    Set db = Nothing
End Sub
