Attribute VB_Name = "Module1"
Sub PreviousSheetSilent()
    On Error Resume Next
    ActiveSheet.Previous.Activate
End Sub
