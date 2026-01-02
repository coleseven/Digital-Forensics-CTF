Attribute VB_Name = "FlagModule"
' Module: modHidden
Option Explicit

Private arr As Variant   ' <-- changed from () As Integer

Private Sub InitFlag()
    arr = Array(70, 76, 65, 71, 123, 85, 83, 67, 66, 95, 86, 66, 65, 95, 49, 50, 51, 52, 125)
End Sub

Public Function GetHiddenFlag() As String
    Dim i As Long
    Dim s As String
    
    InitFlag
    For i = LBound(arr) To UBound(arr)
        s = s & Chr$(arr(i))
    Next i
    GetHiddenFlag = s
End Function

