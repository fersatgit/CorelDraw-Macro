VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BtnEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents Label As MSForms.Label
Attribute Label.VB_VarHelpID = -1
Public Shapes As ShapeRange
Public Color As Color
Public btnType As Integer
Public Value As Boolean

Private Sub Label_Click()
  Dim i As Integer
  Value = Not Value
  Label.Caption = IIf(Value, "*", " ") & Right(Label.Caption, Len(Label.Caption) - 1)
  Optimization = True
  ActiveSelectionRange.RemoveFromSelection
  For i = 0 To ColorCount - 1
    If Buttons(i).Value Then
      Buttons(i).Shapes.AddToSelection
    End If
  Next
  Optimization = False
  Application.Refresh
End Sub
