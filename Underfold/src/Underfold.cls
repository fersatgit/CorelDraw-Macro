VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Underfold"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Sub Start()
  With ActiveSelectionRange
    If .Count > 0 Then
      If .CountAnyOfType(cdrBitmapShape) = .Count Then
        If .Shapes.FindShapes(query:="(@com.bitmap.image.type=0)or(@com.bitmap.image.type=1)or(@com.bitmap.image.type=3)or(@com.bitmap.image.type=6)or(@com.bitmap.image.type=10)").Count = 0 Then
          UnderfoldForm.Show
        Else
          MsgBox "Поддерживаются только изображения в режимах CMYK, RGB, Lab или в оттенках серого", vbOKOnly, "Underfold"
        End If
      Else
        MsgBox "Поддерживаются только растровые изображения", vbOKOnly, "Underfold"
      End If
    Else
      MsgBox "Выделите одно или несколько растровых изображений", vbOKOnly, "Underfold"
    End If
  End With
End Sub

