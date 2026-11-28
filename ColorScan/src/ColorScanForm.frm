VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ColorScanForm 
   ClientHeight    =   5610
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8760.001
   OleObjectBlob   =   "ColorScanForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ColorScanForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
#If VBA7 Then
Private Declare PtrSafe Function OpenClipboard Lib "USER32.DLL" (ByVal hwnd As LongPtr) As Boolean
Private Declare PtrSafe Function GetClipboardData Lib "USER32.DLL" (ByVal uFormat As Long) As Long
Private Declare PtrSafe Function CopyImage Lib "USER32.DLL" (ByVal h As LongPtr, ByVal t As Long, ByVal cx As Long, ByVal cy As Long, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Sub CloseClipboard Lib "USER32.DLL" ()
Private Declare PtrSafe Function OleCreatePictureIndirect Lib "OleAut32.dll" (ByRef lpPictDesc As PICTDESC, ByRef riid As GUID, ByVal fOwn As Boolean, ByRef lplpvObj As IPictureDisp) As Long
#Else
Private Declare Function OpenClipboard Lib "USER32.DLL" (ByVal hwnd As Long) As Boolean
Private Declare Function GetClipboardData Lib "USER32.DLL" (ByVal uFormat As Long) As Long
Private Declare Function CopyImage Lib "USER32.DLL" (ByVal h As Long, ByVal t As Long, ByVal cx As Long, ByVal cy As Long, ByVal flags As Long) As Long
Private Declare Sub CloseClipboard Lib "USER32.DLL" ()
Private Declare Function OleCreatePictureIndirect Lib "OleAut32.dll" (ByRef lpPictDesc As PICTDESC, ByRef riid As GUID, ByVal fOwn As Boolean, ByRef lplpvObj As IPictureDisp) As Long
#End If

Dim IID_IPictureDisp As GUID
Dim ColorTypeToString As Object

Function ColorToString(ByRef Color As Color) As String
  Select Case Color.Type
  Case cdrColorPantone
    ColorToString = "Pantone - " & Color.Name
  Case cdrColorCMYK
    ColorToString = "CMYK(" & CStr(Color.CMYKCyan) & "," & CStr(Color.CMYKMagenta) & "," & CStr(Color.CMYKYellow) & "," & CStr(Color.CMYKBlack) & ")"
  Case cdrColorCMY
    ColorToString = "CMY(" & CStr(Color.CMYCyan) & "," & CStr(Color.CMYMagenta) & "," & CStr(Color.CMYYellow) & ")"
  Case cdrColorRGB
    ColorToString = "RGB(" & CStr(Color.RGBRed) & "," & CStr(Color.RGBGreen) & "," & CStr(Color.RGBBlue) & ")"
  Case cdrColorHSB
    ColorToString = "HSB(" & CStr(Color.HSBHue) & "," & CStr(Color.HSBSaturation) & "," & CStr(Color.HSBBrightness) & ")"
  Case cdrColorHLS
    ColorToString = "HLS(" & CStr(Color.HLSHue) & "," & CStr(Color.HLSSaturation) & "," & CStr(Color.HSBBrightness) & ")"
  Case cdrColorBlackAndWhite
    ColorToString = "BW - " & Color.Name
  Case cdrColorGray
    ColorToString = "Gray(" & CStr(Color.Gray) & ")"
  Case cdrColorYIQ
    ColorToString = "YIQ(" & CStr(Color.YIQLuminanceY) & "," & CStr(Color.YIQChromaI) & "," & CStr(Color.YIQChromaQ) & ")"
  Case cdrColorLab
    ColorToString = "Lab(" & CStr(Color.LabLuminance) & "," & CStr(Color.LabComponentA) & "," & CStr(Color.LabComponentB) & ")"
  Case cdrColorPantoneHex
    ColorToString = "PantoneHex - " & Color.Name
  Case cdrColorSpot
    ColorToString = "Spot" & "(" & CStr(Color.SpotColorID) & ")"
  Case Else
    ColorToString = ColorTypeToString(Color.Type)
  End Select
  If Color.IsTintable Then
    ColorToString = ColorToString & " - " & CStr(Color.Tint) & "%"
  End If
  ColorToString = "  " & ColorToString
End Function

Sub AddButton(ByRef Frame As Frame, ByRef shape As shape, ByRef Color As Color, ByVal btnType As Integer)
  Dim RGBColor As New Color
  Dim ctrl As MSForms.Control
  Dim pd As PICTDESC
  Dim pic As IPictureDisp
  
  Set Buttons(ColorCount) = New BtnEvents
  With Buttons(ColorCount)
    Set .Shapes = New ShapeRange
    .Shapes.Add shape
    .btnType = btnType
    Set .Label = Frame.Controls.Add("Forms.Label.1")
    Set ctrl = .Label
    ctrl.Width = Frame.InsideWidth
    ctrl.Height = 12
    ctrl.Top = Frame.Controls.Count * 12 - 6
    .Label.Font.Name = "Courier New"
    .Label.Font.Bold = True
    .Label.Font.Size = 8
    .Label.TextAlign = fmTextAlignLeft
    If btnType <> btnFontainFill Then
      If VersionMajor > 14 Then
        If Color.Palette Is Nothing = False Then
          ctrl.ControlTipText = Color.Palette.Name & ", "
        End If
      End If
      .Label.Caption = ColorToString(Color)
      Set .Color = New Color
      .Color.CopyAssign Color
      RGBColor.CopyAssign Color
      RGBColor.ConvertToRGB
      .Label.BackColor = RGBColor.RGBBlue * 65536 + RGBColor.RGBGreen * 256 + RGBColor.RGBRed
      ctrl.ControlTipText = ctrl.ControlTipText & Color.Name & ", #" & Hex(.Label.BackColor)
      .Label.ForeColor = IIf((RGBColor.RGBRed + RGBColor.RGBGreen + RGBColor.RGBBlue) / 3 < 128, &HFFFFFF, 0)
    Else
      ctrl.ControlTipText = "точки - " & CStr(shape.Fill.Fountain.Colors.Count) & ", шаги - " & CStr(shape.Fill.Fountain.Steps)
      With ActiveLayer.CreateRectangle2(0, 0, Frame.InsideWidth * 2, 64)
        .Fill.CopyAssign shape.Fill
        .Outline.Type = cdrNoOutline
        DoEvents
        .Copy
        .Delete
      End With
      Do
        OpenClipboard 0
        pd.cbSizeofstruct = LenB(pd)
        pd.picType = 1 'PICTYPE_BITMAP
        pd.hbitmap = GetClipboardData(2) 'CF_BITMAP
        pd.hbitmap = CopyImage(pd.hbitmap, 0, 0, 0, 0)
        CloseClipboard
        OleCreatePictureIndirect pd, IID_IPictureDisp, False, pic
      Loop While pic = 0
      Set .Label.Picture = pic
      .Label.PicturePosition = fmPicturePositionRightCenter
      .Label.Caption = Format(ColorTypeToString(Color.Type), "@@@@@@@@@@@@@@")
      If .Label.Caption = "" Then
        .Label.Caption = "       Unknown"
      End If
    End If
  End With
  ColorCount = ColorCount + 1
End Sub

Private Sub ScanButton_Click()
  Dim shape As shape
  Dim Shapes As ShapeRange
  Dim i As Integer
  Dim Color As Color
  Dim query As String
  Dim fontain As FountainFill

  Optimization = True
  ActiveDocument.BeginCommandGroup ("ColorScan")
  UniformFills.Controls.Clear
  Outlines.Controls.Clear
  FontainFills.Controls.Clear
  Erase Buttons

  query = "(@Type<>'group')and(@Type<>'blend')and(@Type<>'contour')and(@Type<>'symbol')and(@Type<>'bitmap')and(@Type<>'guideline')and(@Type<>'OLE')"

'Initial Scan
  If ColorScanForm.Document.Value Then
    Dim Page As Page
    Set Shapes = New ShapeRange
    For Each Page In ActiveDocument.Pages
      Shapes.AddRange Page.Shapes.FindShapes(query:=query)
    Next
  ElseIf ColorScanForm.Page.Value Then
    Set Shapes = ActivePage.Shapes.FindShapes(query:=query)
  Else
    Set Shapes = ActiveSelectionRange.Shapes.FindShapes(query:=query)
  End If
  
'Scan PowerClips
  i = 1
  Do While i <= Shapes.Count
    If Shapes(i).PowerClip Is Nothing = False Then
      Shapes.AddRange Shapes(i).PowerClip.Shapes.FindShapes(query:=query)
    End If
    i = i + 1
  Loop
  ReDim Buttons(Shapes.Count * 2) As BtnEvents

  If ColorScanForm.Text.Value = False Then
    Shapes.RemoveRange Shapes.FindAnyOfType(cdrTextShape)
  End If
  If ColorScanForm.Shapes.Value = False Then
    Shapes.RemoveRange Shapes.FindAnyOfType(cdrRectangleShape, cdrEllipseShape, cdrCurveShape, cdrPolygonShape, cdrPerfectShape)
  End If
  If ColorScanForm.LinearDimensions.Value = False Then
    Shapes.RemoveRange Shapes.FindAnyOfType(cdrLinearDimensionShape)
  End If

  ColorCount = 0
  For Each shape In Shapes
    If shape.Fill Is Nothing = False Then
      If shape.Fill.Type = cdrUniformFill Then
        Set Color = shape.Fill.UniformColor
        For i = 0 To ColorCount - 1
          With Buttons(i)
            If .btnType = btnUniformFill Then
              If .Color.IsSame(Color) Then
                .Shapes.Add shape
                GoTo Outlines
              End If
            End If
          End With
        Next
        AddButton UniformFills, shape, Color, btnUniformFill
      ElseIf shape.Fill.Type = cdrFountainFill Then
        Set fontain = shape.Fill.Fountain
        For i = 0 To ColorCount - 1
          With Buttons(i)
            If .btnType = btnFontainFill Then
              With .Shapes(1).Fill.Fountain
                If (Abs(.Angle - fontain.Angle) < 0.000001) And _
                   (.Anisotropic = fontain.Anisotropic) And _
                   (Abs(.BlendAcceleration - fontain.BlendAcceleration) < 0.000001) And _
                   (Abs(.CenterOffsetX - fontain.CenterOffsetX) < 0.000001) And (Abs(.CenterOffsetY - fontain.CenterOffsetY) < 0.000001) And _
                   (.Colors.Count = fontain.Colors.Count) And _
                   (Abs(.ScaleX - fontain.ScaleX) < 0.000001) And (Abs(.ScaleY - fontain.ScaleY) < 0.000001) And _
                   (Abs(.Skew - fontain.Skew) < 0.000001) And _
                   (.Type = fontain.Type) And _
                   (.Steps = fontain.Steps) And _
                   (.SpreadMethod = fontain.SpreadMethod) And _
                   (.SmoothBlend = fontain.SmoothBlend) Then
                  Dim j As Integer
                  For j = 0 To .Colors.Count - 1
                    If (.Colors(j).Color.IsSame(fontain.Colors(j).Color) = False) Or _
                       (.Colors(j).BlendType <> fontain.Colors(j).BlendType) Or _
                       (Abs(.Colors(j).MidPoint - fontain.Colors(j).MidPoint) > 0.000001) Or _
                       (Abs(.Colors(j).Opacity - fontain.Colors(j).Opacity) > 0.000001) Or _
                       (Abs(.Colors(j).Position - fontain.Colors(j).Position) > 0.000001) Then
                       GoTo NextBtn
                    End If
                  Next
                Else
                  GoTo NextBtn
                End If
              End With
              .Shapes.Add shape
              GoTo Outlines
            End If
          End With
NextBtn:
        Next
        AddButton FontainFills, shape, fontain.StartColor, btnFontainFill
        For j = 1 To fontain.Colors.Count - 1
          If fontain.StartColor.Type <> fontain.Colors(j).Color.Type Then
            Buttons(ColorCount - 1).Label.Caption = "    MultiColor"
            Exit For
          End If
        Next

      End If
    End If
Outlines:
    If shape.Outline Is Nothing = False Then
      If shape.Outline.Type <> cdrNoOutline Then
        Set Color = shape.Outline.Color
        For i = 0 To ColorCount - 1
          With Buttons(i)
            If .btnType = btnOutline Then
              If .Color.IsSame(Color) Then
                .Shapes.Add shape
                GoTo NextShape
              End If
            End If
          End With
        Next
        AddButton Outlines, shape, Color, btnOutline
      End If
    End If
NextShape:
  Next
  UniformFills.ScrollHeight = UniformFills.Controls.Count * 12 + 6
  Outlines.ScrollHeight = Outlines.Controls.Count * 12 + 6
  FontainFills.ScrollHeight = FontainFills.Controls.Count * 12 + 6
  ActiveDocument.EndCommandGroup
  Optimization = False
End Sub

Private Sub UserForm_Initialize()
  ActiveDocument.Unit = cdrPixel
'{7BF80981-BF32-101A-8BBB-00AA00300CAB} IPictureDisp
  IID_IPictureDisp.Data1 = &H7BF80981
  IID_IPictureDisp.Data2 = &H101ABF32
  IID_IPictureDisp.Data3 = &HAA00BB8B
  IID_IPictureDisp.Data4 = &HAB0C3000
  Set ColorTypeToString = CreateObject("Scripting.Dictionary")
  With ColorTypeToString
    .Add 1, "Pantone"
    .Add 2, "CMYK"
    .Add 4, "CMY"
    .Add 5, "RGB"
    .Add 6, "HSB"
    .Add 7, "HLS"
    .Add 8, "BW"
    .Add 9, "Gray"
    .Add 11, "YIQ"
    .Add 12, "Lab"
    .Add 14, "PantoneHex"
    .Add 20, "Registration"
    .Add 21, "UserInk"
    .Add 25, "Spot"
    .Add 26, "MultiChannel"
    .Add 99, "Mixed"
  End With
  If ActiveSelectionRange.Count > 0 Then
    ColorScanForm.Selection.Value = True
  Else
    ColorScanForm.Document.Value = True
  End If
  ScanButton_Click
End Sub
