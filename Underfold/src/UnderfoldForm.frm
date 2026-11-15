VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UnderfoldForm 
   ClientHeight    =   1095
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   2835
   OleObjectBlob   =   "UnderfoldForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UnderfoldForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub FoldingWidth_KeyPress(ByVal Key As MSForms.ReturnInteger)
  Key = IIf((Key > 46) And (Key < 58), Key, 0)
End Sub

Private Sub AddPoint(ByRef CurveElement As CurveElement, ByVal x As Double, ByVal y As Double, ByVal typ As cdrCurveElementType)
  With CurveElement
    .ElementType = typ
    .PositionX = x
    .PositionY = y
    .Flags = cdrFlagValid + cdrFlagUser
  End With
End Sub

Sub OkButton_Click()
  Dim Group As New ShapeRange
  Dim Tile As ImageTile
  Dim Image As Image
  Dim TileWidth As Long, TileHeight As Long, TilesHCount As Long, TileVCount As Long, TilesCount As Long
  Dim i As Long, j As Long, k As Long, n As Long
  Dim bpp As Long, bpl As Long, bpt As Long
  Dim L As Double, T As Double, R As Double, B As Double, Angle As Double, cx, cy
  Dim PixelData() As Byte
  Dim Points(0 To 27) As CurveElement
  Dim Corners As Curve
  Dim tmpShape As Shape, Shape As Shape
  Dim FoldWidth As Long
  Dim PixelWidth As Double, PixelHeight As Double
  If FoldingWidth.Text <> "" Then
    FoldWidth = CLng(FoldingWidth.Text) * 10000
  End If
  UnderfoldForm.Hide
  If FoldWidth < 1 Then
    Exit Sub
  End If
  Optimization = True
  EventsEnabled = False
  ActiveDocument.BeginCommandGroup "Underfold"
  ActiveDocument.Unit = cdrTenthMicron

  For Each Shape In ActiveSelectionRange.Shapes
    With Shape
      cx = .RotationCenterX
      cy = .RotationCenterY
      Angle = .RotationAngle
      .RotationAngle = 0
      L = .LeftX
      T = .TopY
      R = .RightX
      B = .BottomY

      .Bitmap.Crop
      PixelWidth = .SizeWidth / .Bitmap.Image.Width
      PixelHeight = .SizeHeight / .Bitmap.Image.Height
      Group.RemoveAll
      Group.Add Shape

      With .Bitmap.Image
        With .Tiles.First
          TileWidth = .Width
          TileHeight = .Height
          bpp = .BytesPerPixel
        End With
        TilesCount = .Tiles.Count
        TilesHCount = Fix((.Width + TileWidth - 1) / TileWidth)
        TilesVCount = Fix((.Height + TileHeight - 1) / TileHeight)

'Bottom
        ReDim PixelBuf(.Width * bpp) As Byte
        Set Image = ActiveDocument.CreateImage(.Type, .Width, 1)
        k = 0
        For i = 1 To TilesHCount
          With .Tiles(i)
            PixelData = .PixelData
            For j = 0 To .Width * bpp - 1
              PixelBuf(k) = PixelData(j)
              k = k + 1
            Next
          End With
        Next
        k = 0
        For Each Tile In Image.Tiles
          ReDim PixelData(0 To Tile.BytesPerTile - 1)
          j = 0
          For i = 0 To Tile.Width * bpp - 1
            PixelData(j) = PixelBuf(k)
            k = k + 1
            j = j + 1
          Next
          Tile.PixelData = PixelData
        Next
        Group.Add ActiveLayer.CreateBitmap(L, B + PixelHeight, R, B - FoldWidth, Image)

'Up
        Set Image = ActiveDocument.CreateImage(.Type, .Width, 1)
        k = 0
        For i = 1 To TilesHCount
          With .Tiles(TilesHCount * (TilesVCount - 1) + i)
            n = .BytesPerTile - .BytesPerLine
            PixelData = .PixelData
            For j = n To n + .Width * bpp - 1
              PixelBuf(k) = PixelData(j)
              k = k + 1
            Next
          End With
        Next
        k = 0
        For Each Tile In Image.Tiles
          ReDim PixelData(0 To Tile.BytesPerTile - 1)
          j = 0
          For i = 0 To Tile.Width * bpp - 1
            PixelData(j) = PixelBuf(k)
            k = k + 1
            j = j + 1
          Next
          Tile.PixelData = PixelData
        Next
        Group.Add ActiveLayer.CreateBitmap(L, T + FoldWidth, R, T - PixelHeight, Image)

'Left
        ReDim PixelBuf(.Height * 4) As Byte
        Set Image = ActiveDocument.CreateImage(.Type, 1, .Height)
        k = 0
        i = 1
        Do
          With .Tiles(i)
            PixelData = .PixelData
            bpt = .BytesPerTile
            bpl = .BytesPerLine - bpp
            j = 0
            Do
              For n = 1 To bpp
                PixelBuf(k) = PixelData(j)
                k = k + 1
                j = j + 1
              Next
              j = j + bpl
            Loop Until j >= bpt
          End With
          i = i + TilesHCount
        Loop Until i > TilesCount
        k = 0
        For Each Tile In Image.Tiles
          ReDim PixelData(0 To Tile.BytesPerTile - 1)
          bpl = Tile.BytesPerLine - bpp
          j = 0
          For i = 0 To Tile.Height - 1
            For n = 1 To bpp
              PixelData(j) = PixelBuf(k)
              k = k + 1
              j = j + 1
            Next
            j = j + bpl
          Next
          Tile.PixelData = PixelData
        Next
        Group.Add ActiveLayer.CreateBitmap(L - FoldWidth, T, L + PixelWidth, B, Image)

'Right
        Set Image = ActiveDocument.CreateImage(.Type, 1, .Height)
        k = 0
        i = TilesHCount
        Do
          With .Tiles(i)
            PixelData = .PixelData
            bpt = .BytesPerTile
            bpl = .BytesPerLine - bpp
            j = (.Width - 1) * bpp
            Do
              For n = 1 To bpp
                PixelBuf(k) = PixelData(j)
                k = k + 1
                j = j + 1
              Next
              j = j + bpl
            Loop Until j >= bpt
          End With
          i = i + TilesHCount
        Loop Until i > TilesCount
        k = 0
        For Each Tile In Image.Tiles
          ReDim PixelData(0 To Tile.BytesPerTile - 1)
          bpl = Tile.BytesPerLine - bpp
          j = 0
          For i = 0 To Tile.Height - 1
            For n = 1 To bpp
              PixelData(j) = PixelBuf(k)
              k = k + 1
              j = j + 1
            Next
            j = j + bpl
          Next
          Tile.PixelData = PixelData
        Next
        Group.Add ActiveLayer.CreateBitmap(R - PixelWidth, T, R + FoldWidth, B, Image)
 
        Set tmpShape = ActiveLayer.CreateRectangle(L - FoldWidth, T + FoldWidth, L + PixelWidth, T - PixelHeight)
        tmpShape.Fill.ApplyUniformFill .Pixel(0, .Height - 1)
        tmpShape.Outline.SetNoOutline
        Group.Add tmpShape
        Set tmpShape = ActiveLayer.CreateRectangle(R - PixelWidth, T + FoldWidth, R + FoldWidth, T - PixelHeight)
        tmpShape.Fill.ApplyUniformFill .Pixel(.Width - 1, .Height - 1)
        tmpShape.Outline.SetNoOutline
        Group.Add tmpShape
        Set tmpShape = ActiveLayer.CreateRectangle(L - FoldWidth, B - FoldWidth, L + PixelWidth, B + PixelHeight)
        tmpShape.Fill.ApplyUniformFill .Pixel(0, 0)
        tmpShape.Outline.SetNoOutline
        Group.Add tmpShape
        Set tmpShape = ActiveLayer.CreateRectangle(R - PixelWidth, B - FoldWidth, R + FoldWidth, B + PixelHeight)
        tmpShape.Fill.ApplyUniformFill .Pixel(.Width - 1, 0)
        tmpShape.Outline.SetNoOutline
        Group.Add tmpShape
      End With
      .OrderFrontOf tmpShape

      AddPoint Points(0), L - 2000, T + 2000, cdrElementStart
      AddPoint Points(1), L + 30000, T + 2000, cdrElementLine
      AddPoint Points(2), L + 30000, T, cdrElementLine
      AddPoint Points(3), L, T, cdrElementLine
      AddPoint Points(4), L, T - 30000, cdrElementLine
      AddPoint Points(5), L - 2000, T - 30000, cdrElementLine
      AddPoint Points(6), L - 2000, T + 2000, cdrElementLine
      Points(6).Flags = cdrFlagValid + cdrFlagUser + cdrFlagClosed

      AddPoint Points(7), R - 30000, T + 2000, cdrElementStart
      AddPoint Points(8), R + 2000, T + 2000, cdrElementLine
      AddPoint Points(9), R + 2000, T - 30000, cdrElementLine
      AddPoint Points(10), R, T - 30000, cdrElementLine
      AddPoint Points(11), R, T, cdrElementLine
      AddPoint Points(12), R - 30000, T, cdrElementLine
      AddPoint Points(13), R - 30000, T + 2000, cdrElementLine
      Points(13).Flags = cdrFlagValid + cdrFlagUser + cdrFlagClosed

      AddPoint Points(14), R, B + 30000, cdrElementStart
      AddPoint Points(15), R + 2000, B + 30000, cdrElementLine
      AddPoint Points(16), R + 2000, B - 2000, cdrElementLine
      AddPoint Points(17), R - 30000, B - 2000, cdrElementLine
      AddPoint Points(18), R - 30000, B, cdrElementLine
      AddPoint Points(19), R, B, cdrElementLine
      AddPoint Points(20), R, B + 30000, cdrElementLine
      Points(20).Flags = cdrFlagValid + cdrFlagUser + cdrFlagClosed

      AddPoint Points(21), L - 2000, B - 2000, cdrElementStart
      AddPoint Points(22), L - 2000, B + 30000, cdrElementLine
      AddPoint Points(23), L, B + 30000, cdrElementLine
      AddPoint Points(24), L, B, cdrElementLine
      AddPoint Points(25), L + 30000, B, cdrElementLine
      AddPoint Points(26), L + 30000, B - 2000, cdrElementLine
      AddPoint Points(27), L - 2000, B - 2000, cdrElementLine
      Points(27).Flags = cdrFlagValid + cdrFlagUser + cdrFlagClosed

      Set Corners = ActiveDocument.CreateCurve
      Corners.PutCurveInfo Points, 28
      For Each tmpShape In ActiveLayer.CreateCurve(Corners).BreakApartEx
        With tmpShape
          .Outline.SetNoOutline
          .CreateLens(cdrLensHeatMap).Lens.Freeze
          'We must convert curves with lens to bitmap to avoid rendering glithes after rotation
          Group.Add .ParentGroup.ConvertToBitmap(32, False, False, True, 90, cdrNoAntiAliasing, False)
        End With
      Next
      Group.Group.RotateEx Angle, cx, cy
    End With
  Next

  ActiveDocument.EndCommandGroup
  EventsEnabled = True
  Optimization = False
  Refresh
End Sub

