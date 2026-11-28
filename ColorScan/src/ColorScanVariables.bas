Attribute VB_Name = "ColorScanVariables"
#If VBA7 Then
Type PICTDESC
  cbSizeofstruct As Long
  picType As Long
  hbitmap As LongPtr
  hpal As LongPtr
End Type
#Else
Type PICTDESC
  cbSizeofstruct As Long
  picType As Long
  hbitmap As Long
  hpal As Long
  reserved As Long
End Type
#End If
Type GUID
  Data1 As Long
  Data2 As Long
  Data3 As Long
  Data4 As Long
End Type
Public Const btnUniformFill = 0
Public Const btnOutline = 1
Public Const btnFontainFill = 2
Public Buttons() As BtnEvents
Public ColorCount As Integer
