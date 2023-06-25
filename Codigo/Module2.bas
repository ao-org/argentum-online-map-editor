Attribute VB_Name = "Module2"
Option Explicit

'--------------------------------------------
'Autor: Leandro Ascierto
'Web: www.leandroascierto.com.ar
'Date: 01/11/2009
'--------------------------------------------
Private Declare Function LoadLibrary _
                Lib "kernel32" _
                Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long

Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long

Private Declare Function GetProcAddress _
                Lib "kernel32" (ByVal hModule As Long, _
                                ByVal lpProcName As String) As Long

Private Declare Function GdiplusStartup _
                Lib "gdiplus" (Token As Long, _
                               inputbuf As GdiplusStartupInput, _
                               Optional ByVal outputbuf As Long = 0) As Long

Private Declare Function GdipLoadImageFromFile _
                Lib "GdiPlus.dll" (ByVal mFilename As Long, _
                                   ByRef mImage As Long) As Long

Private Declare Function GdipDisposeImage Lib "gdiplus" (ByVal image As Long) As Long

Private Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal Token As Long)

Private Declare Function GdipSaveImageToFile _
                Lib "gdiplus" (ByVal image As Long, _
                               ByVal FileName As Long, _
                               ByRef clsidEncoder As GUID, _
                               ByRef encoderParams As Any) As Long

Private Declare Function CLSIDFromString _
                Lib "ole32" (ByVal str As Long, _
                             id As GUID) As Long

Private Type GUID

    Data1           As Long
    Data2           As Integer
    Data3           As Integer
    Data4(0 To 7)   As Byte

End Type

Private Type EncoderParameter

    GUID            As GUID
    NumberOfValues  As Long

    type            As Long

    Value           As Long

End Type

Private Type EncoderParameters

    Count           As Long
    Parameter(15)   As EncoderParameter

End Type

Private Type GdiplusStartupInput

    GdiplusVersion           As Long
    DebugEventCallback       As Long
    SuppressBackgroundThread As Long
    SuppressExternalCodecs   As Long

End Type

Const ImageCodecBMP = "{557CF400-1A04-11D3-9A73-0000F81EF32E}"

Const ImageCodecJPG = "{557CF401-1A04-11D3-9A73-0000F81EF32E}"

Const ImageCodecGIF = "{557CF402-1A04-11D3-9A73-0000F81EF32E}"

Const ImageCodecTIF = "{557CF405-1A04-11D3-9A73-0000F81EF32E}"

Const ImageCodecPNG = "{557CF406-1A04-11D3-9A73-0000F81EF32E}"

Const EncoderQuality = "{1D5BE4B5-FA4A-452D-9CDD-5DB35105E7EB}"

Const EncoderCompression = "{E09D739D-CCD4-44EE-8EBA-3FBF8BE4FC58}"

Const TiffCompressionNone = 6

Const EncoderParameterValueTypeLong = 4

Public Function ConvertFileImage(ByVal SrcPath As String, _
                                 ByVal DestPath As String, _
                                 Optional ByVal JPG_Quality As Long = 85) As Boolean
                                 
        On Error Resume Next

        Dim GDIsi    As GdiplusStartupInput, gToken As Long, hBitmap As Long

        Dim tEncoder As GUID

        Dim tParams  As EncoderParameters

        Dim sExt     As String

        Dim lPos     As Long

100     DestPath = Trim(DestPath)
        
102     lPos = InStrRev(DestPath, ".")

104     If lPos Then
106         sExt = UCase(Right(DestPath, Len(DestPath) - lPos))

        End If

108     Select Case sExt

            Case "PNG"
110             CLSIDFromString StrPtr(ImageCodecPNG), tEncoder

112         Case "TIF", "TIFF"
114             CLSIDFromString StrPtr(ImageCodecTIF), tEncoder
            
116             With tParams
118                 .Count = 1
120                 .Parameter(0).NumberOfValues = 1
122                 .Parameter(0).type = EncoderParameterValueTypeLong
124                 .Parameter(0).Value = VarPtr(TiffCompressionNone)
126                 CLSIDFromString StrPtr(EncoderCompression), .Parameter(0).GUID

                End With
            
128         Case "BMP", "DIB"
130             CLSIDFromString StrPtr(ImageCodecBMP), tEncoder
        
132         Case "GIF"
134             CLSIDFromString StrPtr(ImageCodecGIF), tEncoder
        
136         Case "JPG", "JPEG", "JPE", "JFIF"
            
138             If JPG_Quality > 100 Then JPG_Quality = 100
140             If JPG_Quality < 0 Then JPG_Quality = 0
            
142             CLSIDFromString StrPtr(ImageCodecJPG), tEncoder
            
144             With tParams
146                 .Count = 1
148                 .Parameter(0).NumberOfValues = 1
150                 .Parameter(0).type = EncoderParameterValueTypeLong
152                 .Parameter(0).Value = VarPtr(JPG_Quality)
154                 CLSIDFromString StrPtr(EncoderQuality), .Parameter(0).GUID

                End With

156         Case Else
                Exit Function
            
        End Select

158     GDIsi.GdiplusVersion = 1&
    
160     GdiplusStartup gToken, GDIsi

162     If gToken Then
  
164         If GdipLoadImageFromFile(StrPtr(SrcPath), hBitmap) = 0 Then
    
166             If GdipSaveImageToFile(hBitmap, StrPtr(DestPath), tEncoder, ByVal tParams) = 0 Then
168                 ConvertFileImage = True

                End If
            
170             GdipDisposeImage hBitmap
    
            End If
    
172         GdiplusShutdown gToken

        End If
    
End Function

Public Function IsGdiPlusInstaled() As Boolean
    
        On Error GoTo IsGdiPlusInstaled_Err
    
        Dim hLib As Long
    
100     hLib = LoadLibrary("gdiplus.dll")

102     If hLib Then
104         If GetProcAddress(hLib, "GdiplusStartup") Then
106             IsGdiPlusInstaled = True

            End If

108         FreeLibrary hLib

        End If
    
        Exit Function

IsGdiPlusInstaled_Err:
110     Call RegistrarError(Err.Number, Err.Description, "Module2.IsGdiPlusInstaled", Erl)

112     Resume Next
    
End Function

Public Sub Engine_Convert_List(rgb_list() As Long, Long_Color As Long)
    
        On Error GoTo Engine_Convert_List_Err

        ' / Author: Dunkansdk
        ' / Note: Convierte en array's los D3DColorArgb

100     rgb_list(0) = Long_Color
102     rgb_list(1) = rgb_list(0)
104     rgb_list(2) = rgb_list(0)
106     rgb_list(3) = rgb_list(0)
    
        Exit Sub

Engine_Convert_List_Err:
108     Call RegistrarError(Err.Number, Err.Description, "Module2.Engine_Convert_List", Erl)

110     Resume Next
    
End Sub

Public Sub Engine_Draw_Box(ByVal X As Integer, _
                           ByVal y As Integer, _
                           ByVal Width As Integer, _
                           ByVal Height As Integer, _
                           color As Long)
    
        On Error GoTo Engine_Draw_Box_Err

        ' / Author: Ezequiel Juárez (Standelf)
        ' / Note: Extract to Blisse AO, modified by Dunkansdk

        Dim b_Rect           As RECT

        Dim b_Color(0 To 3)  As Long

        Dim b_Vertex(0 To 3) As TLVERTEX
    
100     With b_Rect
102         .Bottom = y + Height
104         .Left = X
106         .Right = X + Width
108         .Top = y

        End With

110     Engine_Convert_List b_Color(), color

112     Geometry_Create_Box b_Vertex(), b_Rect, b_Rect, b_Color(), 0, 0
    
114     D3DDevice.SetTexture 0, Nothing
116     D3DDevice.DrawPrimitiveUP D3DPT_TRIANGLESTRIP, 2, b_Vertex(0), Len(b_Vertex(0))
    
        Exit Sub

Engine_Draw_Box_Err:
118     Call RegistrarError(Err.Number, Err.Description, "Module2.Engine_Draw_Box", Erl)

120     Resume Next
    
End Sub

Public Sub Geometry_Create_Box(ByRef verts() As TLVERTEX, _
                               ByRef dest As RECT, _
                               ByRef src As RECT, _
                               ByRef rgb_list() As Long, _
                               Optional ByRef Textures_Width As Long, _
                               Optional ByRef Textures_Height As Long)
    
        On Error GoTo Geometry_Create_Box_Err

        ' / Author: Dunkansdk

        ' * v0      * v1
        ' |        /|
        ' |      /  |
        ' |    /    |
        ' |  /      |
        ' |/        |
        ' * v2      * v3

        Dim x_Cor As Single

        Dim y_Cor As Single
    
        ' * - - - - - - - Vertice 0 -
100     x_Cor = dest.Left
102     y_Cor = dest.Bottom
    
        '0 - Bottom left vertex
104     If Textures_Width Or Textures_Height Then
106         verts(0) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(0), 0, src.Left / Textures_Width + 0.001, (src.Bottom) / Textures_Height)
        Else
108         verts(0) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(0), 0, 0, 0)

        End If

        ' * - - - - - - - Vertice 0 -
    
        ' * - - - - - - - Vertice 1 -
110     x_Cor = dest.Left
112     y_Cor = dest.Top
       
        '1 - Top left vertex
114     If Textures_Width Or Textures_Height Then
116         verts(1) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(1), 0, src.Left / Textures_Width + 0.001, src.Top / Textures_Height + 0.001)
        Else
118         verts(1) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(1), 0, 0, 1)

        End If

        ' * - - - - - - - Vertice 1 -

        ' * - - - - - - - Vertice 2 -
120     x_Cor = dest.Right
122     y_Cor = dest.Bottom
    
        '2 - Bottom right vertex
124     If Textures_Width Or Textures_Height Then
126         verts(2) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(2), 0, (src.Right) / Textures_Width, (src.Bottom) / Textures_Height)
        Else
128         verts(2) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(2), 0, 1, 0)

        End If

        ' * - - - - - - - Vertice 2 -
    
        ' * - - - - - - - Vertice 3 -
130     x_Cor = dest.Right
132     y_Cor = dest.Top
    
        '3 - Top right vertex
134     If Textures_Width Or Textures_Height Then
136         verts(3) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(3), 0, (src.Right) / Textures_Width, src.Top / Textures_Height + 0.001)
        Else
138         verts(3) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(3), 0, 1, 1)

        End If

        ' * - - - - - - - Vertice 3 -
    
        Exit Sub

Geometry_Create_Box_Err:
140     Call RegistrarError(Err.Number, Err.Description, "Module2.Geometry_Create_Box", Erl)

142     Resume Next
    
End Sub

Public Function CreateVertex(ByVal X As Single, _
                             ByVal y As Single, _
                             ByVal Z As Single, _
                             ByVal rhw As Single, _
                             ByVal color As Long, _
                             ByVal Specular As Long, _
                             tu As Single, _
                             ByVal tv As Single) As TLVERTEX
    
        On Error GoTo CreateVertex_Err

        ' / Author: Aaron Perkins
        ' / Last Modify Date: 10/07/2002

100     CreateVertex.X = X
102     CreateVertex.y = y
104     CreateVertex.Z = Z
106     CreateVertex.rhw = rhw
108     CreateVertex.color = color
110     CreateVertex.Specular = Specular
112     CreateVertex.tu = tu
114     CreateVertex.tv = tv
    
        Exit Function

CreateVertex_Err:
116     Call RegistrarError(Err.Number, Err.Description, "Module2.CreateVertex", Erl)

118     Resume Next
    
End Function

