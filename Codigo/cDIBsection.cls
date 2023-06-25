VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cDIBSection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare Sub CopyMemory _
                Lib "kernel32" _
                Alias "RtlMoveMemory" (lpvDest As Any, _
                                       lpvSource As Any, _
                                       ByVal cbCopy As Long)

Private Type SAFEARRAYBOUND

    cElements As Long
    lLbound As Long

End Type

Private Type SAFEARRAY2D

    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As Long
    Bounds(0 To 1) As SAFEARRAYBOUND

End Type

Private Declare Function VarPtrArray _
                Lib "msvbvm50.dll" _
                Alias "VarPtr" (Ptr() As Any) As Long

Private Type RGBQUAD

    rgbBlue As Byte
    rgbGreen As Byte
    rgbRed As Byte
    rgbReserved As Byte

End Type

Private Type BITMAPINFOHEADER '40 bytes

    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long

End Type

Private Type BITMAPINFO

    bmiHeader As BITMAPINFOHEADER
    bmiColors As RGBQUAD

End Type

Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long

Private Declare Function GetDesktopWindow Lib "user32" () As Long

' Note - this is not the declare in the API viewer - modify lplpVoid to be
' Byref so we get the pointer back:
Private Declare Function CreateDIBSection _
                Lib "gdi32" (ByVal hdc As Long, _
                             pBitmapInfo As BITMAPINFO, _
                             ByVal un As Long, _
                             lplpVoid As Long, _
                             ByVal handle As Long, _
                             ByVal dw As Long) As Long

Private Declare Function BitBlt _
                Lib "gdi32" (ByVal hDestDC As Long, _
                             ByVal X As Long, _
                             ByVal y As Long, _
                             ByVal nWidth As Long, _
                             ByVal nHeight As Long, _
                             ByVal hSrcDC As Long, _
                             ByVal xSrc As Long, _
                             ByVal ySrc As Long, _
                             ByVal dwRop As Long) As Long

Private Declare Function SelectObject _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal hObject As Long) As Long

Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

Private Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function ReleaseDC _
                Lib "user32" (ByVal hWnd As Long, _
                              ByVal hdc As Long) As Long

Private Declare Function LoadImage _
                Lib "user32" _
                Alias "LoadImageA" (ByVal hInst As Long, _
                                    ByVal lpsz As String, _
                                    ByVal un1 As Long, _
                                    ByVal n1 As Long, _
                                    ByVal n2 As Long, _
                                    ByVal un2 As Long) As Long

Private Const BI_RGB = 0&

Private Const BI_RLE4 = 2&

Private Const BI_RLE8 = 1&

Private Const DIB_RGB_COLORS = 0 '  color table in RGBs

Private Type BITMAP

    bmType As Long
    bmWidth As Long
    bmHeight As Long
    bmWidthBytes As Long
    bmPlanes As Integer
    bmBitsPixel As Integer
    bmBits As Long

End Type

Private Declare Function GetObjectAPI _
                Lib "gdi32" _
                Alias "GetObjectA" (ByVal hObject As Long, _
                                    ByVal nCount As Long, _
                                    lpObject As Any) As Long

Private Declare Function timeGetTime Lib "winmm.dll" () As Long

Private Declare Function CreateCompatibleBitmap _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal nWidth As Long, _
                             ByVal nHeight As Long) As Long

' Clipboard functions:
Private Declare Function OpenClipboard Lib "user32" (ByVal hWnd As Long) As Long

Private Declare Function CloseClipboard Lib "user32" () As Long

Private Declare Function SetClipboardData _
                Lib "user32" (ByVal wFormat As Long, _
                              ByVal hMem As Long) As Long

Private Declare Function EmptyClipboard Lib "user32" () As Long

Private Const CF_BITMAP = 2

Private Const CF_DIB = 8

' Handle to the current DIBSection:
Private m_hDIb    As Long

' Handle to the old bitmap in the DC, for clear up:
Private m_hBmpOld As Long

' Handle to the Device context holding the DIBSection:
Private m_hDC     As Long

' Address of memory pointing to the DIBSection's bits:
Private m_lPtr    As Long

' Type containing the Bitmap information:
Private m_tBI     As BITMAPINFO

Public Function CopyToClipboard(Optional ByVal bAsDIB As Boolean = True) As Boolean
    
        On Error GoTo CopyToClipboard_Err
    
        Dim lhDCDesktop As Long

        Dim lhDC        As Long

        Dim lhBmpOld    As Long

        Dim hObj        As Long

        Dim lFmt        As Long

        Dim b()         As Byte

        Dim tBI         As BITMAPINFO

        Dim lPtr        As Long

        Dim hDibCopy    As Long

100     lhDCDesktop = GetDC(GetDesktopWindow())

102     If (lhDCDesktop <> 0) Then
104         lhDC = CreateCompatibleDC(lhDCDesktop)

106         If (lhDC <> 0) Then
108             If (bAsDIB) Then
110                 MsgBox "I don't know how to put a DIB on the clipboard! Copy as bitmap instead!!!"
                    ' Create a duplicate DIBSection and copy
                    ' to the clipboard:
                    'LSet tBI = m_tBI
                    'hDibCopy = CreateDIBSection( _
                    '        lhDC, _
                    '        m_tBI, _
                    '        DIB_RGB_COLORS, _
                    '        lPtr, _
                    '        0, 0)
                    'If (hDibCopy <> 0) Then
                    '    lhBmpOld = SelectObject(lhDC, hObj)
                    '    BitBlt lhDC, 0, 0, Width, Height, m_hDC, 0, 0, vbSrcCopy
                    '    SelectObject lhDC, lhBmpOld
                    '    lFmt = CF_DIB
                    '
                    '     '....
                                    
                    'Else
                    '    hObj = 0
                    'End If
                Else
                    ' Create a compatible bitmap and copy to
                    ' the clipboard:
112                 hObj = CreateCompatibleBitmap(lhDCDesktop, Width, Height)

114                 If (hObj <> 0) Then
116                     lhBmpOld = SelectObject(lhDC, hObj)
118                     PaintPicture lhDC
120                     SelectObject lhDC, lhBmpOld
122                     lFmt = CF_BITMAP

                        ' Now set the clipboard to the bitmap:
124                     If (OpenClipboard(0) <> 0) Then
126                         EmptyClipboard

128                         If (SetClipboardData(lFmt, hObj) <> 0) Then
130                             CopyToClipboard = True

                            End If

132                         CloseClipboard

                        End If

                    End If

                End If

134             DeleteDC lhDC

            End If

136         DeleteDC lhDCDesktop

        End If
    
        Exit Function

CopyToClipboard_Err:
138     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.CopyToClipboard", Erl)

140     Resume Next
    
End Function

Public Function CreateDIB(ByVal lhDC As Long, _
                          ByVal lWidth As Long, _
                          ByVal lHeight As Long, _
                          ByRef hDib As Long) As Boolean
    
        On Error GoTo CreateDIB_Err

100     With m_tBI.bmiHeader
102         .biSize = Len(m_tBI.bmiHeader)
104         .biWidth = lWidth
106         .biHeight = lHeight
108         .biPlanes = 1
110         .biBitCount = 24
112         .biCompression = BI_RGB
114         .biSizeImage = BytesPerScanLine * .biHeight

        End With

116     hDib = CreateDIBSection(lhDC, m_tBI, DIB_RGB_COLORS, m_lPtr, 0, 0)
118     CreateDIB = (hDib <> 0)
    
        Exit Function

CreateDIB_Err:
120     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.CreateDIB", Erl)

122     Resume Next
    
End Function

Public Function CreateFromPicture(ByRef picThis As StdPicture)
    
        On Error GoTo CreateFromPicture_Err
    
        Dim lhDC        As Long

        Dim lhDCDesktop As Long

        Dim lhBmpOld    As Long

        Dim tBMP        As BITMAP

        Dim lhWnd       As Long
    
100     GetObjectAPI picThis.handle, Len(tBMP), tBMP

102     If (Create(tBMP.bmWidth, tBMP.bmHeight)) Then
104         lhWnd = GetDesktopWindow()
106         lhDCDesktop = GetDC(lhWnd)

108         If (lhDCDesktop <> 0) Then
110             lhDC = CreateCompatibleDC(lhDCDesktop)
112             ReleaseDC lhWnd, lhDCDesktop

114             If (lhDC <> 0) Then
116                 lhBmpOld = SelectObject(lhDC, picThis.handle)
118                 LoadPictureBlt lhDC
120                 SelectObject lhDC, lhBmpOld
122                 DeleteDC lhDC

                End If

            End If

        End If
    
        Exit Function

CreateFromPicture_Err:
124     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.CreateFromPicture", Erl)

126     Resume Next
    
End Function

Public Function Create(ByVal lWidth As Long, ByVal lHeight As Long) As Boolean
    
        On Error GoTo Create_Err
    
100     ClearUp
102     m_hDC = CreateCompatibleDC(0)

104     If (m_hDC <> 0) Then
106         If (CreateDIB(m_hDC, lWidth, lHeight, m_hDIb)) Then
108             m_hBmpOld = SelectObject(m_hDC, m_hDIb)
110             Create = True
            Else
112             DeleteDC m_hDC
114             m_hDC = 0

            End If

        End If
    
        Exit Function

Create_Err:
116     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.Create", Erl)

118     Resume Next
    
End Function

Public Property Get BytesPerScanLine() As Long
        ' Scans must align on dword boundaries:
    
        On Error GoTo BytesPerScanLine_Err
    
100     BytesPerScanLine = (m_tBI.bmiHeader.biWidth * 3 + 3) And &HFFFFFFFC
    
        Exit Property

BytesPerScanLine_Err:
102     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.BytesPerScanLine", Erl)

104     Resume Next
    
End Property

Public Property Get Width() As Long
    
        On Error GoTo Width_Err
    
100     Width = m_tBI.bmiHeader.biWidth
    
        Exit Property

Width_Err:
102     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.Width", Erl)

104     Resume Next
    
End Property

Public Property Get Height() As Long
    
        On Error GoTo Height_Err
    
100     Height = m_tBI.bmiHeader.biHeight
    
        Exit Property

Height_Err:
102     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.Height", Erl)

104     Resume Next
    
End Property

Public Sub LoadPictureBlt(ByVal lhDC As Long, _
                          Optional ByVal lSrcLeft As Long = 0, _
                          Optional ByVal lSrcTop As Long = 0, _
                          Optional ByVal lSrcWidth As Long = -1, _
                          Optional ByVal lSrcHeight As Long = -1, _
                          Optional ByVal eRop As RasterOpConstants = vbSrcCopy)
    
        On Error GoTo LoadPictureBlt_Err

100     If lSrcWidth < 0 Then lSrcWidth = m_tBI.bmiHeader.biWidth
102     If lSrcHeight < 0 Then lSrcHeight = m_tBI.bmiHeader.biHeight
104     BitBlt m_hDC, 0, 0, lSrcWidth, lSrcHeight, lhDC, lSrcLeft, lSrcTop, eRop
    
        Exit Sub

LoadPictureBlt_Err:
106     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.LoadPictureBlt", Erl)

108     Resume Next
    
End Sub

Public Sub PaintPicture(ByVal lhDC As Long, _
                        Optional ByVal lDestLeft As Long = 0, _
                        Optional ByVal lDestTop As Long = 0, _
                        Optional ByVal lDestWidth As Long = -1, _
                        Optional ByVal lDestHeight As Long = -1, _
                        Optional ByVal lSrcLeft As Long = 0, _
                        Optional ByVal lSrcTop As Long = 0, _
                        Optional ByVal eRop As RasterOpConstants = vbSrcCopy)
    
        On Error GoTo PaintPicture_Err

100     If (lDestWidth < 0) Then lDestWidth = m_tBI.bmiHeader.biWidth
102     If (lDestHeight < 0) Then lDestHeight = m_tBI.bmiHeader.biHeight
104     BitBlt lhDC, lDestLeft, lDestTop, lDestWidth, lDestHeight, m_hDC, lSrcLeft, lSrcTop, eRop
    
        Exit Sub

PaintPicture_Err:
106     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.PaintPicture", Erl)

108     Resume Next
    
End Sub

Public Property Get hdc() As Long
    
        On Error GoTo hdc_Err
    
100     hdc = m_hDC
    
        Exit Property

hdc_Err:
102     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.hdc", Erl)

104     Resume Next
    
End Property

Public Property Get hDib() As Long
    
        On Error GoTo hDib_Err
    
100     hDib = m_hDIb
    
        Exit Property

hDib_Err:
102     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.hDib", Erl)

104     Resume Next
    
End Property

Public Property Get DIBSectionBitsPtr() As Long
    
        On Error GoTo DIBSectionBitsPtr_Err
    
100     DIBSectionBitsPtr = m_lPtr
    
        Exit Property

DIBSectionBitsPtr_Err:
102     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.DIBSectionBitsPtr", Erl)

104     Resume Next
    
End Property

Public Sub RandomiseBits(Optional ByVal bGray As Boolean = False)
    
        On Error GoTo RandomiseBits_Err
    
        Dim bDib() As Byte

        Dim X      As Long, y As Long

        Dim lC     As Long

        Dim tSA    As SAFEARRAY2D

        Dim xEnd   As Long
    
        ' Get the bits in the from DIB section:
100     With tSA
102         .cbElements = 1
104         .cDims = 2
106         .Bounds(0).lLbound = 0
108         .Bounds(0).cElements = m_tBI.bmiHeader.biHeight
110         .Bounds(1).lLbound = 0
112         .Bounds(1).cElements = BytesPerScanLine()
114         .pvData = m_lPtr

        End With

116     CopyMemory ByVal VarPtrArray(bDib()), VarPtr(tSA), 4

        ' random:
118     Randomize Timer
    
120     xEnd = (Width - 1) * 3

122     If (bGray) Then

124         For y = 0 To m_tBI.bmiHeader.biHeight - 1
126             For X = 0 To xEnd Step 3
128                 lC = Rnd * 255
130                 bDib(X, y) = lC
132                 bDib(X + 1, y) = lC
134                 bDib(X + 2, y) = lC
136             Next X
138         Next y

        Else

140         For X = 0 To xEnd Step 3
142             For y = 0 To m_tBI.bmiHeader.biHeight - 1
144                 bDib(X, y) = 0
146                 bDib(X + 1, y) = Rnd * 255
148                 bDib(X + 2, y) = Rnd * 255
150             Next y
152         Next X

        End If
    
        ' Clear the temporary array descriptor
        ' (This does not appear to be necessary, but
        ' for safety do it anyway)
154     CopyMemory ByVal VarPtrArray(bDib), 0&, 4
    
        Exit Sub

RandomiseBits_Err:
156     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.RandomiseBits", Erl)

158     Resume Next
    
End Sub

Public Sub ClearUp()
    
        On Error GoTo ClearUp_Err

100     If (m_hDC <> 0) Then
102         If (m_hDIb <> 0) Then
104             SelectObject m_hDC, m_hBmpOld
106             DeleteObject m_hDIb

            End If

108         DeleteDC m_hDC

        End If

110     m_hDC = 0
112     m_hDIb = 0
114     m_hBmpOld = 0
116     m_lPtr = 0
    
        Exit Sub

ClearUp_Err:
118     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.ClearUp", Erl)

120     Resume Next
    
End Sub

Public Function Resample(ByVal lNewHeight As Long, ByVal lNewWidth As Long) As cDIBSection
    
        On Error GoTo Resample_Err
    
        Dim cDib As cDIBSection

100     Set cDib = New cDIBSection

102     If cDib.Create(lNewWidth, lNewHeight) Then
104         If (lNewWidth <> m_tBI.bmiHeader.biWidth) Or (lNewHeight <> m_tBI.bmiHeader.biHeight) Then
                ' Change in size, do resample:
106             ResampleDib cDib
            Else
                ' No size change so just return a copy:
108             cDib.LoadPictureBlt m_hDC

            End If

110         Set Resample = cDib

        End If
    
        Exit Function

Resample_Err:
112     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.Resample", Erl)

114     Resume Next
    
End Function

Private Function ResampleDib(ByRef cDibTo As cDIBSection) As Boolean
    
        On Error GoTo ResampleDib_Err
    
        Dim bDibFrom() As Byte

        Dim bDibTo()   As Byte

        Dim tSAFrom    As SAFEARRAY2D

        Dim tSATo      As SAFEARRAY2D

        ' Get the bits in the from DIB section:
100     With tSAFrom
102         .cbElements = 1
104         .cDims = 2
106         .Bounds(0).lLbound = 0
108         .Bounds(0).cElements = m_tBI.bmiHeader.biHeight
110         .Bounds(1).lLbound = 0
112         .Bounds(1).cElements = BytesPerScanLine()
114         .pvData = m_lPtr

        End With

116     CopyMemory ByVal VarPtrArray(bDibFrom()), VarPtr(tSAFrom), 4

        ' Get the bits in the to DIB section:
118     With tSATo
120         .cbElements = 1
122         .cDims = 2
124         .Bounds(0).lLbound = 0
126         .Bounds(0).cElements = cDibTo.Height
128         .Bounds(1).lLbound = 0
130         .Bounds(1).cElements = cDibTo.BytesPerScanLine()
132         .pvData = cDibTo.DIBSectionBitsPtr

        End With

134     CopyMemory ByVal VarPtrArray(bDibTo()), VarPtr(tSATo), 4

        Dim xScale As Single

        Dim yScale As Single

        Dim X      As Long, y As Long, xEnd As Long, xOut As Long

        Dim fX     As Single, fY As Single

        Dim ifY    As Long, ifX As Long

        Dim dX     As Single, dy As Single

        Dim r      As Long, r1 As Single, r2 As Single, r3 As Single, r4 As Single

        Dim g      As Long, G1 As Single, g2 As Single, g3 As Single, g4 As Single

        Dim b      As Long, b1 As Single, b2 As Single, b3 As Single, b4 As Single

        Dim ir1    As Long, ig1 As Long, ib1 As Long

        Dim ir2    As Long, ig2 As Long, ib2 As Long

136     xScale = (Width - 1) / cDibTo.Width
138     yScale = (Height - 1) / cDibTo.Height
    
140     xEnd = cDibTo.Width - 1
        
142     For y = 0 To cDibTo.Height - 1
        
144         fY = y * yScale
146         ifY = Int(fY)
148         dy = fY - ifY
        
150         For X = 0 To xEnd
152             fX = X * xScale
154             ifX = Int(fX)
156             dX = fX - ifX
            
158             ifX = ifX * 3
                ' Interpolate using the four nearest pixels in the source
160             b1 = bDibFrom(ifX, ifY)
162             G1 = bDibFrom(ifX + 1, ifY)
164             r1 = bDibFrom(ifX + 2, ifY)
166             b2 = bDibFrom(ifX + 3, ifY)
168             g2 = bDibFrom(ifX + 4, ifY)
170             r2 = bDibFrom(ifX + 5, ifY)
172             b3 = bDibFrom(ifX, ifY + 1)
174             g3 = bDibFrom(ifX + 1, ifY + 1)
176             r3 = bDibFrom(ifX + 2, ifY + 1)
178             b4 = bDibFrom(ifX + 3, ifY + 1)
180             g4 = bDibFrom(ifX + 4, ifY + 1)
182             r4 = bDibFrom(ifX + 5, ifY + 1)
            
                ' Interplate in x direction:
184             ir1 = r1 * (1 - dy) + r3 * dy
186             ig1 = G1 * (1 - dy) + g3 * dy
188             ib1 = b1 * (1 - dy) + b3 * dy
190             ir2 = r2 * (1 - dy) + r4 * dy
192             ig2 = g2 * (1 - dy) + g4 * dy
194             ib2 = b2 * (1 - dy) + b4 * dy
                ' Interpolate in y:
196             r = ir1 * (1 - dX) + ir2 * dX
198             g = ig1 * (1 - dX) + ig2 * dX
200             b = ib1 * (1 - dX) + ib2 * dX
            
                ' Set output:
202             If (r < 0) Then r = 0
204             If (r > 255) Then r = 255
206             If (g < 0) Then g = 0
208             If (g > 255) Then g = 255
210             If (b < 0) Then b = 0
212             If (b > 255) Then
214                 b = 255

                End If

216             xOut = X * 3
218             bDibTo(xOut, y) = b
220             bDibTo(xOut + 1, y) = g
222             bDibTo(xOut + 2, y) = r
            
224         Next X
        
226     Next y

        ' Clear the temporary array descriptor
        ' (This does not appear to be necessary, but
        ' for safety do it anyway)
228     CopyMemory ByVal VarPtrArray(bDibFrom), 0&, 4
230     CopyMemory ByVal VarPtrArray(bDibTo), 0&, 4
    
        Exit Function

ResampleDib_Err:
232     Call RegistrarError(Err.Number, Err.Description, "cDIBSection.ResampleDib", Erl)

234     Resume Next
    
End Function

Private Sub Class_Terminate()
    
    On Error GoTo Class_Terminate_Err
    
    ClearUp
    
    Exit Sub

Class_Terminate_Err:
    Call RegistrarError(Err.Number, Err.Description, "cDIBSection.Class_Terminate", Erl)

    Resume Next
    
End Sub

