VERSION 5.00
Begin VB.UserControl lvButtons_H 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   ClientHeight    =   495
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1335
   ClipControls    =   0   'False
   DefaultCancel   =   -1  'True
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   OLEDropMode     =   1  'Manual
   ScaleHeight     =   33
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   89
   ToolboxBitmap   =   "lvButtons.ctx":0000
End
Attribute VB_Name = "lvButtons_H"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

' LaVolpe Button (c) by LaVolpe oct/2005

' Note on use. The biggest question about this button control is its size.
' This control is NOT intended to be compiled into your application,
' it is intended to be compiled as a separate OCX and packaged with your app.

' This button control was inspired by Gonchuki's Chameleon Button v1.x. The
' 1st three versions of this control were based off of his control but
' eventually scrapped because of memory leaks, faulty logic and some buggy
' code; mostly on my part. Any code in this version that is similar to Gonchuki's
' control are coincidence with the exception of the following routines...
' The ShadeColor and the Step calculations in DrawButtonBackground routines
' for XP colors are formulas found in Gonchuki's v1.x and credit goes to
' him & Ghuran Kartal for the formula.

' last update: 2003Sep12. Memory leak when creating fonts. The button fonts were created too
'                                      early and subsequently overwritten without being deleted first.

'/////// Public Events sent back to the parent container
Public Event MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)

Public Event MouseUp(Button As Integer, Shift As Integer, X As Single, y As Single)

Public Event MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)

Public Event KeyDown(KeyCode As Integer, Shift As Integer)

Public Event KeyPress(KeyAscii As Integer)

Public Event KeyUp(KeyCode As Integer, Shift As Integer)

Public Event MouseOnButton(OnButton As Boolean)

Public Event Click()
Attribute Click.VB_MemberFlags = "200"

Public Event DoubleClick(Button As Integer)   ' added benefit

Public Event OLECompleteDrag(Effect As Long)

Public Event OLEDragDrop(data As DataObject, _
                         Effect As Long, _
                         Button As Integer, _
                         Shift As Integer, _
                         X As Single, _
                         y As Single)

Public Event OLEDragOver(data As DataObject, _
                         Effect As Long, _
                         Button As Integer, _
                         Shift As Integer, _
                         X As Single, _
                         y As Single, _
                         State As Integer)

Public Event OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)

Public Event OLESetData(data As DataObject, DataFormat As Integer)

Public Event OLEStartDrag(data As DataObject, AllowedEffects As Long)

' GDI32 Function Calls
' =====================================================================
' DC manipulation
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Integer

Private Declare Function GetMapMode Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function GetGDIObject _
                Lib "gdi32" _
                Alias "GetObjectA" (ByVal hObject As Long, _
                                    ByVal nCount As Long, _
                                    lpObject As Any) As Long

Private Declare Function SelectObject _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal hObject As Long) As Long

Private Declare Function SetMapMode _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal nMapMode As Long) As Long

' Region Forming functions
Private Declare Function CombineRgn _
                Lib "gdi32" (ByVal hDestRgn As Long, _
                             ByVal hSrcRgn1 As Long, _
                             ByVal hSrcRgn2 As Long, _
                             ByVal nCombineMode As Long) As Long

Private Const RGN_DIFF = 4

Private Declare Function CreateEllipticRgn _
                Lib "gdi32" (ByVal X1 As Long, _
                             ByVal Y1 As Long, _
                             ByVal X2 As Long, _
                             ByVal Y2 As Long) As Long

Private Declare Function CreatePolygonRgn _
                Lib "gdi32" (lpPoint As POINTAPI, _
                             ByVal nCount As Long, _
                             ByVal nPolyFillMode As Long) As Long

Private Declare Function CreateRectRgn _
                Lib "gdi32" (ByVal X1 As Long, _
                             ByVal Y1 As Long, _
                             ByVal X2 As Long, _
                             ByVal Y2 As Long) As Long

Private Declare Function GetRgnBox _
                Lib "gdi32" (ByVal hRgn As Long, _
                             lpRect As RECT) As Long

Private Declare Function SelectClipRgn _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal hRgn As Long) As Long

Private Declare Function OffsetRgn _
                Lib "gdi32" (hRgn As Long, _
                             ByVal X As Long, _
                             ByVal y As Long) As Long

' Other drawing functions
Private Declare Function Arc _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal nLeftRect As Long, _
                             ByVal nTopRect As Long, _
                             ByVal nRightRect As Long, _
                             ByVal nBottomRect As Long, _
                             ByVal nXStartArc As Long, _
                             ByVal nYStartArc As Long, _
                             ByVal nXEndArc As Long, _
                             ByVal nYEndArc As Long) As Long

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

Private Declare Function CreateBitmap _
                Lib "gdi32" (ByVal nWidth As Long, _
                             ByVal nHeight As Long, _
                             ByVal nPlanes As Long, _
                             ByVal nBitCount As Long, _
                             lpBits As Any) As Long

Private Declare Function CreateCompatibleBitmap _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal nWidth As Long, _
                             ByVal nHeight As Long) As Long

Private Declare Function CreateFontIndirect _
                Lib "gdi32" _
                Alias "CreateFontIndirectA" (lpLogFont As LOGFONT) As Long

Private Declare Function CreatePen _
                Lib "gdi32" (ByVal nPenStyle As Long, _
                             ByVal nWidth As Long, _
                             ByVal crColor As Long) As Long

Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long

Private Declare Function FrameRgn _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal hRgn As Long, _
                             ByVal hBrush As Long, _
                             ByVal nWidth As Long, _
                             ByVal nHeight As Long) As Long

Private Declare Function GetBkColor Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function GetPixel _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal X As Long, _
                             ByVal y As Long) As Long

Private Declare Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long

Private Declare Function GetTextColor Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function PatBlt _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal X As Long, _
                             ByVal y As Long, _
                             ByVal nWidth As Long, _
                             ByVal nHeight As Long, _
                             ByVal dwRop As Long) As Long

Private Declare Function Polyline _
                Lib "gdi32" (ByVal hdc As Long, _
                             lpPoint As POINTAPI, _
                             ByVal nCount As Long) As Long

Private Declare Function RealizePalette Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function Rectangle _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal X1 As Long, _
                             ByVal Y1 As Long, _
                             ByVal X2 As Long, _
                             ByVal Y2 As Long) As Long

Private Declare Function SelectPalette _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal hPalette As Long, _
                             ByVal bForceBackground As Long) As Long

Private Declare Function SetBkColor _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal crColor As Long) As Long

Private Declare Function SetBkMode _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal nBkMode As Long) As Long

Private Declare Function SetPixel _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal X As Long, _
                             ByVal y As Long, _
                             ByVal crColor As Long) As Long

Private Declare Function SetTextColor _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal crColor As Long) As Long

Private Declare Function StretchBlt _
                Lib "gdi32" (ByVal hdc As Long, _
                             ByVal X As Long, _
                             ByVal y As Long, _
                             ByVal nWidth As Long, _
                             ByVal nHeight As Long, _
                             ByVal hSrcDC As Long, _
                             ByVal xSrc As Long, _
                             ByVal ySrc As Long, _
                             ByVal nSrcWidth As Long, _
                             ByVal nSrcHeight As Long, _
                             ByVal dwRop As Long) As Long

' KERNEL32 Function Calls
' =====================================================================
Private Declare Sub CopyMemory _
                Lib "kernel32" _
                Alias "RtlMoveMemory" (pDest As Any, _
                                       pSource As Any, _
                                       ByVal ByteLen As Long)

' USER32 Function Calls
' =====================================================================
' General Windows related functions
Private Declare Function CopyImage _
                Lib "user32" (ByVal handle As Long, _
                              ByVal imageType As Long, _
                              ByVal newWidth As Long, _
                              ByVal newHeight As Long, _
                              ByVal lFlags As Long) As Long

Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long

Private Declare Function DrawFocusRect _
                Lib "user32" (ByVal hdc As Long, _
                              lpRect As RECT) As Long

Private Declare Function DrawIconEx _
                Lib "user32" (ByVal hdc As Long, _
                              ByVal xLeft As Long, _
                              ByVal yTop As Long, _
                              ByVal hIcon As Long, _
                              ByVal cxWidth As Long, _
                              ByVal cyWidth As Long, _
                              ByVal istepIfAniCur As Long, _
                              ByVal hbrFlickerFreeDraw As Long, _
                              ByVal diFlags As Long) As Long

Private Declare Function DrawText _
                Lib "user32" _
                Alias "DrawTextA" (ByVal hdc As Long, _
                                   ByVal lpStr As String, _
                                   ByVal nCount As Long, _
                                   lpRect As RECT, _
                                   ByVal wFormat As Long) As Long

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long

Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long

Private Declare Function GetIconInfo _
                Lib "user32" (ByVal hIcon As Long, _
                              piconinfo As ICONINFO) As Long

Private Declare Function GetProp _
                Lib "user32" _
                Alias "GetPropA" (ByVal hWnd As Long, _
                                  ByVal lpString As String) As Long

Private Declare Function GetWindowRect _
                Lib "user32" (ByVal hWnd As Long, _
                              lpRect As RECT) As Long

Private Declare Function GetWindowRgn _
                Lib "user32" (ByVal hWnd As Long, _
                              ByVal hRgn As Long) As Long

Private Declare Function InflateRect _
                Lib "user32" (lpRect As RECT, _
                              ByVal X As Long, _
                              ByVal y As Long) As Long

Private Declare Function KillTimer _
                Lib "user32" (ByVal hWnd As Long, _
                              ByVal nIDEvent As Long) As Long

Private Declare Function MoveWindow _
                Lib "user32" (ByVal hWnd As Long, _
                              ByVal X As Long, _
                              ByVal y As Long, _
                              ByVal nWidth As Long, _
                              ByVal nHeight As Long, _
                              ByVal bRepaint As Long) As Long

Private Declare Function OffsetRect _
                Lib "user32" (lpRect As RECT, _
                              ByVal X As Long, _
                              ByVal y As Long) As Long

Private Declare Function PostMessage _
                Lib "user32" _
                Alias "PostMessageA" (ByVal hWnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      ByVal lParam As Long) As Long

Private Declare Function ReleaseCapture Lib "user32" () As Long

Private Declare Function ReleaseDC _
                Lib "user32" (ByVal hWnd As Long, _
                              ByVal hdc As Long) As Long

Private Declare Function RemoveProp _
                Lib "user32" _
                Alias "RemovePropA" (ByVal hWnd As Long, _
                                     ByVal lpString As String) As Long

Private Declare Function ScreenToClient _
                Lib "user32" (ByVal hWnd As Long, _
                              lpPoint As POINTAPI) As Long

Private Declare Function SetCapture Lib "user32" (ByVal hWnd As Long) As Long

Private Declare Function SetProp _
                Lib "user32" _
                Alias "SetPropA" (ByVal hWnd As Long, _
                                  ByVal lpString As String, _
                                  ByVal hData As Long) As Long

Private Declare Function SetRect _
                Lib "user32" (lpRect As RECT, _
                              ByVal X1 As Long, _
                              ByVal Y1 As Long, _
                              ByVal X2 As Long, _
                              ByVal Y2 As Long) As Long

Private Declare Function SetTimer _
                Lib "user32" (ByVal hWnd As Long, _
                              ByVal nIDEvent As Long, _
                              ByVal uElapse As Long, _
                              ByVal lpTimerFunc As Long) As Long

Private Declare Function SetWindowRgn _
                Lib "user32" (ByVal hWnd As Long, _
                              ByVal hRgn As Long, _
                              ByVal bRedraw As Long) As Long

Private Declare Function WindowFromPoint _
                Lib "user32" (ByVal xPoint As Long, _
                              ByVal yPoint As Long) As Long

' Standard TYPE Declarations used
' =====================================================================
Private Type POINTAPI                ' general use. Typically used for cursor location

    X As Long
    y As Long

End Type

Private Type RECT                    ' used to set/ref boundaries of a rectangle

    Left As Long
    Top As Long
    Right As Long
    Bottom As Long

End Type

Private Type BITMAP                  ' used to determine if an image is a bitmap

    bmType As Long
    bmWidth As Long
    bmHeight As Long
    bmWidthBytes As Long
    bmPlanes As Integer
    bmBitsPixel As Integer
    bmBits As Long

End Type

Private Type ICONINFO                ' used to determine if image is an icon

    fIcon As Long
    xHotSpot As Long
    yHotSpot As Long
    hbmMask As Long
    hbmColor As Long

End Type

Private Type LOGFONT               ' used to create fonts

    lfHeight As Long
    lfWidth As Long
    lfEscapement As Long
    lfOrientation As Long
    lfWeight As Long
    lfItalic As Byte
    lfUnderline As Byte
    lfStrikeOut As Byte
    lfCharSet As Byte
    lfOutPrecision As Byte
    lfClipPrecision As Byte
    lfQuality As Byte
    lfPitchAndFamily As Byte
    lfFaceName As String * 32

End Type

' Custom TYPE Declarations used
' =====================================================================
Private Type ButtonDCInfo    ' used to manage the drawing DC

    hdc As Long              ' the temporary DC handle
    OldBitmap As Long        ' the original bitmap of the DC
    OldPen As Long           ' the original pen of the DC
    OldBrush As Long         ' the original brush of the DC
    ClipRgn As Long          ' used for circular button borders
    ClipBorder As Long         ' used for shaped buttons with borders
    OldFont As Long          ' the original font of the DC

End Type

Private Type ButtonProperties

    bCaption As String                           ' button caption
    bCaptionAlign As AlignmentConstants          ' caption alignment (3 options)
    bCaptionStyle As CaptionEffectConstants      ' raised/sunken/default
    bBackStyle As BackStyleConstants             ' style of button (8 options)
    bStatus As Integer                           ' 0=Up, 1=Focus, 2=Down, 4=Hover
    bShape As ButtonStyleConstants               ' shape of button (rect, diagonal, circle)
    bSegPts As POINTAPI                          ' left/right offsets for diagonal button
    bRect As RECT                                ' cached caption's bounding rectangle
    bShowFocus As Boolean                        ' flag to display/hide focus rectangle
    bBackHover As Long                           ' button back color when mouse hovers
    bForeHover As Long                           ' button text color when mouse hovers
    bLockHover As HoverLockConstants             ' allows/restricts hover colors same as normal button colors (4 options)
    bGradient As GradientConstants               ' 4 gradient directions
    bGradientColor As Long                       ' Gradient color to use
    bMode As ButtonModeConstants
    bValue As Boolean
    bCustomClick As CustomCickConstants

End Type

Private Type ImageProperties

    image As StdPicture                          ' button image
    TransImage As Long
    TransSize As POINTAPI
    Align As ImagePlacementConstants             ' image alignment (6 options)
    Size As Integer                              ' image size (5 options)
    iRect As RECT                                ' cached image's bounding rectangle
    SourceSize As POINTAPI                       ' cached source image dimensions

    type As Long                                 ' cached source image type (bmp/ico)

End Type

' Standard CONSTANTS as Constants or Enumerators
' =====================================================================
Private Const WHITENESS = &HFF0062

Private Const CI_BITMAP = &H0

Private Const CI_ICON = &H1

Private Const WM_KEYDOWN As Long = &H100

' //////////// Custom Colors \\\\\\\\\\\\\\\\\
Private Const vbGray = 8421504

' //////////// DrawText API Constants \\\\\\\\\\\\\\
Private Const DT_CALCRECT = &H400

Private Const DT_CENTER = &H1

Private Const DT_LEFT = &H0

Private Const DT_RIGHT = &H2

Private Const DT_WORDBREAK = &H10

' ///////////////// PROJECT-WIDE VARIABLES \\\\\\\\\\\\\\
Private ButtonDC       As ButtonDCInfo       ' menu DC for drawing menu items

Private myProps        As ButtonProperties    ' cached button properties

Private myImage        As ImageProperties     ' cached image properties

Private bNoRefresh     As Boolean          ' flag to prevent drawing when multiple properties are changing

Private curBackColor   As Long           ' control's back color

Private adjBackColorUp As Long         ' cached backcolor in UP state

Private adjBackColorDn As Long         ' cached backcolor in DOWN state

Private adjHoverColor  As Long          ' cached hover backcolor

Private mButton        As Integer             ' used to prevent right click firing a click event

Private bTimerActive   As Boolean        ' indication mouse is over a button

Private cParentBC      As Long              ' parent control's back color

Private cCheckBox      As Long              ' cached color for checkbox

Private bKeyDown       As Boolean            ' used to properly display checkboxes

' Custom CONSTANTS as Constants or Enumerators
' =====================================================================
' ////////////// Used to set/reset HDC objects \\\\\\\\\\\\\\
Private Enum ColorObjects

    cObj_Brush = 0
    cObj_Pen = 1
    cObj_Text = 2

End Enum

' ////////////// Button Properties \\\\\\\\\\\\\\\
Public Enum ImagePlacementConstants ' image alignment

    lv_LeftEdge = 0
    lv_LeftOfCaption = 1
    lv_RightEdge = 2
    lv_RightOfCaption = 3
    lv_TopCenter = 4
    lv_BottomCenter = 5

End Enum

Public Enum ImageSizeConstants      ' image sizes

    lv_16x16 = 0
    lv_24x24 = 1
    lv_32x32 = 2
    lv_Fill_Stretch = 3
    lv_Fill_ScaleUpDown = 4

End Enum

Public Enum ButtonModeConstants

    lv_CommandButton = 0
    lv_CheckBox = 1
    lv_OptionButton = 2

End Enum

Public Enum ButtonStyleConstants    ' button shapes

    lv_Rectangular = 0
    lv_LeftDiagonal = 1
    lv_RightDiagonal = 2
    lv_FullDiagonal = 3
    lv_Round3D = 4                 ' border changes gradients when clicked
    lv_Round3DFixed = 5         ' no longer applicable, any previous buttons set to this style are now duplicate lv_Round3D
    lv_RoundFlat = 6                ' 1-pixel black border
    lv_CustomFlat = 7      ' button takes shape from bitmap. No border
    lv_Custom3DBorder = 8      ' same as above but has a small 3D border

End Enum

Public Enum HoverLockConstants      ' hover lock options

    lv_LockTextandBackColor = 0
    lv_LockTextColorOnly = 1
    lv_LockBackColorOnly = 2
    lv_NoLocks = 3

End Enum

Public Enum CustomCickConstants

    lv_cDefault = 0
    lv_cNorth = 1
    lv_cNorthEast = 2
    lv_cNorthWest = 3
    lv_cSouthEast = 4
    lv_cSouthWest = 5
    lv_cEast = 6
    lv_cSouth = 7
    lv_cWest = 8

End Enum

Public Enum GradientConstants       ' gradient directions

    lv_NoGradient = 0
    lv_Left2Right = 1
    lv_Right2Left = 2
    lv_Top2Bottom = 3
    lv_Bottom2Top = 4

End Enum

Public Enum CaptionEffectConstants  ' caption styles

    lv_Default = 0
    lv_Sunken = 1
    lv_Raised = 2

End Enum

Public Enum FontStyles

    lv_PlainStyle = 0
    lv_Bold = 2
    lv_Italic = 4
    lv_Underline = 8
    lv_BoldItalic = 2 Or 4
    lv_BoldUnderline = 2 Or 8
    lv_ItalicUnderline = 4 Or 8
    lv_BoldItalicUnderline = 2 Or 4 Or 8

End Enum

Public Enum BackStyleConstants      ' button styles

    lv_w95 = 0
    lv_w31 = 1
    lv_XP = 2
    lv_Java = 3
    lv_Flat = 4
    lv_hover = 5
    lv_Netscape = 6
    lv_Macintosh = 7

End Enum

Public Property Let ButtonStyle(Style As BackStyleConstants)
Attribute ButtonStyle.VB_Description = "Various operating system button styles"
    
        On Error GoTo ButtonStyle_Err

        ' Sets the style of button to be displayed

100     If Style < 0 Or Style > 7 Then Exit Property

        Dim lastStyle As Integer

102     lastStyle = myProps.bBackStyle
104     myProps.bBackStyle = Style

        ' no need to change shapes for custom buttons or round buttons that are not changing to/from Hover
106     If myProps.bShape < lv_Round3D Or myProps.bShape < lv_CustomFlat And (myProps.bBackStyle = lv_hover Or lastStyle = lv_hover) Then CreateButtonRegion        ' re-create the button shape
108     CalculateBoundingRects False            ' recalculate the text/image bounding rectangles
110     GetGDIMetrics "BackColor"          ' cache base colors
112     RedrawButton
114     PropertyChanged "BackStyle"
    
        Exit Property

ButtonStyle_Err:
116     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ButtonStyle", Erl)

118     Resume Next
    
End Property

Public Property Get ButtonStyle() As BackStyleConstants
    
        On Error GoTo ButtonStyle_Err
    
100     ButtonStyle = myProps.bBackStyle
    
        Exit Property

ButtonStyle_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ButtonStyle", Erl)

104     Resume Next
    
End Property

Public Property Let Mode(nMode As ButtonModeConstants)
Attribute Mode.VB_Description = "Command button, check box or option button mode"
    
        On Error GoTo Mode_Err

        ' Sets the button function/mode

100     If nMode < lv_CommandButton Or nMode > lv_OptionButton Then Exit Property
102     If myProps.bMode = lv_OptionButton Then

            ' option buttons. Need to remove references if the Mode changed
104         If nMode < lv_OptionButton Then Call ToggleOptionButtons(-1)

        End If

106     If myProps.bMode < lv_OptionButton And nMode = lv_OptionButton Then
108         Call ToggleOptionButtons(1) ' add this instance to optionbutton collection

        End If

110     If nMode = lv_CommandButton And myProps.bMode > lv_CommandButton Then Me.Value = False
112     myProps.bMode = nMode
114     RedrawButton
116     PropertyChanged "Mode"
    
        Exit Property

Mode_Err:
118     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.Mode", Erl)

120     Resume Next
    
End Property

Public Property Get Mode() As ButtonModeConstants
    
        On Error GoTo Mode_Err
    
100     Mode = myProps.bMode
    
        Exit Property

Mode_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.Mode", Erl)

104     Resume Next
    
End Property

Public Property Let Caption(sCaption As String)
Attribute Caption.VB_Description = "The caption of the button. Double pipe (||) is a line break."
Attribute Caption.VB_ProcData.VB_Invoke_PropertyPut = ";Appearance"
Attribute Caption.VB_UserMemId = -518
Attribute Caption.VB_MemberFlags = "200"
    
        On Error GoTo Caption_Err

        ' Sets the button caption & hot key for the control

        Dim i As Integer, j As Integer

        ' We look from right to left. VB uses this logic & so do I
100     i = InStrRev(sCaption, "&")

102     Do While i

104         If mid$(sCaption, i, 2) = "&&" Then
106             i = InStrRev(i - 1, sCaption, "&")
            Else
108             j = i + 1
110             i = 0

            End If

        Loop

        ' if found, we use the next character as a hot key
112     If j Then AccessKeys = mid$(sCaption, j, 1)
114     myProps.bCaption = sCaption                     ' cache the caption
116     CalculateBoundingRects False                          ' recalculate button text/image bounding rects
118     RedrawButton
120     PropertyChanged "Caption"
    
        Exit Property

Caption_Err:
122     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.Caption", Erl)

124     Resume Next
    
End Property

Public Property Get Caption() As String
    
        On Error GoTo Caption_Err
    
100     Caption = myProps.bCaption
    
        Exit Property

Caption_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.Caption", Erl)

104     Resume Next
    
End Property

Public Property Let CaptionAlign(nAlign As AlignmentConstants)
Attribute CaptionAlign.VB_Description = "Horizontal alignment of caption on the button."
Attribute CaptionAlign.VB_ProcData.VB_Invoke_PropertyPut = ";Appearance"
    
        On Error GoTo CaptionAlign_Err

        ' Caption options: Left, Right or Center Justified

100     If nAlign < vbLeftJustify Or nAlign > vbCenter Then Exit Property
102     If myImage.Align > lv_RightOfCaption And nAlign < vbCenter And (myImage.SourceSize.X + myImage.SourceSize.y) > 0 Then

            ' also prevent left/right justifying captions when image is centered in caption
104         If UserControl.ambient.UserMode = False Then
                ' if not in user mode, then explain whey it is prevented
106             MsgBox "When button images are aligned top/bottom center, " & vbCrLf & "button captions can only be center aligned", vbOKOnly + vbInformation

            End If

            Exit Property

        End If

108     myProps.bCaptionAlign = nAlign
110     CalculateBoundingRects False              ' recalculate text/image bounding rects
112     RedrawButton
114     PropertyChanged "CapAlign"
    
        Exit Property

CaptionAlign_Err:
116     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.CaptionAlign", Erl)

118     Resume Next
    
End Property

Public Property Get CaptionAlign() As AlignmentConstants
    
        On Error GoTo CaptionAlign_Err
    
100     CaptionAlign = myProps.bCaptionAlign
    
        Exit Property

CaptionAlign_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.CaptionAlign", Erl)

104     Resume Next
    
End Property

Public Property Let CaptionStyle(nStyle As CaptionEffectConstants)
Attribute CaptionStyle.VB_Description = "Flat, Embossed or Engraved effects"
    
        On Error GoTo CaptionStyle_Err

        ' Sets the style, raised/sunken or flat (default)

100     If nStyle < lv_Default Or nStyle > lv_Raised Then Exit Property
102     myProps.bCaptionStyle = nStyle
104     PropertyChanged "CapStyle"

106     If Len(myProps.bCaption) Then
108         CalculateBoundingRects False
110         RedrawButton

        End If
    
        Exit Property

CaptionStyle_Err:
112     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.CaptionStyle", Erl)

114     Resume Next
    
End Property

Public Property Get CaptionStyle() As CaptionEffectConstants
    
        On Error GoTo CaptionStyle_Err
    
100     CaptionStyle = myProps.bCaptionStyle
    
        Exit Property

CaptionStyle_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.CaptionStyle", Erl)

104     Resume Next
    
End Property

Public Property Let CustomClick(nOpt As CustomCickConstants)
Attribute CustomClick.VB_Description = "Custom shaped buttons only. Moves the button vs the traditional click effect."
    
        On Error GoTo CustomClick_Err

100     If nOpt < lv_cDefault Or nOpt > lv_cWest Then Exit Property
102     If Not ambient.UserMode And myProps.bShape < lv_CustomFlat And nOpt > lv_cDefault Then
104         MsgBox "This property has no effect unless the Button Shape is a custom shape.", vbInformation + vbOKOnly

        End If

106     myProps.bCustomClick = nOpt
108     PropertyChanged "CustomClick"
    
        Exit Property

CustomClick_Err:
110     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.CustomClick", Erl)

112     Resume Next
    
End Property

Public Property Get CustomClick() As CustomCickConstants
    
        On Error GoTo CustomClick_Err
    
100     CustomClick = myProps.bCustomClick
    
        Exit Property

CustomClick_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.CustomClick", Erl)

104     Resume Next
    
End Property

Public Property Let ButtonShape(nShape As ButtonStyleConstants)
Attribute ButtonShape.VB_Description = "Rectangular or various diagonal shapes"
Attribute ButtonShape.VB_ProcData.VB_Invoke_PropertyPut = ";Appearance"
    
        On Error GoTo ButtonShape_Err

        ' Sets the button's shape (rectangular, diagonal, or circular)

100     If nShape < lv_Rectangular Or nShape > lv_Custom3DBorder Then Exit Property
102     If nShape > lv_RoundFlat Then   ' custom shapes
104         If Me.Picture Is Nothing Or myImage.type = CI_ICON Then
106             If Not ambient.UserMode Then MsgBox "The Picture Property must be assigned first and must be a bitmap or JPEG.", vbInformation + vbOKOnly
                Exit Property
            Else

108             If Me.PictureSize <> lv_Fill_ScaleUpDown Then
110                 DelayDrawing True
112                 Me.PictureSize = lv_Fill_ScaleUpDown
114                 bNoRefresh = False

                End If

            End If

        End If

116     myProps.bShape = nShape

118     If myProps.bCaptionAlign <> vbCenter Then myProps.bCaptionAlign = vbCenter
120     Call UserControl_Resize
122     myProps.bCaptionAlign = Me.CaptionAlign
124     DelayDrawing False
126     PropertyChanged "Shape"
    
        Exit Property

ButtonShape_Err:
128     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ButtonShape", Erl)

130     Resume Next
    
End Property

Public Property Get ButtonShape() As ButtonStyleConstants
    
        On Error GoTo ButtonShape_Err
    
100     ButtonShape = myProps.bShape
    
        Exit Property

ButtonShape_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ButtonShape", Erl)

104     Resume Next
    
End Property

Public Property Set Picture(xPic As StdPicture)
Attribute Picture.VB_Description = "The image used to display on the button."
    
        On Error GoTo Picture_Err

        ' Sets the button image which to display
100     Set myImage.image = xPic

102     If myImage.Size = 0 Then myImage.Size = 16
104     GetGDIMetrics "Picture"

106     If myProps.bShape > lv_RoundFlat Then   ' custom shapes
108         If xPic Is Nothing Then
110             Me.ButtonShape = lv_Rectangular
            Else

112             If myImage.type = CI_ICON Then
114                 Me.ButtonShape = lv_Rectangular

116                 If Not ambient.UserMode Then MsgBox "Icons cannot be used for custom buttons. Only use bitmaps or JPEGs." & vbCrLf & "Button was changed to Rectangular shaped.", vbInformation + vbOKOnly

                End If

            End If

118         Call UserControl_Resize
        Else
120         CalculateBoundingRects True              ' recalculate button's text/image bounding rects
122         RedrawButton

        End If

124     PropertyChanged "Image"
    
        Exit Property

Picture_Err:
126     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.Picture", Erl)

128     Resume Next
    
End Property

Public Property Get Picture() As StdPicture
    
        On Error GoTo Picture_Err
    
100     Set Picture = myImage.image
    
        Exit Property

Picture_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.Picture", Erl)

104     Resume Next
    
End Property

Public Property Let PictureAlign(ImgAlign As ImagePlacementConstants)
Attribute PictureAlign.VB_Description = "Alignment of the button image in relation to the caption and/or button."
    
        On Error GoTo PictureAlign_Err

        ' Image alignment options for button (6 different positions)

100     If ImgAlign < lv_LeftEdge Or ImgAlign > lv_BottomCenter Then Exit Property
102     myImage.Align = ImgAlign

104     If ImgAlign = lv_BottomCenter Or ImgAlign = lv_TopCenter Then CaptionAlign = vbCenter
106     CalculateBoundingRects False             ' recalculate button's text/image bounding rects
108     RedrawButton
110     PropertyChanged "ImgAlign"
    
        Exit Property

PictureAlign_Err:
112     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.PictureAlign", Erl)

114     Resume Next
    
End Property

Public Property Get PictureAlign() As ImagePlacementConstants
    
        On Error GoTo PictureAlign_Err
    
100     PictureAlign = myImage.Align
    
        Exit Property

PictureAlign_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.PictureAlign", Erl)

104     Resume Next
    
End Property

Public Property Let Enabled(bEnabled As Boolean)
Attribute Enabled.VB_Description = "Determines if events are fired for this button."
Attribute Enabled.VB_ProcData.VB_Invoke_PropertyPut = ";Behavior"
Attribute Enabled.VB_UserMemId = -514
    
        On Error GoTo Enabled_Err

        ' Enables or disables the button

100     If bEnabled = UserControl.Enabled Then Exit Property
102     UserControl.Enabled = bEnabled

104     If myProps.bBackStyle = 3 And myProps.bMode = lv_CommandButton And myProps.bShape < lv_Round3D Then
            ' java disabled does not have the lower-left/upper-right pixels
106         DelayDrawing True
108         CreateButtonRegion
110         CalculateBoundingRects False
112         DelayDrawing False
        Else
114         RedrawButton

        End If

116     PropertyChanged "Enabled"
    
        Exit Property

Enabled_Err:
118     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.Enabled", Erl)

120     Resume Next
    
End Property

Public Property Get Enabled() As Boolean
    
        On Error GoTo Enabled_Err
    
100     Enabled = UserControl.Enabled
    
        Exit Property

Enabled_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.Enabled", Erl)

104     Resume Next
    
End Property

Public Property Let ShowFocusRect(bShow As Boolean)
Attribute ShowFocusRect.VB_Description = "Allows or prevents a focus rectangle from being displayed. In design mode, this may always be displayed for button set as Default."
Attribute ShowFocusRect.VB_ProcData.VB_Invoke_PropertyPut = ";Appearance"
    
        On Error GoTo ShowFocusRect_Err

        ' Shows/hides the focus rectangle when button comes into focus

100     myProps.bShowFocus = bShow

102     If ((myProps.bStatus And 1) = 1) Then

            ' if currently has the focus, then we take it off
104         If ambient.UserMode Then
106             myProps.bStatus = myProps.bStatus And Not 1
108             RedrawButton
            Else
                ' however, we don't if it is the default button
110             MsgBox "The focus rectangle may appear on default buttons ONLY while in design mode, " & vbCrLf & "but will not appear when the form is running.", vbInformation + vbOKOnly

            End If

        Else
112         RedrawButton

        End If

114     PropertyChanged "Focus"
    
        Exit Property

ShowFocusRect_Err:
116     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ShowFocusRect", Erl)

118     Resume Next
    
End Property

Public Property Get ShowFocusRect() As Boolean
    
        On Error GoTo ShowFocusRect_Err
    
100     ShowFocusRect = myProps.bShowFocus
    
        Exit Property

ShowFocusRect_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ShowFocusRect", Erl)

104     Resume Next
    
End Property

Public Property Let Value(bValue As Boolean)
Attribute Value.VB_Description = "Applicable to only check box or option button modes: True or False"
Attribute Value.VB_UserMemId = 0
    
        On Error GoTo value_Err

        ' For option button & check box modes

100     If myProps.bMode = lv_CommandButton And bValue = True Then

            ' TRUE values for command buttons not allowed
102         If Not UserControl.ambient.UserMode Then
104             MsgBox "This property is not applicable for command button modes.", vbInformation + vbOKOnly

            End If

            Exit Property

        End If

106     myProps.bValue = bValue

        ' if optionbutton now true, need to toggle the other options buttons off
108     If bValue And myProps.bMode = lv_OptionButton Then Call ToggleOptionButtons(0)
110     RedrawButton
112     PropertyChanged "Value"
    
        Exit Property

value_Err:
114     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.value", Erl)

116     Resume Next
    
End Property

Public Property Get Value() As Boolean
    
        On Error GoTo value_Err
    
100     Value = myProps.bValue
    
        Exit Property

value_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.value", Erl)

104     Resume Next
    
End Property

Public Property Let PictureSize(nSize As ImageSizeConstants)
Attribute PictureSize.VB_Description = "Various sizes for images used on buttons. Last 2 options center image automatically."
    
        On Error GoTo PictureSize_Err

        ' Sets up to 5 picture sizes

100     If PictureSize < lv_16x16 Or PictureSize > lv_Fill_ScaleUpDown Then Exit Property
102     If myProps.bShape > lv_RoundFlat Then
104         If Not ambient.UserMode Then MsgBox "The picture size cannot be changed for Shaped buttons", vbInformation + vbOKOnly
            Exit Property

        End If

106     myImage.Size = (nSize + 2) * 8      ' I just want the size as pixel x pixel
108     CalculateBoundingRects True         ' recalculate text/image bounding rects
110     RedrawButton
112     PropertyChanged "ImgSize"

114     If myProps.bShape > lv_RoundFlat Then Call UserControl_Resize
    
        Exit Property

PictureSize_Err:
116     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.PictureSize", Erl)

118     Resume Next
    
End Property

Public Property Get PictureSize() As ImageSizeConstants
    
        On Error GoTo PictureSize_Err

100     If myImage.Size = 0 Then myImage.Size = 16
        ' parameters are 0,1,2,3,4 & 5, but we store them as 16,24,32,40, & 44
102     PictureSize = Choose(myImage.Size / 8 - 1, lv_16x16, lv_24x24, lv_32x32, lv_Fill_Stretch, lv_Fill_ScaleUpDown)
    
        Exit Property

PictureSize_Err:
104     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.PictureSize", Erl)

106     Resume Next
    
End Property

Public Property Let MousePointer(nPointer As MousePointerConstants)
Attribute MousePointer.VB_Description = "Various optional mouse pointers to use when mouse is over the button"
    
        On Error GoTo MousePointer_Err

        ' Sets the mouse pointer for the button

100     UserControl.MousePointer = nPointer
102     PropertyChanged "mPointer"
    
        Exit Property

MousePointer_Err:
104     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.MousePointer", Erl)

106     Resume Next
    
End Property

Public Property Get MousePointer() As MousePointerConstants
    
        On Error GoTo MousePointer_Err
    
100     MousePointer = UserControl.MousePointer
    
        Exit Property

MousePointer_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.MousePointer", Erl)

104     Resume Next
    
End Property

Public Property Set MouseIcon(nIcon As StdPicture)
Attribute MouseIcon.VB_Description = "Icon or cursor used to display when mouse is over the button. MousePointer must be set to Custom."

        ' Sets the mouse icon for the button, MousePointer must be vbCustom

        On Error GoTo ShowPropertyError

100     Set UserControl.MouseIcon = nIcon

102     If Not nIcon Is Nothing Then
104         Me.MousePointer = vbCustom
106         PropertyChanged "mIcon"

        End If

        Exit Property
ShowPropertyError:

108     If ambient.UserMode = False Then MsgBox Err.Description, vbInformation + vbOKOnly, "Select .ico Or .cur Files Only"

End Property

Public Property Get MouseIcon() As StdPicture
    
        On Error GoTo MouseIcon_Err
    
100     Set MouseIcon = UserControl.MouseIcon
    
        Exit Property

MouseIcon_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.MouseIcon", Erl)

104     Resume Next
    
End Property

Public Property Set font(nFont As StdFont)
Attribute font.VB_Description = "Font used to display the caption."
Attribute font.VB_ProcData.VB_Invoke_PropertyPutRef = ";Font"
    
        On Error GoTo font_Err

        ' Sets the control's font & also the logical font to use on off-screen DC

100     Set UserControl.font = nFont
102     GetGDIMetrics "Font"
104     CalculateBoundingRects False          ' recalculate caption's text/image bounding rects
106     RedrawButton

108     PropertyChanged "Font"
    
        Exit Property

font_Err:
110     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.font", Erl)

112     Resume Next
    
End Property

Public Property Get font() As StdFont
    
        On Error GoTo font_Err
    
100     Set font = UserControl.font
    
        Exit Property

font_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.font", Erl)

104     Resume Next
    
End Property

Public Property Let FontStyle(nStyle As FontStyles)
Attribute FontStyle.VB_Description = "Various font attributes that can be changed directly."
    
        On Error GoTo FontStyle_Err

        ' Allows direct changes to font attributes

100     With UserControl.font
102         .bold = ((nStyle And lv_Bold) = lv_Bold)
104         .italic = ((nStyle And lv_Italic) = lv_Italic)
106         .Underline = ((nStyle And lv_Underline) = lv_Underline)

        End With

108     GetGDIMetrics "Font"
110     CalculateBoundingRects False
112     PropertyChanged "Font"
114     RedrawButton
    
        Exit Property

FontStyle_Err:
116     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.FontStyle", Erl)

118     Resume Next
    
End Property

Public Property Get FontStyle() As FontStyles
    
        On Error GoTo FontStyle_Err
    
        Dim nStyle As Integer

100     nStyle = nStyle Or Abs(UserControl.font.bold) * 2
102     nStyle = nStyle Or Abs(UserControl.font.italic) * 4
104     nStyle = nStyle Or Abs(UserControl.font.Underline) * 8
106     FontStyle = nStyle
    
        Exit Property

FontStyle_Err:
108     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.FontStyle", Erl)

110     Resume Next
    
End Property

Public Property Let ForeColor(nColor As OLE_COLOR)
Attribute ForeColor.VB_Description = "The color of the caption's font ."
Attribute ForeColor.VB_ProcData.VB_Invoke_PropertyPut = ";Appearance"
    
        On Error GoTo ForeColor_Err

        ' Sets the caption text color

100     If nColor = UserControl.ForeColor Then Exit Property
102     UserControl.ForeColor = nColor

104     If myProps.bLockHover = lv_LockTextandBackColor Or myProps.bLockHover = lv_LockTextColorOnly Then
106         Me.HoverForeColor = UserControl.ForeColor

        End If

108     bNoRefresh = False
110     RedrawButton
112     PropertyChanged "cFore"
    
        Exit Property

ForeColor_Err:
114     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ForeColor", Erl)

116     Resume Next
    
End Property

Public Property Get ForeColor() As OLE_COLOR
    
        On Error GoTo ForeColor_Err
    
100     ForeColor = UserControl.ForeColor
    
        Exit Property

ForeColor_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ForeColor", Erl)

104     Resume Next
    
End Property

Public Property Let BackColor(nColor As OLE_COLOR)
Attribute BackColor.VB_Description = "Button back color. See also ResetDefaultColors"
Attribute BackColor.VB_ProcData.VB_Invoke_PropertyPut = ";Appearance"
    
        On Error GoTo BackColor_Err

        ' Sets the backcolor of the button

100     curBackColor = nColor

102     If myProps.bLockHover = lv_LockBackColorOnly Or myProps.bLockHover = lv_LockTextandBackColor Then
104         If myProps.bGradient Then
106             Me.HoverBackColor = myProps.bGradientColor
            Else
108             Me.HoverBackColor = nColor

            End If

        End If

110     GetGDIMetrics "BackColor"
112     RedrawButton
114     PropertyChanged "cBack"
    
        Exit Property

BackColor_Err:
116     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.BackColor", Erl)

118     Resume Next
    
End Property

Public Property Get BackColor() As OLE_COLOR
    
        On Error GoTo BackColor_Err
    
100     BackColor = curBackColor
    
        Exit Property

BackColor_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.BackColor", Erl)

104     Resume Next
    
End Property

Public Property Let GradientColor(nColor As OLE_COLOR)
Attribute GradientColor.VB_Description = "Secondary color used for gradient shades. The BackColor property is the primary color."
    
        On Error GoTo GradientColor_Err

        ' Sets the gradient color. Gradients are used this way...
        ' Shade from BackColor to GradientColor
        ' GradientMode must be set

100     If (myProps.bLockHover = lv_LockTextandBackColor Or myProps.bLockHover = lv_LockBackColorOnly) And myProps.bGradient > lv_NoGradient Then
102         myProps.bBackHover = nColor
104         myProps.bBackHover = Me.HoverBackColor

        End If

106     myProps.bGradientColor = nColor
108     GetGDIMetrics "BackColor"

110     If myProps.bGradient Then RedrawButton
112     PropertyChanged "cGradient"
    
        Exit Property

GradientColor_Err:
114     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.GradientColor", Erl)

116     Resume Next
    
End Property

Public Property Get GradientColor() As OLE_COLOR
    
        On Error GoTo GradientColor_Err
    
100     GradientColor = myProps.bGradientColor
    
        Exit Property

GradientColor_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.GradientColor", Erl)

104     Resume Next
    
End Property

Public Property Let GradientMode(nOpt As GradientConstants)
Attribute GradientMode.VB_Description = "Various directions to draw the gradient shading."
    
        On Error GoTo GradientMode_Err

        ' Sets the direction of gradient shading

100     If nOpt < lv_NoGradient Or nOpt > lv_Bottom2Top Then Exit Property
102     myProps.bGradient = nOpt

104     If myProps.bLockHover = lv_LockBackColorOnly Or myProps.bLockHover = lv_LockTextandBackColor Then
106         If nOpt > lv_NoGradient Then
108             myProps.bBackHover = myProps.bGradientColor
            Else
110             myProps.bBackHover = curBackColor

            End If

112         myProps.bBackHover = Me.HoverBackColor
114         GetGDIMetrics "BackColor"

        End If

116     RedrawButton
118     PropertyChanged "Gradient"
    
        Exit Property

GradientMode_Err:
120     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.GradientMode", Erl)

122     Resume Next
    
End Property

Public Property Get GradientMode() As GradientConstants
    
        On Error GoTo GradientMode_Err
    
100     GradientMode = myProps.bGradient
    
        Exit Property

GradientMode_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.GradientMode", Erl)

104     Resume Next
    
End Property

Public Property Let ResetDefaultColors(nDefault As Boolean)
Attribute ResetDefaultColors.VB_Description = "Resets button's back color and text color to Window's standard. The hover properties are also reset."
Attribute ResetDefaultColors.VB_ProcData.VB_Invoke_PropertyPut = ";Appearance"
    
        On Error GoTo ResetDefaultColors_Err

        ' Resets the BackColor, ForeColor, GradientColor,
        ' HoverBackColor & HoverForeColor to defaults

100     If ambient.UserMode Or nDefault = False Then Exit Property
102     DelayDrawing True
104     curBackColor = vbButtonFace
106     Me.ForeColor = vbButtonText
108     Me.GradientColor = vbButtonFace
110     Me.GradientMode = lv_NoGradient
112     Me.HoverColorLocks = lv_LockTextandBackColor
114     myProps.bGradientColor = Me.GradientColor
116     GetGDIMetrics "BackColor"
118     DelayDrawing False
120     PropertyChanged "cGradient"
122     PropertyChanged "cBack"
    
        Exit Property

ResetDefaultColors_Err:
124     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ResetDefaultColors", Erl)

126     Resume Next
    
End Property

Public Property Get ResetDefaultColors() As Boolean
    
        On Error GoTo ResetDefaultColors_Err
    
100     ResetDefaultColors = False
    
        Exit Property

ResetDefaultColors_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ResetDefaultColors", Erl)

104     Resume Next
    
End Property

Public Property Let HoverColorLocks(nLock As HoverLockConstants)
Attribute HoverColorLocks.VB_Description = "Can ensure the hover colors match the caption and back colors. Click for more options."
Attribute HoverColorLocks.VB_ProcData.VB_Invoke_PropertyPut = ";Behavior"
    
        On Error GoTo HoverColorLocks_Err

        ' Has two purposes.
        ' 1. If the lock wasn't set but is now set, then setting it will
        ' force HoverForeColor=ForeColor & HoverBackColor=Backcolor
        ' If gradeints in use, then HoverBackColor=GradientColor
        ' 2. If the lock was already set, then changing BackColor
        ' will force HoverBackColor to match. If gradients are used then
        ' it will force HoverBackColor to match GradientColor
        ' It will also force HoverForeColor to match ForeColor.

        ' After the locks have been set, manually changing the
        ' HoverForeColor, HoverBackColor will adjust/remove the lock

100     myProps.bLockHover = nLock

102     If myProps.bLockHover = lv_LockTextandBackColor Or myProps.bLockHover = lv_LockBackColorOnly Then

104         If myProps.bGradient Then
106             myProps.bBackHover = myProps.bGradientColor
            Else
108             myProps.bBackHover = curBackColor

            End If

110         PropertyChanged "cBHover"

        End If

112     If myProps.bLockHover = lv_LockTextandBackColor Or myProps.bLockHover = lv_LockTextColorOnly Then
114         myProps.bForeHover = UserControl.ForeColor
116         PropertyChanged "cFHover"

        End If

118     myProps.bBackHover = Me.HoverBackColor
120     myProps.bForeHover = Me.HoverForeColor
122     GetGDIMetrics "BackColor"
124     PropertyChanged "LockHover"
    
        Exit Property

HoverColorLocks_Err:
126     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.HoverColorLocks", Erl)

128     Resume Next
    
End Property

Public Property Get HoverColorLocks() As HoverLockConstants
    
        On Error GoTo HoverColorLocks_Err
    
100     HoverColorLocks = myProps.bLockHover
    
        Exit Property

HoverColorLocks_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.HoverColorLocks", Erl)

104     Resume Next
    
End Property

Public Property Let HoverForeColor(nColor As OLE_COLOR)
Attribute HoverForeColor.VB_Description = "Color of button caption's text when mouse is hovering over it. Affects the HoverLockColors property."
Attribute HoverForeColor.VB_ProcData.VB_Invoke_PropertyPut = ";Appearance"
    
        On Error GoTo HoverForeColor_Err

        ' Changes the text color when mouse is over the button
        ' Changing this property will affect the type of HoverLock

100     If myProps.bForeHover = nColor Then Exit Property
102     myProps.bForeHover = nColor
104     PropertyChanged "cFHover"

106     If nColor <> UserControl.ForeColor Then
108         If myProps.bLockHover = lv_LockTextandBackColor Then
110             myProps.bLockHover = lv_LockBackColorOnly
            Else

112             If myProps.bLockHover = lv_LockTextColorOnly Then myProps.bLockHover = lv_NoLocks

            End If

        End If

114     myProps.bLockHover = Me.HoverColorLocks
116     PropertyChanged "cFHover"
    
        Exit Property

HoverForeColor_Err:
118     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.HoverForeColor", Erl)

120     Resume Next
    
End Property

Public Property Get HoverForeColor() As OLE_COLOR
    
        On Error GoTo HoverForeColor_Err
    
100     HoverForeColor = myProps.bForeHover
    
        Exit Property

HoverForeColor_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.HoverForeColor", Erl)

104     Resume Next
    
End Property

Public Property Let HoverBackColor(nColor As OLE_COLOR)
Attribute HoverBackColor.VB_Description = "Color of button background when mouse is hovering over it. Affects the HoverLockColors property."
Attribute HoverBackColor.VB_ProcData.VB_Invoke_PropertyPut = ";Appearance"
    
        On Error GoTo HoverBackColor_Err

        ' Changes the backcolor when mouse is over the button
        ' Changing this property will affect the type of HoverLock

100     If myProps.bBackHover = nColor Then Exit Property
102     myProps.bBackHover = nColor

104     If nColor <> curBackColor Then
106         If myProps.bLockHover = lv_LockTextandBackColor Then
108             myProps.bLockHover = lv_LockTextColorOnly
            Else

110             If myProps.bLockHover = lv_LockBackColorOnly Then myProps.bLockHover = lv_NoLocks

            End If

        End If

112     myProps.bLockHover = Me.HoverColorLocks
114     GetGDIMetrics "BackColor"
116     PropertyChanged "cBHover"
    
        Exit Property

HoverBackColor_Err:
118     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.HoverBackColor", Erl)

120     Resume Next
    
End Property

Public Property Get HoverBackColor() As OLE_COLOR
    
        On Error GoTo HoverBackColor_Err
    
100     HoverBackColor = myProps.bBackHover
    
        Exit Property

HoverBackColor_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.HoverBackColor", Erl)

104     Resume Next
    
End Property

Public Property Get hdc() As Long
    
        On Error GoTo hdc_Err

        ' Makes the control's hDC availabe at runtime

100     hdc = UserControl.hdc
    
        Exit Property

hdc_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.hdc", Erl)

104     Resume Next
    
End Property

Public Property Get hWnd() As Long
    
        On Error GoTo hWnd_Err

        ' Makes the control's hWnd available at runtime

100     hWnd = UserControl.hWnd
    
        Exit Property

hWnd_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.hWnd", Erl)

104     Resume Next
    
End Property

' //////////////////// GENERAL FUNCTIONS, PUBLIC \\\\\\\\\\\\\\\\\\\\\
Public Sub Refresh()
    
        On Error GoTo Refresh_Err

        ' Refreshes the button & can be called from any form/module
100     bNoRefresh = False
102     RedrawButton
    
        Exit Sub

Refresh_Err:
104     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.Refresh", Erl)

106     Resume Next
    
End Sub

Public Sub DelayDrawing(bDelay As Boolean)
    
        On Error GoTo DelayDrawing_Err

        ' Used to prevent redrawing button until all properties are set.
        ' Should you want to set multiple properties of the control during runtime
        ' call this function first with a TRUE parameter. Set your button
        ' attributes and then call it again with a FALSE property to update the
        ' button.   IMPORTANT: If called with a TRUE parameter you must
        ' also release it with a call and a FALSE parameter

        ' NOTE: this function will prevent flicker when several properties
        ' are being changed at once during run time. It is similar to
        ' the BeginPaint & EndPaint API functionality
100     bNoRefresh = bDelay

102     If bDelay = False Then Refresh
    
        Exit Sub

DelayDrawing_Err:
104     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DelayDrawing", Erl)

106     Resume Next
    
End Sub

Private Sub RedrawButton()
    
        On Error GoTo RedrawButton_Err

        ' ==================================================
        ' Main switchboard routine for redrawing a button
        ' ==================================================
100     If bNoRefresh = True Then Exit Sub

        Dim polyPts(0 To 15) As POINTAPI, polyColors(1 To 12) As Long

        Dim ActiveStatus     As Integer, ActiveClipRgn As Integer

102     Select Case myProps.bBackStyle

            Case 0
104             DrawButton_Win95 polyPts(), polyColors(), ActiveStatus, ActiveClipRgn

106         Case 1
108             DrawButton_Win31 polyPts(), polyColors(), ActiveStatus, ActiveClipRgn

110         Case 2
112             DrawButton_WinXP polyPts(), polyColors(), ActiveStatus, ActiveClipRgn

114         Case 3
116             DrawButton_Java polyPts(), polyColors(), ActiveStatus, ActiveClipRgn

118         Case 4
120             DrawButton_Flat polyPts(), polyColors(), ActiveStatus, ActiveClipRgn

122         Case 5
124             DrawButton_Hover polyPts(), polyColors(), ActiveStatus, ActiveClipRgn

126         Case 6
128             DrawButton_Netscape polyPts(), polyColors(), ActiveStatus, ActiveClipRgn

130         Case 7
132             DrawButton_Macintosh polyPts(), polyColors(), ActiveStatus, ActiveClipRgn

        End Select

        Dim FocusColor As Long

134     FocusColor = polyColors(12)
136     Erase polyPts()
138     Erase polyColors()

140     If ActiveClipRgn Then
142         GetSetOffDC False    ' copy the offscreen DC onto the control

            ' to help preventing unnecessary border drawing for round/custom buttons
            ' we returned the current clipping region & will draw the focus
            ' rectangles directly on the HDC for these type buttons only
144         If ActiveClipRgn > 1 Then

                Dim tRgn As Long

146             Select Case myProps.bShape

                    Case lv_Custom3DBorder, lv_CustomFlat

148                     If bTimerActive And ((myProps.bStatus And 6) <> 6) Then       ' hovering, no click
150                         If myProps.bBackStyle <> 2 Then FocusColor = adjHoverColor
152                         If myProps.bBackStyle = 2 Or FocusColor <> ConvertColor(curBackColor) Then
154                             tRgn = CreateRectRgn(0, 0, 0, 0)
156                             GetWindowRgn UserControl.hWnd, tRgn

                            End If

                        Else

158                         If ((myProps.bStatus And 1) = 1) Then       ' got the focus
160                             If myProps.bShape = lv_Custom3DBorder Then tRgn = ButtonDC.ClipRgn Else tRgn = ButtonDC.ClipBorder
162                             If myProps.bValue And myProps.bBackStyle <> 2 Then FocusColor = ShadeColor(adjBackColorDn, -&H20, False)

                            End If

                        End If

164                 Case lv_Round3D, lv_Round3DFixed, lv_RoundFlat

166                     If myProps.bBackStyle = 2 And ((myProps.bStatus And 6) <> 6) Then ' XP, no click
168                         tRgn = ButtonDC.ClipBorder
                        Else

170                         If myProps.bShape = lv_RoundFlat Then       ' flat round button
172                             tRgn = CreateRectRgn(0, 0, 0, 0)
174                             GetWindowRgn UserControl.hWnd, tRgn

                            End If

                        End If

                End Select

176             If tRgn Then

                    Dim hBrush As Long

178                 hBrush = CreateSolidBrush(FocusColor)
180                 FrameRgn UserControl.hdc, tRgn, hBrush, 1, 1

182                 If tRgn <> ButtonDC.ClipBorder And tRgn <> ButtonDC.ClipRgn Then DeleteObject tRgn
184                 DeleteObject hBrush

                End If

            End If

186         UserControl.Refresh

        End If
    
        Exit Sub

RedrawButton_Err:
188     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.RedrawButton", Erl)

190     Resume Next
    
End Sub

Private Function ToggleOptionButtons(nMode As Integer) As Boolean

        ' Function tracks option buttons for each container they are placed on
        ' It will 1) Toggle others to false when one is set to true
        '         2) Add or remove option buttons from a collection
        '         3) Query option buttons to see if one is set to true

        Dim i        As Integer, NrCtrls As Integer

        Dim myObjRef As Long, tgtObjRef As Long

100     NrCtrls = GetProp(CLng(Tag), "lv_OptCount")

        On Error GoTo OptionToggleError

102     If myProps.bValue And (NrCtrls > 0 Or nMode = 1) Then

            ' called when an option button is set to True; set others to false
            Dim optControl As lvButtons_H

104         myObjRef = ObjPtr(Me)

106         For i = 1 To NrCtrls
108             tgtObjRef = GetProp(CLng(Tag), "lv_Obj" & i)

110             If tgtObjRef <> myObjRef Then
112                 CopyMemory optControl, tgtObjRef, &H4
114                 optControl.Value = False
116                 CopyMemory optControl, 0&, &H4

                End If

            Next

        End If

118     Select Case nMode

            Case 1
                ' Add instance to window db
120             SetProp CLng(Tag), "lv_OptCount", NrCtrls + nMode
122             SetProp CLng(Tag), "lv_Obj" & NrCtrls + nMode, ObjPtr(Me)

124         Case -1

                ' Remove instance from window db
                Dim bOffset As Boolean

126             myObjRef = ObjPtr(Me)

128             For i = 1 To NrCtrls
130                 tgtObjRef = GetProp(CLng(Tag), "lv_Obj" & i)

132                 If tgtObjRef = myObjRef Then
134                     bOffset = -1
                    Else

136                     If bOffset Then SetProp CLng(Tag), "lv_Obj" & i, tgtObjRef

                    End If

                Next
138             RemoveProp CLng(Tag), "lv_Obj" & i - 1

140             If NrCtrls = 1 Then
142                 RemoveProp CLng(Tag), "lv_OptCount"
                Else
144                 SetProp CLng(Tag), "lv_OptCount", NrCtrls - 1

                End If

146         Case 2
                ' See if any option buttons have True values

148             For i = 1 To NrCtrls
150                 tgtObjRef = GetProp(CLng(Tag), "lv_Obj" & i)
152                 CopyMemory optControl, tgtObjRef, &H4

154                 If optControl.Value = True Then
156                     i = NrCtrls + 1
158                     ToggleOptionButtons = True

                    End If

160                 CopyMemory optControl, 0&, &H4
                Next

        End Select

        Exit Function

OptionToggleError:
162     Debug.Print "Err in OptionToggle: " & Err.Description

End Function

Friend Sub TimerUpdate(lvTimerID As Long)
    
        On Error GoTo TimerUpdate_Err

        ' pretty good way to determine when cursor moves outside of any shape region
        ' especially useful for my diagonal/round buttons since they are not your typical
        ' rectangular shape.

        Dim mousePt As POINTAPI, cRect As RECT

100     GetCursorPos mousePt

102     If WindowFromPoint(mousePt.X, mousePt.y) <> UserControl.hWnd Then
            ' when exits button area, kill the timer
104         KillTimer UserControl.hWnd, lvTimerID
106         myProps.bStatus = myProps.bStatus And Not 4
108         bTimerActive = False
110         bNoRefresh = False
112         RaiseEvent MouseOnButton(False)
114         bKeyDown = False
116         RedrawButton

        End If
    
        Exit Sub

TimerUpdate_Err:
118     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.TimerUpdate", Erl)

120     Resume Next
    
End Sub

Private Sub CalculateBoundingRects(bNormalizeImage As Boolean)
    
        On Error GoTo CalculateBoundingRects_Err

        ' Routine measures and places the rectangles to draw
        ' the caption and image on the control. The results
        ' are cached so this routine doesn't need to run
        ' every time the button is redrawn/painted

        Dim cRect     As RECT, tRect As RECT, iRect As RECT

        Dim imgOffset As RECT, bImgWidthAdj As Boolean, bImgHeightAdj As Boolean

        Dim rEdge     As Long, lEdge As Long, adjWidth As Long

        ' calculations needed for diagonal buttons
100     Select Case myProps.bShape

            Case lv_RightDiagonal
102             rEdge = myProps.bSegPts.y + ((ScaleWidth - myProps.bSegPts.y) \ 3)
104             adjWidth = rEdge

106         Case lv_LeftDiagonal
108             lEdge = myProps.bSegPts.X - (myProps.bSegPts.X \ 3) + 3
110             rEdge = ScaleWidth
112             adjWidth = ScaleWidth - lEdge

114         Case lv_FullDiagonal
116             lEdge = myProps.bSegPts.X - (myProps.bSegPts.X \ 3) + 3
118             rEdge = myProps.bSegPts.y + ((ScaleWidth - myProps.bSegPts.y) \ 3)
120             adjWidth = rEdge - lEdge

122         Case lv_Custom3DBorder, lv_CustomFlat
124             adjWidth = myProps.bSegPts.y - 3
126             rEdge = adjWidth
128             lEdge = 3

130         Case Else
132             adjWidth = myProps.bSegPts.y
134             rEdge = ScaleWidth

        End Select

136     If (myImage.SourceSize.X + myImage.SourceSize.y) > 0 Then

            ' image in use, calculations for image rectangle
138         If myImage.Size < 33 Then

140             Select Case myImage.Align

                    Case lv_LeftEdge, lv_LeftOfCaption
142                     imgOffset.Left = myImage.Size
144                     bImgWidthAdj = True

146                 Case lv_RightEdge, lv_RightOfCaption
148                     imgOffset.Right = myImage.Size
150                     bImgWidthAdj = True

152                 Case lv_TopCenter
154                     imgOffset.Top = myImage.Size
156                     bImgHeightAdj = True

158                 Case lv_BottomCenter
160                     imgOffset.Bottom = myImage.Size
162                     bImgHeightAdj = True

                End Select

            End If

        End If

164     If Len(myProps.bCaption) Then

            Dim sCaption As String  ' note: Replace$ not compatible with VB5

166         sCaption = Replace$(myProps.bCaption, "||", vbNewLine)
            ' calculate total available button width available for text
168         cRect.Right = adjWidth - 8 - (myImage.Size * Abs(CInt(bImgWidthAdj)))
170         cRect.Bottom = ScaleHeight - 8 - (myImage.Size * Abs(CInt(bImgHeightAdj = True And myImage.Align > lv_RightOfCaption)))
            ' calculate size of rectangle to hold that text, using multiline flag
172         DrawText ButtonDC.hdc, sCaption, Len(sCaption), cRect, DT_CALCRECT Or DT_WORDBREAK

174         If myProps.bCaptionStyle Then
176             cRect.Right = cRect.Right + 2
178             cRect.Bottom = cRect.Bottom + 2

            End If

        End If

        ' now calculate the position of the text rectangle
180     If Len(myProps.bCaption) Then
182         tRect = cRect

184         Select Case myProps.bCaptionAlign

                Case vbLeftJustify
186                 OffsetRect tRect, imgOffset.Left + lEdge + 4 + (Abs(CInt(imgOffset.Left > 0) * 4)), 0

188             Case vbRightJustify
190                 OffsetRect tRect, rEdge - imgOffset.Right - 4 - cRect.Right - (Abs(CInt(imgOffset.Right > 0) * 4)), 0

192             Case vbCenter

194                 If imgOffset.Left > 0 And myImage.Align = lv_LeftOfCaption Then
196                     OffsetRect tRect, (adjWidth - (imgOffset.Left + cRect.Right + 4)) \ 2 + lEdge + 4 + imgOffset.Left, 0
                    Else

198                     If imgOffset.Right > 0 And myImage.Align = lv_RightOfCaption Then
200                         OffsetRect tRect, (adjWidth - (imgOffset.Right + cRect.Right + 4)) \ 2 + lEdge, 0
                        Else
202                         OffsetRect tRect, ((adjWidth - (imgOffset.Left + imgOffset.Right)) - cRect.Right) \ 2 + lEdge + imgOffset.Left, 0

                        End If

                    End If

            End Select

        End If

204     If (myImage.SourceSize.X + myImage.SourceSize.y) > 0 Then

            ' finalize image rectangle position
206         Select Case myImage.Align

                Case lv_LeftEdge
208                 iRect.Left = lEdge + 4

210             Case lv_LeftOfCaption

212                 If Len(myProps.bCaption) Then
214                     iRect.Left = tRect.Left - 4 - imgOffset.Left
                    Else
216                     iRect.Left = lEdge + 4

                    End If

218             Case lv_RightOfCaption

220                 If Len(myProps.bCaption) Then
222                     iRect.Left = tRect.Right + 4
                    Else
224                     iRect.Left = rEdge - 4 - imgOffset.Right

                    End If

226             Case lv_RightEdge
228                 iRect.Left = rEdge - 4 - imgOffset.Right

230             Case lv_TopCenter
232                 iRect.Top = (ScaleHeight - (cRect.Bottom + imgOffset.Top)) \ 2
234                 OffsetRect tRect, 0, iRect.Top + 2 + imgOffset.Top

236             Case lv_BottomCenter
238                 iRect.Top = (ScaleHeight - (cRect.Bottom + imgOffset.Bottom)) \ 2 + cRect.Bottom + 4
240                 OffsetRect tRect, 0, iRect.Top - 2 - cRect.Bottom

            End Select

242         If myImage.Align < lv_TopCenter Then
244             OffsetRect tRect, 0, (ScaleHeight - cRect.Bottom) \ 2
246             iRect.Top = (ScaleHeight - myImage.Size) \ 2
            Else
248             iRect.Left = (adjWidth - myImage.Size) \ 2 + lEdge

            End If

250         iRect.Right = iRect.Left + myImage.Size
252         iRect.Bottom = iRect.Top + myImage.Size
        Else
254         OffsetRect tRect, 0, (ScaleHeight - cRect.Bottom) \ 2

        End If

        ' sanity checks
256     If tRect.Top < 4 Then tRect.Top = 4
258     If tRect.Left < 4 + lEdge Then tRect.Left = 4 + lEdge
260     If tRect.Right > rEdge - 4 Then tRect.Right = rEdge - 4
262     If tRect.Bottom > ScaleHeight - 5 Then tRect.Bottom = ScaleHeight - 5
264     myProps.bRect = tRect

266     Select Case myImage.Size

            Case Is < 33

268             If iRect.Top < 4 Then iRect.Top = 4
270             If iRect.Left < 4 + lEdge Then iRect.Left = 4 + lEdge
272             If iRect.Right > rEdge - 4 Then iRect.Right = rEdge - 4
274             If iRect.Bottom > ScaleHeight - 5 Then iRect.Bottom = ScaleHeight - 5

276         Case 40 ' stretch

278             If myProps.bShape = lv_RoundFlat Then
280                 SetRect iRect, 1, 1, ScaleWidth - 1, ScaleHeight - 1
                Else
282                 SetRect iRect, 3, 3, ScaleWidth - 3, ScaleHeight - 3

                End If

284             bNormalizeImage = True

286         Case Else   ' scale

288             If myProps.bShape > lv_RoundFlat Then
290                 SetRect iRect, 0, 0, ScaleWidth, ScaleHeight
                Else

292                 If (myImage.SourceSize.X + myImage.SourceSize.y) > 0 Then
294                     ScaleImage adjWidth - 12, ScaleHeight - 12, cRect.Right, cRect.Bottom
296                     iRect.Left = (adjWidth - cRect.Right) \ 2 + lEdge
298                     iRect.Top = (ScaleHeight - cRect.Bottom) \ 2
300                     iRect.Right = iRect.Left + cRect.Right
302                     iRect.Bottom = iRect.Top + cRect.Bottom
304                     bNormalizeImage = True

                    End If

                End If

        End Select

306     myImage.iRect = iRect

308     If bNormalizeImage Then NormalizeImage iRect.Right - iRect.Left, iRect.Bottom - iRect.Top, 0
    
        Exit Sub

CalculateBoundingRects_Err:
310     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.CalculateBoundingRects", Erl)

312     Resume Next
    
End Sub

Private Sub GetSetOffDC(bSet As Boolean)
    
        On Error GoTo GetSetOffDC_Err

        ' This sets up our off screen DC & pastes results onto our control.

100     If bSet = True Then
102         If ButtonDC.hdc = 0 Then
104             ButtonDC.hdc = CreateCompatibleDC(UserControl.hdc)
106             SetBkMode ButtonDC.hdc, 3&
                ' by pulling these objects now, we ensure no memory leaks &
                ' changing the objects as needed can be done in 1 line of code
                ' in the SetButtonColors routine
108             ButtonDC.OldBrush = SelectObject(ButtonDC.hdc, CreateSolidBrush(0&))
110             ButtonDC.OldPen = SelectObject(ButtonDC.hdc, CreatePen(0&, 1&, 0&))

            End If

112         GetGDIMetrics "Font"

114         If ButtonDC.OldBitmap = 0 Then

                Dim hBmp As Long

116             hBmp = CreateCompatibleBitmap(UserControl.hdc, ScaleWidth, ScaleHeight)
118             ButtonDC.OldBitmap = SelectObject(ButtonDC.hdc, hBmp)

            End If

        Else
120         BitBlt UserControl.hdc, 0, 0, ScaleWidth, ScaleHeight, ButtonDC.hdc, 0, 0, vbSrcCopy

        End If
    
        Exit Sub

GetSetOffDC_Err:
122     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.GetSetOffDC", Erl)

124     Resume Next
    
End Sub

Private Sub DrawRect(m_hDC As Long, _
                     ByVal X1 As Long, _
                     ByVal Y1 As Long, _
                     ByVal X2 As Long, _
                     ByVal Y2 As Long, _
                     tColor As Long, _
                     Optional pColor As Long = -1, _
                     Optional PenWidth As Long = 0, _
                     Optional PenStyle As Long = 0)
    
        On Error GoTo DrawRect_Err

        ' Simple routine to draw a rectangle

100     If pColor <> -1 Then SetButtonColors True, m_hDC, cObj_Pen, pColor, , PenWidth, , PenStyle
102     SetButtonColors True, m_hDC, cObj_Brush, tColor, (pColor = -1)
104     Call Rectangle(m_hDC, X1, Y1, X2, Y2)
    
        Exit Sub

DrawRect_Err:
106     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawRect", Erl)

108     Resume Next
    
End Sub

Private Sub SetButtonColors(bSet As Boolean, _
                            m_hDC As Long, _
                            TypeObject As ColorObjects, _
                            lColor As Long, _
                            Optional bSamePenColor As Boolean = True, _
                            Optional PenWidth As Long = 1, _
                            Optional bSwapPens As Boolean = False, _
                            Optional PenStyle As Long = 0)
    
        On Error GoTo SetButtonColors_Err

        ' This is the basic routine that sets a DC's pen, brush or font color

        ' here we store the most recent "sets" so we can reset when needed
        Dim tBrush As Long, tPen As Long

100     If bSet Then    ' changing a DC's setting

102         Select Case TypeObject

                Case cObj_Brush         ' brush is being changed
104                 DeleteObject SelectObject(ButtonDC.hdc, CreateSolidBrush(lColor))

106                 If bSamePenColor Then   ' if the pen color will be the same
108                     DeleteObject SelectObject(ButtonDC.hdc, CreatePen(PenStyle, PenWidth, lColor))

                    End If

110             Case cObj_Pen   ' pen is being changed (mostly for drawing lines)
112                 DeleteObject SelectObject(ButtonDC.hdc, CreatePen(PenStyle, PenWidth, lColor))

114             Case cObj_Text  ' text color is changing
116                 SetTextColor m_hDC, ConvertColor(lColor)

            End Select

        Else            ' resetting the DC back to the way it was
118         DeleteObject SelectObject(ButtonDC.hdc, ButtonDC.OldBrush)
120         DeleteObject SelectObject(ButtonDC.hdc, ButtonDC.OldPen)

        End If
    
        Exit Sub

SetButtonColors_Err:
122     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.SetButtonColors", Erl)

124     Resume Next
    
End Sub

Private Function ConvertColor(tColor As Long) As Long
    
        On Error GoTo ConvertColor_Err

        ' Converts VB color constants to real color values

100     If tColor < 0 Then
102         ConvertColor = GetSysColor(tColor And &HFF&)
        Else
104         ConvertColor = tColor

        End If
    
        Exit Function

ConvertColor_Err:
106     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ConvertColor", Erl)

108     Resume Next
    
End Function

Private Sub CreateButtonRegion()

        ' this function creates the regions for the specific type of button style

        Dim rgnA          As Long, rgn2Use As Long, i As Long

        Dim lRatio        As Single, lEdge As Long, rEdge As Long, Wd As Long

        Dim ptTRI(0 To 9) As POINTAPI

100     myProps.bSegPts.X = 0
102     myProps.bSegPts.y = ScaleWidth

104     SelectClipRgn ButtonDC.hdc, 0

106     If ButtonDC.ClipRgn Then
            ' this was set for round buttons
108         DeleteObject ButtonDC.ClipRgn
110         ButtonDC.ClipRgn = 0

        End If

112     If ButtonDC.ClipBorder Then
114         DeleteObject ButtonDC.ClipBorder
116         ButtonDC.ClipBorder = 0

        End If

118     Select Case myProps.bShape

            Case lv_Custom3DBorder, lv_CustomFlat

120             If myImage.SourceSize.X = 0 Or myImage.SourceSize.y = 0 Then Exit Sub

                Dim tRect As RECT, sRect As RECT, Ht As Long

                On Error GoTo ExitRegionCreator

                ' resize the button to fit the image
122             DelayDrawing True
124             ScaleImage ScaleWidth, ScaleHeight, Wd, Ht
126             UserControl.Size Wd * Screen.TwipsPerPixelX, Ht * Screen.TwipsPerPixelY
128             myProps.bSegPts.y = ScaleWidth
130             bNoRefresh = False
132             rgn2Use = CreateRectRgn(0, 0, ScaleWidth, ScaleHeight)
134             NormalizeImage ScaleWidth, ScaleHeight, rgn2Use ' see routine for notes
                ' now we need to align the regions to our button
136             GetRgnBox rgn2Use, sRect
138             GetRgnBox ButtonDC.ClipBorder, tRect
140             OffsetRgn ButtonDC.ClipBorder, -tRect.Left + sRect.Left + 1, -tRect.Top + sRect.Top + 1
142             GetRgnBox ButtonDC.ClipRgn, tRect
144             OffsetRgn ButtonDC.ClipRgn, -tRect.Left + sRect.Left + 2, -tRect.Top + sRect.Top + 2

                ' create the outer edge border which won't need to be redrawn every time
146             If myProps.bShape = lv_Custom3DBorder Then
148                 i = myProps.bGradient
150                 myProps.bGradient = lv_Top2Bottom
152                 DrawGradient vbWhite, vbGray
154                 myProps.bGradient = i
                Else
156                 i = CreateSolidBrush(ConvertColor(curBackColor))
158                 FrameRgn ButtonDC.hdc, rgn2Use, i, 1, 1
160                 DeleteObject i

                End If

162             SelectClipRgn ButtonDC.hdc, ButtonDC.ClipBorder

164         Case lv_Round3D, lv_Round3DFixed, lv_RoundFlat
166             rgn2Use = CreateEllipticRgn(0, 0, ScaleWidth, ScaleHeight)

168             If myProps.bBackStyle <> 5 Then
170                 If myProps.bShape < lv_RoundFlat Then
172                     i = myProps.bGradient
174                     myProps.bGradient = lv_Top2Bottom
176                     DrawGradient vbWhite, vbGray
178                     myProps.bGradient = i
                    Else
180                     i = CreateSolidBrush(0)
182                     FrameRgn ButtonDC.hdc, rgn2Use, i, 1, 1
184                     DeleteObject i

                    End If

186                 SelectClipRgn ButtonDC.hdc, ButtonDC.ClipBorder

                End If

188             ButtonDC.ClipBorder = CreateEllipticRgn(1, 1, ScaleWidth - 1, ScaleHeight - 1)
190             ButtonDC.ClipRgn = CreateEllipticRgn(2, 2, ScaleWidth - 2, ScaleHeight - 2)

192         Case lv_Rectangular
194             rgn2Use = CreateRectRgn(0, 0, ScaleWidth + 1, ScaleHeight + 1)

196             Select Case myProps.bBackStyle

                    Case 1 'Windows 16-bit
198                     GoSub LopOffCorners1
200                     GoSub LopOffCorners2

202                 Case 2, 7
204                     GoSub LopOffCorners3
206                     GoSub LopOffCorners4

208                 Case 3    'Java

210                     If UserControl.Enabled Then
212                         GoSub LopOffCorners1
214                         GoSub LopOffCorners2

                        End If

                End Select
  
216         Case Else ' diagonals
                ' here is my trick for ensuring a sharp edge on diagonal buttons.
                ' Basically a bastardized carpenters formula for right angles
                ' (i.e., 3+4=5 < the hypoteneus). Here I want a 60 degree angle,
                ' and not a 45 degree angle. The difference is sharp or choppy.
                ' Based off of the button height, I need to figure how much of
                ' the opposite end I need to cutoff for the diagonal edge
218             lRatio = (ScaleHeight + 1) / 4
220             Wd = ScaleWidth
222             lEdge = (4 * lRatio)

                ' here we ensure a width of at least 5 pixels wide
224             Do While Wd - lEdge < 5
226                 Wd = Wd + 5
                Loop

228             If Wd <> ScaleWidth Then
                    ' resize the control if necessary
230                 DelayDrawing True

232                 If (TypeOf Parent Is MDIForm) Then
234                     UserControl.Width = ScaleX(Wd, vbPixels, vbTwips)
                    Else
236                     UserControl.Width = ScaleX(Wd, vbPixels, Parent.ScaleMode)

                    End If

238                 myProps.bSegPts.y = ScaleWidth
240                 bNoRefresh = False

                End If

242             rEdge = ScaleWidth - lEdge
                ' initial dimensions of our rectangle
244             ptTRI(0).X = 0
246             ptTRI(0).y = 0
248             ptTRI(1).X = 0
250             ptTRI(1).y = ScaleHeight + 1
252             ptTRI(2).X = ScaleWidth + 1
254             ptTRI(2).y = ScaleHeight + 1
256             ptTRI(3).X = ScaleWidth + 1
258             ptTRI(3).y = 0

                ' now modify the left/right side as needed
260             If myProps.bShape = lv_FullDiagonal Or myProps.bShape = lv_LeftDiagonal Then
262                 ptTRI(1).X = lEdge  ' left portion
264                 myProps.bSegPts.X = lEdge

                End If

266             If myProps.bShape = lv_FullDiagonal Or myProps.bShape = lv_RightDiagonal Then
268                 ptTRI(3).X = rEdge + 1        ' bottom right
270                 myProps.bSegPts.y = rEdge

                End If

                ' for rounded corner buttons, we'll take of the corner pixels where appropriate when the
                ' diagonal button is not a fully-segmeneted type. Diagonal edge corners are always sharp,
                ' never rounded.
272             rgn2Use = CreatePolygonRgn(ptTRI(0), 4, 2)

274             Select Case myProps.bBackStyle

                    Case 1      ' Win3.x

276                     If myProps.bShape = lv_RightDiagonal Then GoSub LopOffCorners1
278                     If myProps.bShape = lv_LeftDiagonal Then GoSub LopOffCorners2

280                 Case 2, 7   ' WinXP, Mac

282                     If myProps.bShape = lv_RightDiagonal Then GoSub LopOffCorners3
284                     If myProps.bShape = lv_LeftDiagonal Then GoSub LopOffCorners4

286                 Case 3      ' Java

288                     If UserControl.Enabled Then
290                         If myProps.bShape = lv_RightDiagonal Then GoSub LopOffCorners1
292                         If myProps.bShape = lv_LeftDiagonal Then GoSub LopOffCorners2

                        End If

                End Select

        End Select

294     Erase ptTRI

296     If rgnA Then DeleteObject rgnA
298     SetWindowRgn UserControl.hWnd, rgn2Use, True

300     If myProps.bSegPts.y = 0 Then myProps.bSegPts.y = ScaleWidth
ExitRegionCreator:
        Exit Sub

302 LopOffCorners1:                                 ' left side top/bottom corners (Java/Win3.x)

304     If myProps.bBackStyle = 3 Then
306         rgnA = CreateRectRgn(0, ScaleHeight, 1, ScaleHeight - 1)
        Else
308         rgnA = CreateRectRgn(0, 0, 1, 1)

        End If

310     CombineRgn rgn2Use, rgn2Use, rgnA, RGN_DIFF
312     DeleteObject rgnA
314     rgnA = CreateRectRgn(0, ScaleHeight, 1, ScaleHeight - 1)
316     CombineRgn rgn2Use, rgn2Use, rgnA, RGN_DIFF
318     DeleteObject rgnA
320     Return
322 LopOffCorners2:                                 ' right side top/bottom corners (Java/Win3.x)

324     If myProps.bBackStyle = 3 Then
326         rgnA = CreateRectRgn(ScaleWidth, 0, ScaleWidth - 1, 1)
        Else
328         rgnA = CreateRectRgn(ScaleWidth, ScaleHeight, ScaleWidth - 1, ScaleHeight - 1)

        End If

330     CombineRgn rgn2Use, rgn2Use, rgnA, RGN_DIFF
332     DeleteObject rgnA
334     rgnA = CreateRectRgn(ScaleWidth, 0, ScaleWidth - 1, 1)
336     CombineRgn rgn2Use, rgn2Use, rgnA, RGN_DIFF
338     DeleteObject rgnA
340     Return
342 LopOffCorners3:                                 ' left side top/bottom corners (XP/Mac)
344     ptTRI(0).X = 0
346     ptTRI(0).y = 0
348     ptTRI(1).X = 2
350     ptTRI(1).y = 0
352     ptTRI(2).X = 0
354     ptTRI(2).y = 2
356     rgnA = CreatePolygonRgn(ptTRI(0), 3, 2)
358     CombineRgn rgn2Use, rgn2Use, rgnA, RGN_DIFF
360     DeleteObject rgnA
362     ptTRI(0).X = 0
364     ptTRI(0).y = ScaleHeight
366     ptTRI(1).X = 3
368     ptTRI(1).y = ScaleHeight
370     ptTRI(2).X = 0
372     ptTRI(2).y = ScaleHeight - 3
374     rgnA = CreatePolygonRgn(ptTRI(0), 3, 2)
376     CombineRgn rgn2Use, rgn2Use, rgnA, RGN_DIFF
378     DeleteObject rgnA
380     Return
382 LopOffCorners4:                                 ' right side top/bottom corners (XP/Mac)
384     ptTRI(0).X = ScaleWidth
386     ptTRI(0).y = 0
388     ptTRI(1).X = ScaleWidth - 2
390     ptTRI(1).y = 0
392     ptTRI(2).X = ScaleWidth
394     ptTRI(2).y = 2
396     rgnA = CreatePolygonRgn(ptTRI(0), 3, 2)
398     CombineRgn rgn2Use, rgn2Use, rgnA, RGN_DIFF
400     DeleteObject rgnA
402     ptTRI(0).X = ScaleWidth
404     ptTRI(0).y = ScaleHeight
406     ptTRI(1).X = ScaleWidth - 3
408     ptTRI(1).y = ScaleHeight
410     ptTRI(2).X = ScaleWidth
412     ptTRI(2).y = ScaleHeight - 3
414     rgnA = CreatePolygonRgn(ptTRI(0), 3, 2)
416     CombineRgn rgn2Use, rgn2Use, rgnA, RGN_DIFF
418     DeleteObject rgnA
420     Return

End Sub

Private Sub ScaleImage(SizeX As Long, SizeY As Long, ImgX As Long, ImgY As Long)
        ' helper function for resizing images to scale
    
        On Error GoTo ScaleImage_Err
    
        Dim Ratio(0 To 1) As Double

100     Ratio(0) = SizeX / myImage.SourceSize.X
102     Ratio(1) = SizeY / myImage.SourceSize.y

104     If Ratio(1) < Ratio(0) Then Ratio(0) = Ratio(1)
106     ImgX = myImage.SourceSize.X * Ratio(0)
108     ImgY = myImage.SourceSize.y * Ratio(0)
110     Erase Ratio
    
        Exit Sub

ScaleImage_Err:
112     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ScaleImage", Erl)

114     Resume Next
    
End Sub

Private Sub NormalizeImage(newSizeX As Long, newSizeY As Long, rtnRgn As Long)
    
        On Error GoTo NormalizeImage_Err

100     If myImage.image Is Nothing Then Exit Sub
102     If myImage.TransImage Then DeleteObject myImage.TransImage
104     If myImage.type Then Exit Sub
        ' pain in the tush.
        ' In order to make a bitmap transparent, we need to decide which color will be the transparent color
        ' Well, the API CopyImage is used to resize images to fit the buttons. The downside is that this
        ' API has a habit of changing pixel colors very slightly. Even a single RGB value changed by a
        ' value of one can prevent the transparency routines from making the image transparent.

        ' This routine cleans up an image to help ensure it can be made transparent.
        ' Note: This routine is called each time a button is resized
        ' So even though this routine can be time consuming, it is called normally during IDE or initial form load.

        ' Last but not least, the routine also builds the non-rectangular regions for
        ' custom button shapes & returns the regions back to the CreateButtonRegion routine

        Dim cTrans   As Long, lImage As Long

        Dim valGreen As Long, valRed As Long, valBlue As Long

        Dim tGreen   As Long, tRed As Long, tBlue As Long

        Dim X        As Long, y As Long, cPixel As Long

        Dim oldBMP   As Long, newDC As Long

        ' these are used only for creating custom button regions
        Dim rgnA     As Long, xySet As Long, bAdjRegion As Boolean, tRect As RECT

        ' can't use ButtonDC.hDC -- need to create another DC 'cause if a clipping
        ' region is active (shaped/circular buttons), selecting image into DC may fail
106     newDC = CreateCompatibleDC(UserControl.hdc)

        ' get the image into a DC so we can clean it up
108     If myImage.type Then    ' icons
110         myImage.TransImage = CreateCompatibleBitmap(UserControl.hdc, newSizeX, newSizeY)
112         oldBMP = SelectObject(newDC, myImage.TransImage)
114         DrawIconEx newDC, 0, 0, myImage.image.handle, newSizeX, newSizeY, 0&, 0&, &H3
        Else    ' bitmaps
116         myImage.TransImage = CopyImage(myImage.image.handle, myImage.type, newSizeX, newSizeY, ByVal 0&)
118         oldBMP = SelectObject(newDC, myImage.TransImage)

        End If

        ' determine the mask color (top left corner pixel)
120     cTrans = GetPixel(newDC, 0, 0)
        ' get the RGB values for that pixel
122     valRed = (cTrans \ (&H100 ^ 0) And &HFF)
124     valGreen = (cTrans \ (&H100 ^ 1) And &HFF)
126     valBlue = (cTrans \ (&H100 ^ 2) And &HFF)

128     If rtnRgn Then
130         ButtonDC.ClipBorder = CreateRectRgn(0, 0, ScaleWidth, ScaleHeight)
132         ButtonDC.ClipRgn = CreateRectRgn(0, 0, ScaleWidth, ScaleHeight)

        End If

        ' now loop thru each pixel & clean up any that were changed by the CopyImage API
134     For y = 0 To newSizeY
136         xySet = -1      ' custom regions only. flag indicating rectangle not started

138         For X = 0 To newSizeX
140             cPixel = GetPixel(newDC, X, y)                      ' current pixel
142             tRed = (cPixel \ (&H100 ^ 0) And &HFF)          ' RGB values for current pixel
144             tGreen = (cPixel \ (&H100 ^ 1) And &HFF)
146             tBlue = (cPixel \ (&H100 ^ 2) And &HFF)

                ' Test to see if the current pixel is real close to the transparent color used & change it if so
148             If tRed >= valRed - 3 And tRed <= valRed + 3 And tBlue >= valBlue - 3 And tBlue <= valBlue + 3 And tGreen >= valGreen - 3 And tGreen <= valGreen + 3 Then
150                 SetPixel newDC, X, y, cTrans

                    ' custom regions only...
                    ' if it is a transparent pixel, set the start of the rectangle if needed
152                 If xySet = -1 Then xySet = X
154                 If X = newSizeX Then bAdjRegion = True
                Else

156                 If xySet > -1 Then bAdjRegion = True

                End If

                ' custom regions only
158             If bAdjRegion And rtnRgn <> 0 Then
                    ' not a transparent pixel, so we need to close the rectangle and remove it from the regions
                    ' set up the rectangle to remove from the core region & remove it
160                 SetRect tRect, xySet, y, X, y + 1
162                 rgnA = CreateRectRgn(tRect.Left, tRect.Top, tRect.Right, tRect.Bottom)
164                 CombineRgn rtnRgn, rtnRgn, rgnA, RGN_DIFF
166                 DeleteObject rgnA
                    ' create a 1 pixel inner border region between outer edge & image
                    ' we do this by expanding the rectangle to be removed thereby creating a
                    ' smaller overall region
168                 InflateRect tRect, 1, 1
170                 rgnA = CreateRectRgn(tRect.Left, tRect.Top, tRect.Right, tRect.Bottom)
172                 CombineRgn ButtonDC.ClipBorder, ButtonDC.ClipBorder, rgnA, RGN_DIFF
174                 DeleteObject rgnA
                    ' used if shaped button has a border or used as check box/option button
                    ' create another 1 clipping region for the actual image/background
176                 InflateRect tRect, 1, 1
178                 rgnA = CreateRectRgn(tRect.Left, tRect.Top, tRect.Right, tRect.Bottom)
180                 CombineRgn ButtonDC.ClipRgn, ButtonDC.ClipRgn, rgnA, RGN_DIFF
182                 DeleteObject rgnA
184                 xySet = -1      ' reset flag to look for another rectangle to be removed
186                 bAdjRegion = False

                End If

            Next
        Next
        ' Pull the image out of the DC & use it for all other image routines
188     SelectObject newDC, oldBMP
190     DeleteDC newDC
192     myImage.TransSize.X = newSizeX
194     myImage.TransSize.y = newSizeY
    
        Exit Sub

NormalizeImage_Err:
196     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.NormalizeImage", Erl)

198     Resume Next
    
End Sub

Private Sub DrawTransparentBitmap(lHDCdest As Long, _
                                  destRect As RECT, _
                                  lBMPsource As Long, _
                                  bmpRect As RECT, _
                                  Optional lMaskColor As Long = -1, _
                                  Optional lNewBmpCx As Long, _
                                  Optional lNewBmpCy As Long)
    
        On Error GoTo DrawTransparentBitmap_Err
    
        Const DSna = &H220326 '0x00220326

        ' =====================================================================
        ' A pretty good transparent bitmap maker I use in several projects
        ' Modified here to remove stuff I wont use (i.e., Flipping/Rotating images)
        ' =====================================================================

        Dim lMask2Use      As Long 'COLORREF

        Dim lBmMask        As Long, lBmAndMem As Long, lBmColor As Long

        Dim lBmObjectOld   As Long, lBmMemOld As Long, lBmColorOld As Long

        Dim lHDCMem        As Long, lHDCscreen As Long, lHDCsrc As Long, lHDCMask As Long, lHDCcolor As Long

        Dim X              As Long, y As Long, srcX As Long, srcY As Long

        Dim lRatio(0 To 1) As Single

        Dim hPalOld        As Long, hPalMem As Long
    
100     lHDCscreen = GetDC(0&)
102     lHDCsrc = CreateCompatibleDC(lHDCscreen)     'Create a temporary HDC compatible to the Destination HDC
104     SelectObject lHDCsrc, lBMPsource             'Select the bitmap

106     srcX = myImage.TransSize.X ' lNewBmpCx                  'Get width of bitmap
108     srcY = myImage.TransSize.y ' lNewBmpCy                'Get height of bitmap
        
110     If bmpRect.Right = 0 Then bmpRect.Right = srcX Else srcX = bmpRect.Right - bmpRect.Left
112     If bmpRect.Bottom = 0 Then bmpRect.Bottom = srcY Else srcY = bmpRect.Bottom - bmpRect.Top
        
114     If (destRect.Right) = 0 Then X = lNewBmpCx Else X = (destRect.Right - destRect.Left)
116     If (destRect.Bottom) = 0 Then y = lNewBmpCy Else y = (destRect.Bottom - destRect.Top)
118     If lNewBmpCx > X Or lNewBmpCy > y Then
120         lRatio(0) = (X / lNewBmpCx)
122         lRatio(1) = (y / lNewBmpCy)

124         If lRatio(1) < lRatio(0) Then lRatio(0) = lRatio(1)
126         lNewBmpCx = lRatio(0) * lNewBmpCx
128         lNewBmpCy = lRatio(0) * lNewBmpCy
130         Erase lRatio

        End If
    
132     lMask2Use = ConvertColor(GetPixel(lHDCsrc, 0, 0))
    
        'Create some DCs & bitmaps
134     lHDCMask = CreateCompatibleDC(lHDCscreen)
136     lHDCMem = CreateCompatibleDC(lHDCscreen)
138     lHDCcolor = CreateCompatibleDC(lHDCscreen)
    
140     lBmColor = CreateCompatibleBitmap(lHDCscreen, srcX, srcY)
142     lBmAndMem = CreateCompatibleBitmap(lHDCscreen, X, y)
144     lBmMask = CreateBitmap(srcX, srcY, 1&, 1&, ByVal 0&)
    
146     lBmColorOld = SelectObject(lHDCcolor, lBmColor)
148     lBmMemOld = SelectObject(lHDCMem, lBmAndMem)
150     lBmObjectOld = SelectObject(lHDCMask, lBmMask)
    
152     ReleaseDC 0&, lHDCscreen
    
        ' ====================== Start working here ======================
    
154     SetMapMode lHDCMem, GetMapMode(lHDCdest)
156     hPalMem = SelectPalette(lHDCMem, 0, True)
158     RealizePalette lHDCMem
    
160     BitBlt lHDCMem, 0&, 0&, X, y, lHDCdest, destRect.Left, destRect.Top, vbSrcCopy
    
162     hPalOld = SelectPalette(lHDCcolor, 0, True)
164     RealizePalette lHDCcolor
166     SetBkColor lHDCcolor, GetBkColor(lHDCsrc)
168     SetTextColor lHDCcolor, GetTextColor(lHDCsrc)
    
170     BitBlt lHDCcolor, 0&, 0&, srcX, srcY, lHDCsrc, bmpRect.Left, bmpRect.Top, vbSrcCopy
    
172     SetBkColor lHDCcolor, lMask2Use
174     SetTextColor lHDCcolor, vbWhite
    
176     BitBlt lHDCMask, 0&, 0&, srcX, srcY, lHDCcolor, 0&, 0&, vbSrcCopy
    
178     SetTextColor lHDCcolor, vbBlack
180     SetBkColor lHDCcolor, vbWhite
182     BitBlt lHDCcolor, 0, 0, srcX, srcY, lHDCMask, 0, 0, DSna

184     StretchBlt lHDCMem, 0, 0, lNewBmpCx, lNewBmpCy, lHDCMask, 0&, 0&, srcX, srcY, vbSrcAnd
    
186     StretchBlt lHDCMem, 0&, 0&, lNewBmpCx, lNewBmpCy, lHDCcolor, 0, 0, srcX, srcY, vbSrcPaint
    
188     BitBlt lHDCdest, destRect.Left, destRect.Top, X, y, lHDCMem, 0&, 0&, vbSrcCopy
    
        'Delete memory bitmaps & DCs
190     DeleteObject SelectObject(lHDCcolor, lBmColorOld)
192     DeleteObject SelectObject(lHDCMask, lBmObjectOld)
194     DeleteObject SelectObject(lHDCMem, lBmMemOld)
196     DeleteDC lHDCMem
198     DeleteDC lHDCMask
200     DeleteDC lHDCcolor
202     DeleteDC lHDCsrc
    
        Exit Sub

DrawTransparentBitmap_Err:
204     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawTransparentBitmap", Erl)

206     Resume Next
    
End Sub

Private Sub DrawButtonIcon(iRect As RECT)
    
        On Error GoTo DrawButtonIcon_Err

        ' Routine will draw the button image

100     If (myImage.SourceSize.X + myImage.SourceSize.y) = 0 Then Exit Sub
102     If myImage.TransImage = 0 Then NormalizeImage iRect.Right - iRect.Left, iRect.Bottom - iRect.Top, 0

        Dim imgWidth As Long, imgHeight As Long

        Dim rcImage  As RECT, dRect As RECT

        Const MAGICROP = &HB8074A

104     If myProps.bShape > lv_RoundFlat Then
106         SetRect iRect, 0, 0, ScaleWidth, ScaleHeight

108         If ((myProps.bStatus And 6) = 6) Then InflateRect iRect, -1, -1

        End If
    
110     imgWidth = iRect.Right - iRect.Left
112     imgHeight = iRect.Bottom - iRect.Top
        ' destination rectangle for drawing on the DC
114     dRect = iRect

        Dim hMemDC As Long

116     If UserControl.Enabled Then
118         hMemDC = ButtonDC.hdc
        Else

            Dim hBitmap       As Long, hOldBitmap As Long

            Dim hOldBrush     As Long

            Dim hOldBackColor As Long, hbrShadow As Long, hbrHilite As Long
    
            ' Create a temporary DC and bitmap to hold the image
120         hMemDC = CreateCompatibleDC(ButtonDC.hdc)
122         hBitmap = CreateCompatibleBitmap(ButtonDC.hdc, imgWidth, imgHeight)
124         hOldBitmap = SelectObject(hMemDC, hBitmap)
126         PatBlt hMemDC, 0, 0, imgWidth, imgHeight, WHITENESS
128         OffsetRect dRect, -dRect.Left, -dRect.Top

        End If
    
130     If myImage.type = CI_ICON Then
            '        ' draw icon directly onto the temporary DC
            '        ' for icons, we can draw directly on the destination DC
132         DrawIconEx hMemDC, dRect.Left, dRect.Top, myImage.image.handle, imgWidth, imgHeight, 0, 0, &H3
        Else
            ' draw transparent bitmap onto the temporary DC
134         DrawTransparentBitmap hMemDC, dRect, myImage.TransImage, rcImage, , imgWidth, imgHeight

        End If
  
136     If UserControl.Enabled = False Then
138         hOldBackColor = SetBkColor(ButtonDC.hdc, vbWhite)
140         hbrShadow = CreateSolidBrush(vbGray)
142         hOldBrush = SelectObject(ButtonDC.hdc, hbrShadow)
144         BitBlt ButtonDC.hdc, iRect.Left, iRect.Top, imgWidth, imgHeight, hMemDC, 0, 0, MAGICROP
  
146         SetBkColor ButtonDC.hdc, hOldBackColor
148         SelectObject ButtonDC.hdc, hOldBrush
150         SelectObject hMemDC, hOldBitmap
152         DeleteObject hbrShadow
154         DeleteObject hBitmap
156         DeleteDC hMemDC

        End If
    
        Exit Sub

DrawButtonIcon_Err:
158     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButtonIcon", Erl)

160     Resume Next
    
End Sub

Private Function ShadeColor(lColor As Long, _
                            shadeOffset As Integer, _
                            lessBlue As Boolean, _
                            Optional bFocusRect As Boolean, _
                            Optional bInvert As Boolean) As Long
    
        On Error GoTo ShadeColor_Err

        ' Basically supply a value between -255 and +255. Positive numbers make
        ' the passed color lighter and negative numbers make the color darker

        Dim valRGB(0 To 2) As Integer, i As Integer

CalcNewColor:
100     valRGB(0) = (lColor And &HFF) + shadeOffset
102     valRGB(1) = ((lColor And &HFF00&) / 255&) + shadeOffset

104     If lessBlue Then
106         valRGB(2) = (lColor And &HFF0000) / &HFF00&
108         valRGB(2) = valRGB(2) + ((valRGB(2) * CLng(shadeOffset)) \ &HC0)
        Else
110         valRGB(2) = (lColor And &HFF0000) / &HFF00& + shadeOffset

        End If

112     For i = 0 To 2

114         If valRGB(i) > 255 Then valRGB(i) = 255
116         If valRGB(i) < 0 Then valRGB(i) = 0
118         If bInvert = True Then valRGB(i) = Abs(255 - valRGB(i))
        Next
120     ShadeColor = valRGB(0) + 256& * valRGB(1) + 65536 * valRGB(2)
122     Erase valRGB

124     If bFocusRect = True And (ShadeColor = vbBlack Or ShadeColor = vbWhite) Then
126         shadeOffset = -shadeOffset

128         If shadeOffset = 0 Then shadeOffset = 64
130         GoTo CalcNewColor

        End If
    
        Exit Function

ShadeColor_Err:
132     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.ShadeColor", Erl)

134     Resume Next
    
End Function

Private Sub GetGDIMetrics(sObject As String)
    
        On Error GoTo GetGDIMetrics_Err

        ' This routine caches information we don't want to keep gathering every time a button is redrawn.

100     Select Case sObject

            Case "Font"

                ' called when font is changed or control is initialized
                Dim newFont As LOGFONT

102             newFont.lfCharSet = 1
104             newFont.lfFaceName = UserControl.font.Name & Chr$(0)
106             newFont.lfHeight = (UserControl.font.Size * -20) / Screen.TwipsPerPixelY
108             newFont.lfWeight = UserControl.font.Weight
110             newFont.lfItalic = Abs(CInt(UserControl.font.italic))
112             newFont.lfStrikeOut = Abs(CInt(UserControl.font.Strikethrough))
114             newFont.lfUnderline = Abs(CInt(UserControl.font.Underline))

116             If ButtonDC.OldFont Then
118                 DeleteObject SelectObject(ButtonDC.hdc, CreateFontIndirect(newFont))
                Else
120                 ButtonDC.OldFont = SelectObject(ButtonDC.hdc, CreateFontIndirect(newFont))

                End If

122         Case "Picture"

                ' get key image information
                Dim bmpInfo As BITMAP, icoInfo As ICONINFO

124             If myImage.image Is Nothing Then
126                 If myImage.TransImage Then DeleteObject myImage.TransImage
128                 myImage.SourceSize.X = 0
130                 myImage.SourceSize.y = 0
                Else
132                 GetGDIObject myImage.image.handle, LenB(bmpInfo), bmpInfo

134                 If bmpInfo.bmBits = 0 Then
136                     GetIconInfo myImage.image.handle, icoInfo

138                     If icoInfo.hbmColor <> 0 Then
                            ' downside... API creates 2 bitmaps that we need to destroy since they aren't used in this
                            ' routine & are not destroyed automatically. To prevent memory leak, we destroy them here
140                         GetGDIObject icoInfo.hbmColor, LenB(bmpInfo), bmpInfo
142                         DeleteObject icoInfo.hbmColor

144                         If icoInfo.hbmMask <> 0 Then DeleteObject icoInfo.hbmMask
146                         myImage.type = CI_ICON        ' flag indicating image is an icon

                        End If

                    Else
148                     myImage.type = CI_BITMAP     ' flag indicating image is a bitmap

                    End If

150                 myImage.SourceSize.X = bmpInfo.bmWidth
152                 myImage.SourceSize.y = bmpInfo.bmHeight

                End If

154         Case "BackColor"
156             adjBackColorUp = ConvertColor(curBackColor)
158             adjBackColorDn = adjBackColorUp
160             adjHoverColor = ConvertColor(myProps.bBackHover)

162             If myProps.bBackStyle = 7 Then
164                 adjBackColorUp = ShadeColor(adjBackColorUp, &H1F, False)
166                 adjBackColorDn = ShadeColor(vbGray, -&H10, False)
168                 adjHoverColor = ShadeColor(adjHoverColor, &H1F, False)
170                 cCheckBox = ShadeColor(vbGray, &H10, True)
172             ElseIf myProps.bBackStyle = 2 Then
174                 adjBackColorUp = ShadeColor(adjBackColorUp, &H30, True)
176                 adjHoverColor = ShadeColor(adjHoverColor, &H30, True)
178                 adjBackColorDn = ShadeColor(adjBackColorUp, -&H20, True)
180                 cCheckBox = ShadeColor(vbWhite, -&H20, True)
                Else

182                 If myProps.bBackStyle = 3 Then
184                     adjBackColorDn = ShadeColor(vbGray, &HC, False)
186                     cCheckBox = ShadeColor(adjBackColorDn, &H1F, False)
                    Else
188                     cCheckBox = ShadeColor(vbWhite, -&H20, False)

                    End If

                End If

        End Select
    
        Exit Sub

GetGDIMetrics_Err:
190     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.GetGDIMetrics", Erl)

192     Resume Next
    
End Sub

Private Function MoveButton() As Boolean
    
        On Error GoTo MoveButton_Err

100     If myProps.bCustomClick = 0 Or myProps.bMode > lv_CommandButton Then Exit Function
        ' optional function that will move a custom-shaped button in any direction
        ' vs attempting a typical click.

        Dim mRect As RECT, mPT As POINTAPI

102     GetWindowRect UserControl.hWnd, mRect
104     mPT.X = mRect.Left
106     mPT.y = mRect.Top
108     ScreenToClient Val(Tag), mPT
110     SetRect mRect, mPT.X, mPT.y, (mRect.Right - mRect.Left), (mRect.Bottom - mRect.Top)

112     If ((myProps.bStatus And 6) = 6) And ((myProps.bStatus And 1024) <> 1024) Then

114         Select Case myProps.bCustomClick

                Case lv_cNorth
116                 OffsetRect mRect, 0, -1

118             Case lv_cNorthEast
120                 OffsetRect mRect, 1, -1

122             Case lv_cNorthWest
124                 OffsetRect mRect, -1, -1

126             Case lv_cSouthEast
128                 OffsetRect mRect, 1, 1

130             Case lv_cSouthWest
132                 OffsetRect mRect, -1, 1

134             Case lv_cSouth
136                 OffsetRect mRect, 0, 1

138             Case lv_cEast
140                 OffsetRect mRect, 1, 0

142             Case lv_cWest
144                 OffsetRect mRect, -1, 0

            End Select

146         MoveWindow UserControl.hWnd, mRect.Left, mRect.Top, mRect.Right, mRect.Bottom, ByVal 1&
148         myProps.bStatus = myProps.bStatus Or 1024
150         GetSetOffDC False    ' copy the offscreen DC onto the control
152         UserControl.Refresh
154         MoveButton = True
        Else

156         If ((myProps.bStatus And 1024) = 1024) And ((myProps.bStatus And 6) <> 6) Then

158             Select Case myProps.bCustomClick

                    Case lv_cNorth
160                     OffsetRect mRect, 0, 1

162                 Case lv_cNorthEast
164                     OffsetRect mRect, -1, 1

166                 Case lv_cNorthWest
168                     OffsetRect mRect, 1, 1

170                 Case lv_cSouthEast
172                     OffsetRect mRect, -1, -1

174                 Case lv_cSouthWest
176                     OffsetRect mRect, 1, -1

178                 Case lv_cSouth
180                     OffsetRect mRect, 0, -1

182                 Case lv_cEast
184                     OffsetRect mRect, -1, 0

186                 Case lv_cWest
188                     OffsetRect mRect, 1, 0

                End Select

190             MoveWindow UserControl.hWnd, mRect.Left, mRect.Top, mRect.Right, mRect.Bottom, ByVal 1&
192             myProps.bStatus = myProps.bStatus And Not 1024

            End If

        End If
    
        Exit Function

MoveButton_Err:
194     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.MoveButton", Erl)

196     Resume Next
    
End Function

Private Sub DrawButtonBackground(bColor As Long, _
                                 ActiveStatus As Integer, _
                                 ActiveRegion As Integer, _
                                 Optional bGradientColor As Long = -1, _
                                 Optional bHoverColor As Long = -1)
    
        On Error GoTo DrawButtonBackground_Err
                
        ' Fill the button with the appropriate backcolor

100     Call DrawCustomBorders(ActiveRegion)

102     If ActiveRegion = 0 Then Exit Sub

        Dim i           As Integer, bColor2Use As Long, rtnVal As Integer

        Dim focusOffset As Byte, isDown As Byte

104     focusOffset = Abs(((myProps.bStatus And 1) = 1))
106     isDown = Abs((myProps.bStatus And 6) = 6)

108     If isDown Then ActiveStatus = 2 Else ActiveStatus = focusOffset
                            
110     If bHoverColor < 0 Then bHoverColor = bColor
112     If bTimerActive And (((myProps.bMode = lv_CommandButton And isDown = 0) Or (myProps.bValue = False And myProps.bMode > lv_CommandButton))) Then
114         bColor2Use = bHoverColor
        Else
116         bColor2Use = bColor

        End If

118     If myProps.bGradient And myProps.bValue = False And myProps.bShape < lv_CustomFlat Then
120         If bTimerActive = True And ((myProps.bStatus And 6) = 6) = False And (myProps.bGradientColor <> myProps.bBackHover) Then
122             DrawRect ButtonDC.hdc, 0, 0, ScaleWidth, ScaleHeight, bHoverColor
            Else

124             If bGradientColor < 0 Then bGradientColor = bColor
126             DrawGradient bColor, bGradientColor

            End If

        Else

128         If myProps.bBackStyle = 2 And (UserControl.Enabled = True Or myProps.bMode > lv_CommandButton) Then

130             For i = 0 To ScaleHeight
132                 DrawRect ButtonDC.hdc, 0, i, ScaleWidth, i + 1, ShadeColor(bColor2Use, -(25 / ScaleHeight) * i, True)
                Next
            Else
134             DrawRect ButtonDC.hdc, 0, 0, ScaleWidth, ScaleHeight, bColor2Use

            End If

        End If
    
        Exit Sub

DrawButtonBackground_Err:
136     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButtonBackground", Erl)

138     Resume Next
    
End Sub

Private Sub DrawCustomBorders(ActiveRegion As Integer)
        ' This routine gets more complicated as each new type of button is added
        ' With custom shapes & round shapes, we have to use clipping regions since
        ' the window shape is not rectangular. Without clipping regions, we end up
        ' drawing over the button borders. This entire routine is just to determine
        ' which clipping region will be used & drawing the border (if any)
    
        On Error GoTo DrawCustomBorders_Err

        ' backstyle of 5 = Hover buttons. This type button also complicates things
        ' as it doesn't have a border until a mouse is over it & then loses its
        ' border when the mouse leaves

100     If MoveButton Then
102         ActiveRegion = 0
            Exit Sub

        End If

104     ActiveRegion = 1

106     If bTimerActive = True Or ((myProps.bStatus And 6) = 6) Or myProps.bValue = True Or myProps.bBackStyle <> 5 Then

            Dim tRegion As Long, tBrush As Long, i As Integer

108         If myProps.bShape < lv_RoundFlat Or myProps.bShape > lv_Round3D Then
                ' this little trick gives us a good edge to our round button
                ' Too simple really--draw over the entire button a gradient background
                ' then set a clipping region excluding the border size and draw the
                ' rest of the button. Text/images can't overlap the border this way
110             i = myProps.bGradient
                ' hover buttons have no border, so we need to create it on demand
112             SelectClipRgn ButtonDC.hdc, 0

114             If myProps.bBackStyle = 5 Then
116                 If myProps.bValue = True Or (myProps.bBackStyle = 5 And (myProps.bShape <> lv_CustomFlat And myProps.bShape <> lv_RoundFlat)) Then
118                     myProps.bGradient = lv_Top2Bottom
120                     DrawGradient vbWhite, vbGray
122                     SelectClipRgn ButtonDC.hdc, ButtonDC.ClipRgn
124                     ActiveRegion = 4

                    End If

                End If

126             If (((myProps.bStatus And 6) = 6) Or myProps.bValue = True) And (myProps.bShape <> lv_CustomFlat And myProps.bShape <> lv_RoundFlat) Then
128                 SelectClipRgn ButtonDC.hdc, ButtonDC.ClipBorder
130                 myProps.bGradient = lv_Top2Bottom
132                 DrawGradient vbGray, vbWhite
134                 SelectClipRgn ButtonDC.hdc, ButtonDC.ClipRgn
136                 ActiveRegion = 4
                Else

138                 If (myProps.bShape <> lv_CustomFlat And myProps.bShape <> lv_RoundFlat) Then
140                     SelectClipRgn ButtonDC.hdc, ButtonDC.ClipBorder
142                     ActiveRegion = 3
                    Else

144                     If (myProps.bShape = lv_RoundFlat And bTimerActive) Or myProps.bShape = lv_CustomFlat Then
146                         tRegion = CreateRectRgn(0, 0, 0, 0)
148                         GetWindowRgn UserControl.hWnd, tRegion

150                         If myProps.bShape = lv_RoundFlat Then
152                             tBrush = CreateSolidBrush(0)
                            Else
154                             tBrush = CreateSolidBrush(ConvertColor(curBackColor))

                            End If

156                         FrameRgn ButtonDC.hdc, tRegion, tBrush, 1, 1
158                         DeleteObject tBrush
160                         DeleteObject tRegion
162                         SelectClipRgn ButtonDC.hdc, ButtonDC.ClipBorder
164                         ActiveRegion = 3

                        End If

                    End If

                End If

166             myProps.bGradient = i
            Else

168             If myProps.bValue = False And (myProps.bShape = lv_RoundFlat Or myProps.bShape = lv_CustomFlat) Then
170                 tRegion = CreateRectRgn(0, 0, 0, 0)
172                 GetWindowRgn UserControl.hWnd, tRegion

174                 If myProps.bShape = lv_CustomFlat Then
176                     tBrush = CreateSolidBrush(ConvertColor(curBackColor))
                    Else
178                     tBrush = CreateSolidBrush(0)

                    End If

180                 FrameRgn ButtonDC.hdc, tRegion, tBrush, 1, 1
182                 DeleteObject tBrush
184                 DeleteObject tRegion
186                 SelectClipRgn ButtonDC.hdc, ButtonDC.ClipBorder
188                 ActiveRegion = 3

                End If

            End If

        Else

190         If myProps.bValue = False And myProps.bBackStyle = 5 And bTimerActive = False Then SelectClipRgn ButtonDC.hdc, 0

        End If
    
        Exit Sub

DrawCustomBorders_Err:
192     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawCustomBorders", Erl)

194     Resume Next
    
End Sub

Private Sub DrawButtonBorder(polyPts() As POINTAPI, _
                             polyColors() As Long, _
                             ActiveStatus As Integer, _
                             Optional OuterBorderStyle As Long = -1)
    
        On Error GoTo DrawButtonBorder_Err

        ' This routine draws the border depending on the button style

        Dim i            As Integer, j As Integer, xColorRef As Integer

        Dim lBorderStyle As Long, lastColor As Long

        Dim polyOffset   As POINTAPI

        ' need to run special calculations for diagonal buttons
100     If myProps.bShape > lv_Rectangular And myProps.bShape < lv_Round3D Then
102         polyOffset.X = Abs(CInt(myProps.bShape <> lv_RightDiagonal))
104         polyOffset.y = Abs(CInt(myProps.bShape <> lv_LeftDiagonal))

        End If

        ' calculate X,Y points for all three levels of borders
106     polyPts(0).X = 2 + myProps.bSegPts.X - polyOffset.X * 4
108     polyPts(0).y = ScaleHeight - 3
110     polyPts(1).X = 2 + polyOffset.X * 2
112     polyPts(1).y = 2
114     polyPts(2).X = myProps.bSegPts.y - 3 + polyOffset.y * 3
116     polyPts(2).y = 2
118     polyPts(3).X = ScaleWidth - 3 - polyOffset.y * 3
120     polyPts(3).y = ScaleHeight - 3
122     polyPts(4).X = 1 + myProps.bSegPts.X - polyOffset.X * 4
124     polyPts(4).y = ScaleHeight - 3

126     For i = 5 To 9
128         polyPts(i).X = polyPts(i - 5).X + Choose(i - 4, polyOffset.X - 1, -1 - polyOffset.X, 1 - polyOffset.y, 1 + polyOffset.y, -1, -1)
130         polyPts(i).y = polyPts(i - 5).y + Choose(i - 4, 1, -1, -1, 1, 1, 1)
        Next
132     polyPts(10).X = myProps.bSegPts.X - polyOffset.X
134     polyPts(10).y = ScaleHeight - 1 + polyOffset.X
136     polyPts(11).X = 0
138     polyPts(11).y = 0
140     polyPts(12).X = myProps.bSegPts.y - 1 + polyOffset.y
142     polyPts(12).y = 0
144     polyPts(13).X = ScaleWidth - 1
146     polyPts(13).y = ScaleHeight - 1 + polyOffset.y
148     polyPts(14).X = myProps.bSegPts.X - 1 - polyOffset.X * 2
150     polyPts(14).y = ScaleHeight - 1
152     lastColor = -1

154     For i = 0 To 13

156         Select Case i

                Case Is < 4
158                 xColorRef = i + 1

                Case Is > 8:
160                 xColorRef = i - 1   ' next line used for dashed borders

162                 If OuterBorderStyle > -1 Then lBorderStyle = OuterBorderStyle

164             Case Else
166                 xColorRef = i

            End Select

168         If (i <> 4 And i <> 9) Then

                ' if -1 is the color, we skip that level
170             If polyColors(xColorRef) > -1 Then

                    ' change the pen color if needed
172                 If lastColor <> polyColors(xColorRef) Then SetButtonColors True, ButtonDC.hdc, cObj_Pen, polyColors(xColorRef), , , , lBorderStyle
174                 Polyline ButtonDC.hdc, polyPts(i), 2
176                 lastColor = polyColors(xColorRef)

                End If

            End If

        Next

178     If polyOffset.y <> ScaleWidth Then
            ' tweak to ensure bottom, outer border draws correctly on diagonal buttons
180         polyPts(15).X = ScaleWidth - 1
182         polyPts(15).y = ScaleHeight - 1
184         Polyline ButtonDC.hdc, polyPts(14), 2

        End If
    
        Exit Sub

DrawButtonBorder_Err:
186     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButtonBorder", Erl)

188     Resume Next
    
End Sub

Private Sub DrawFocusRectangle(fColor As Long, _
                               bSolid As Boolean, _
                               bOnText As Boolean, _
                               polyPts() As POINTAPI)
    
        On Error GoTo DrawFocusRectangle_Err

        ' Draws focus rectangles for the button style & button mode

        Dim tRgn        As Long, hBrush As Long

        Dim focusOffset As Byte, bDownOffset As Byte

100     If ((myProps.bStatus And 1) <> 1) = True Or myProps.bShape > lv_RoundFlat Then Exit Sub

102     If myProps.bShape > lv_FullDiagonal Then
104         If myProps.bBackStyle = 2 Then Exit Sub
106         bOnText = True     ' round button

        End If

108     If myProps.bShape > lv_Rectangular And myProps.bShape < lv_Round3D Then

            ' diagonal buttons
            Dim polyOffset As POINTAPI

110         If myProps.bSegPts.X Then polyOffset.X = 1
112         If myProps.bSegPts.y < ScaleWidth Then polyOffset.y = 1
114         polyPts(0).X = 4 + myProps.bSegPts.X - polyOffset.X * 6
116         polyPts(0).y = ScaleHeight - 5
118         polyPts(1).X = 4 + polyOffset.X * 4
120         polyPts(1).y = 4
122         polyPts(2).X = myProps.bSegPts.y - 5 + polyOffset.y * 4
124         polyPts(2).y = 4
126         polyPts(3).X = ScaleWidth - 5 - polyOffset.y * 6
128         polyPts(3).y = ScaleHeight - 5
130         polyPts(4).X = 3 + myProps.bSegPts.X - polyOffset.X * 4
132         polyPts(4).y = ScaleHeight - 5
134         SetButtonColors True, ButtonDC.hdc, cObj_Pen, fColor
136         Polyline ButtonDC.hdc, polyPts(0), 5
        Else

            Dim fRect As RECT

138         If fColor < 0 Then fColor = 0
140         SetButtonColors True, ButtonDC.hdc, cObj_Pen, fColor

142         If bOnText = True Then
144             If Len(myProps.bCaption) Then
146                 fRect = myProps.bRect
                Else
148                 fRect = myImage.iRect

150                 If fRect.Bottom > ScaleHeight - 4 Then fRect.Bottom = ScaleHeight - 4
152                 If fRect.Right > ScaleWidth - 4 Then fRect.Right = ScaleWidth - 4

                End If

154             If myProps.bRect.Left > 4 + myProps.bSegPts.X And myProps.bRect.Right < myProps.bSegPts.y - 4 Then focusOffset = 2 Else focusOffset = 1
156             bDownOffset = Abs((((myProps.bStatus And 6) = 6) Or myProps.bValue = True) And myProps.bBackStyle <> 3)
158             OffsetRect fRect, -focusOffset + bDownOffset * Abs(myProps.bShape < lv_Round3D), -focusOffset + bDownOffset
160             fRect.Right = fRect.Right + focusOffset * 2 + bDownOffset * Abs(myProps.bShape < lv_Round3D)
162             fRect.Bottom = fRect.Bottom + focusOffset * 2 + bDownOffset

164             If bSolid Then   ' for now, only used on Java buttons & round buttons
166                 polyPts(0).X = fRect.Left
168                 polyPts(0).y = fRect.Top
170                 polyPts(1).X = fRect.Right - 1
172                 polyPts(1).y = fRect.Top
174                 polyPts(2).X = fRect.Right - 1
176                 polyPts(2).y = fRect.Bottom - 1
178                 polyPts(3).X = fRect.Left
180                 polyPts(3).y = fRect.Bottom - 1
182                 polyPts(4).X = fRect.Left
184                 polyPts(4).y = fRect.Top
186                 Polyline ButtonDC.hdc, polyPts(0), 5
                Else            ' for now, only used on Macintosh buttons
188                 DrawFocusRect ButtonDC.hdc, fRect

                End If

            Else
190             SetRect fRect, 0, 0, myProps.bSegPts.y - (myProps.bSegPts.X + 8), ScaleHeight - 8
192             OffsetRect fRect, 4 + myProps.bSegPts.X, 4

194             If bSolid Then ' used when option buttons/checkboxes have focus if Value=True
196                 polyPts(0).X = fRect.Left
198                 polyPts(0).y = fRect.Bottom
200                 polyPts(1).X = fRect.Left
202                 polyPts(1).y = fRect.Top
204                 polyPts(2).X = fRect.Right
206                 polyPts(2).y = fRect.Top
208                 polyPts(3).X = fRect.Right
210                 polyPts(3).y = fRect.Bottom
212                 polyPts(4).X = fRect.Left
214                 polyPts(4).y = fRect.Bottom
216                 SetButtonColors True, ButtonDC.hdc, cObj_Pen, fColor
218                 Polyline ButtonDC.hdc, polyPts(0), 5
                Else
220                 DrawFocusRect ButtonDC.hdc, fRect

                End If

            End If

        End If
    
        Exit Sub

DrawFocusRectangle_Err:
222     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawFocusRectangle", Erl)

224     Resume Next
    
End Sub

Private Sub DrawCaptionIcon(bColor As Long, _
                            Optional tColorDisabled As Long = -1, _
                            Optional bOffsetTextDown As Boolean = False, _
                            Optional bSingleDisableColor As Boolean = False)
    
        On Error GoTo DrawCaptionIcon_Err

        ' Routine draws the caption & calls the DrawButtonIcon routine

        Dim tRect  As RECT, iRect As RECT

        Dim lColor As Long

        ' set these rectangles & they may be adjusted a little later
100     tRect = myProps.bRect
102     iRect = myImage.iRect

        ' if the button is in a down position, we'll offset the image/text rects by 1
104     If (((myProps.bStatus And 6) = 6) Or bOffsetTextDown) And myProps.bBackStyle <> 3 Then
106         OffsetRect tRect, 1 + Int(myProps.bShape > lv_FullDiagonal), 1
108         OffsetRect iRect, 1 + Int(myProps.bShape > lv_FullDiagonal), 1

        End If

110     If (myProps.bValue = False Or myProps.bShape < lv_CustomFlat) Then DrawButtonIcon iRect
112     If Len(myProps.bCaption) = 0 Then Exit Sub
114     If myProps.bShape > lv_Round3D And myProps.bValue = False Then Exit Sub

        Dim sCaption As String  ' note Replace$ not compatible with VB5

116     sCaption = Replace$(myProps.bCaption, "||", vbNewLine)

        ' Setting text colors and offsets
118     If UserControl.Enabled = False Then
120         If tColorDisabled > -1 And myProps.bGradient = lv_NoGradient Then
122             lColor = tColorDisabled
            Else
124             lColor = vbWhite
126             OffsetRect tRect, 1, 1
128             bSingleDisableColor = False

            End If

        Else

            ' get the right forecolor to use
130         If bTimerActive = True And ((myProps.bStatus And 6) = 6) = False Then
132             lColor = ConvertColor(myProps.bForeHover)
            Else

134             If myProps.bGradient And myProps.bValue = False Then
136                 lColor = ConvertColor(UserControl.ForeColor)
                Else

138                 If myProps.bBackStyle = 7 Then
140                     lColor = tColorDisabled
                    Else
142                     lColor = ConvertColor(UserControl.ForeColor)

                    End If

                End If

            End If

144         If (myProps.bCaptionStyle And UserControl.Enabled = True) Then

                ' drawing raised/sunken caption styles
                Dim shadeOffset As Integer

146             If myProps.bCaptionStyle = lv_Raised Then shadeOffset = 40 Else shadeOffset = -40
148             SetButtonColors True, ButtonDC.hdc, cObj_Text, ShadeColor(bColor, shadeOffset, False)
150             OffsetRect tRect, -1, 0
152             DrawText ButtonDC.hdc, sCaption, Len(sCaption), tRect, DT_WORDBREAK Or Choose(myProps.bCaptionAlign + 1, DT_LEFT, DT_RIGHT, DT_CENTER)
154             SetButtonColors True, ButtonDC.hdc, cObj_Text, ShadeColor(bColor, -shadeOffset, False)
156             OffsetRect tRect, 2, 2
158             DrawText ButtonDC.hdc, sCaption, Len(sCaption), tRect, DT_WORDBREAK Or Choose(myProps.bCaptionAlign + 1, DT_LEFT, DT_RIGHT, DT_CENTER)
160             OffsetRect tRect, -1, -1

            End If

        End If

162     SetButtonColors True, ButtonDC.hdc, cObj_Text, lColor
164     DrawText ButtonDC.hdc, sCaption, Len(sCaption), tRect, DT_WORDBREAK Or Choose(myProps.bCaptionAlign + 1, DT_LEFT, DT_RIGHT, DT_CENTER)

166     If UserControl.Enabled = False And bSingleDisableColor = False Then
            ' finish drawing the disabled caption
168         SetButtonColors True, ButtonDC.hdc, cObj_Text, vbGray
170         OffsetRect tRect, -1, -1
172         DrawText ButtonDC.hdc, sCaption, Len(sCaption), tRect, DT_WORDBREAK Or Choose(myProps.bCaptionAlign + 1, DT_LEFT, DT_RIGHT, DT_CENTER)

        End If
    
        Exit Sub

DrawCaptionIcon_Err:
174     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawCaptionIcon", Erl)

176     Resume Next
    
End Sub

Private Sub DrawGradient(ByVal Color1 As Long, ByVal Color2 As Long)

        Dim mRect     As RECT

        Dim i         As Long, rctOffset As Integer

        Dim PixelStep As Long, rIndex As Long

        Dim Colors()  As Long

        ' The gist is to draw 1 pixel rectangles of various colors to create
        ' the gradient effect. If the size of the rectangle is greater than a
        ' quarter of the screen size, we'll step it up to 2 pixel rectangles
        ' to speed things up a bit

        On Error Resume Next

100     mRect.Right = ScaleWidth
102     mRect.Bottom = ScaleHeight
104     rctOffset = 1

106     If myProps.bGradient < 3 Then
108         If (Screen.Width \ Screen.TwipsPerPixelX) \ ScaleWidth < 4 Then
110             PixelStep = ScaleWidth \ 2
112             rctOffset = 2
            Else
114             PixelStep = ScaleWidth

            End If

        Else

116         If (Screen.Height \ Screen.TwipsPerPixelY) \ ScaleHeight < 4 Then
118             PixelStep = ScaleHeight \ 2
120             rctOffset = 2
            Else
122             PixelStep = ScaleHeight

            End If

        End If

124     ReDim Colors(0 To PixelStep - 1) As Long
126     LoadGradientColors Colors(), Color1, Color2

128     If myProps.bGradient > 2 Then mRect.Bottom = rctOffset Else mRect.Right = rctOffset

130     For i = 0 To PixelStep - 1

132         If myProps.bGradient Mod 2 Then rIndex = i Else rIndex = PixelStep - i - 1
134         DrawRect ButtonDC.hdc, mRect.Left, mRect.Top, mRect.Right, mRect.Bottom, Colors(rIndex)

136         If myProps.bGradient > 2 Then
138             OffsetRect mRect, 0, rctOffset
            Else
140             OffsetRect mRect, rctOffset, 0

            End If

        Next

End Sub

Private Sub LoadGradientColors(Colors() As Long, _
                               ByVal Color1 As Long, _
                               ByVal Color2 As Long)
    
        On Error GoTo LoadGradientColors_Err
    
        Dim i              As Integer, j As Integer

        Dim sBase(0 To 2)  As Single

        Dim xBase(0 To 2)  As Long

        Dim lRatio(0 To 2) As Single

        ' routine adds/removes colors between a range of two colors
        ' Used by the DrawGradient routine. A variation of the ShadeColor routine

100     sBase(0) = (Color1 And &HFF)
102     sBase(1) = (Color1 And &HFF00&) / 255&
104     sBase(2) = (Color1 And &HFF0000) / &HFF00&
106     xBase(0) = (Color2 And &HFF)
108     xBase(1) = (Color2 And &HFF00&) / 255&
110     xBase(2) = (Color2 And &HFF0000) / &HFF00&

112     For j = 0 To 2
114         lRatio(j) = (xBase(j) - sBase(j)) / UBound(Colors)
        Next
116     Colors(0) = Color1

118     For j = 1 To UBound(Colors)
120         For i = 0 To 2
122             sBase(i) = sBase(i) + lRatio(i)

124             If sBase(i) > 255 Then sBase(i) = 255
126             If sBase(i) < 0 Then sBase(i) = 0
            Next
128         Colors(j) = Int(sBase(0)) + 256& * Int(sBase(1)) + 65536 * Int(sBase(2))
        Next

130     Erase sBase
132     Erase xBase
134     Erase lRatio
    
        Exit Sub

LoadGradientColors_Err:
136     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.LoadGradientColors", Erl)

138     Resume Next
    
End Sub

' //////////////////// USER CONTROL EVENTS  \\\\\\\\\\\\\\\\\\\\\\\\

Private Sub UserControl_AmbientChanged(PropertyName As String)

        ' something on the parent container changed

        On Error GoTo AbortCheck

100     Select Case PropertyName

            Case "DisplayAsDefault" 'changing focus

102             If ambient.DisplayAsDefault = True And (myProps.bShowFocus = True Or Not ambient.UserMode) Then
104                 myProps.bStatus = myProps.bStatus Or 1
                Else
106                 myProps.bStatus = myProps.bStatus And Not 1

                End If

108             If myProps.bShape > lv_RoundFlat And Not ambient.UserMode Then bTimerActive = ((myProps.bStatus And 1) = 1)
110             RedrawButton

112             If myProps.bShape > lv_RoundFlat And Not ambient.UserMode Then bTimerActive = False

114         Case "BackColor"
116             cParentBC = ConvertColor(ambient.BackColor)

118             If myProps.bShape > lv_FullDiagonal Or myProps.bBackStyle = 5 Then RedrawButton

        End Select

AbortCheck:

End Sub

Private Sub UserControl_AccessKeyPress(KeyAscii As Integer)
    
        On Error GoTo UserControl_AccessKeyPress_Err

        ' This happens when hot key is pressed or button is default/cancel and
        ' Enter/Escape key is pressed. Basically, we need to fire a click event

100     If (KeyAscii = 13 Or KeyAscii = 27) And myProps.bMode > lv_CommandButton Then Exit Sub
102     If ((myProps.bStatus And 1) <> 1) And (KeyAscii <> 13 And KeyAscii <> 27) Then RedrawButton
        ' flag that needs to be set in order to fire a click event
104     mButton = vbLeftButton
106     Call UserControl_Click  ' now trigger a click event
    
        Exit Sub

UserControl_AccessKeyPress_Err:
108     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_AccessKeyPress", Erl)

110     Resume Next
    
End Sub

Private Sub UserControl_KeyPress(KeyAscii As Integer)
        ' not used by me, but we'll send the event
    
        On Error GoTo UserControl_KeyPress_Err
    
100     RaiseEvent KeyPress(KeyAscii)
    
        Exit Sub

UserControl_KeyPress_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_KeyPress", Erl)

104     Resume Next
    
End Sub

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
    
        On Error GoTo UserControl_KeyDown_Err

        ' forward arrow keys as next/previous controls

100     Select Case KeyCode

            Case vbKeyRight
102             KeyCode = 0             ' simulate a tab key
104             PostMessage CLng(Tag), WM_KEYDOWN, ByVal &H27, ByVal &H4D0001

106         Case vbKeyDown
108             KeyCode = 0
110             PostMessage CLng(Tag), WM_KEYDOWN, ByVal &H28, ByVal &H500001

112         Case vbKeyLeft
114             KeyCode = 0             ' simulate a shift+tab key
116             PostMessage CLng(Tag), WM_KEYDOWN, ByVal &H25, ByVal &H4B0001

118         Case vbKeyUp
120             KeyCode = 0
122             PostMessage CLng(Tag), WM_KEYDOWN, ByVal &H26, ByVal &H480001

124         Case vbKeySpace

                ' space key on a button is same as enter, but shows the button state changes
126             If ((myProps.bStatus And 2) <> 2) Then
128                 bKeyDown = True
                    ' we only want to do this once. Subsequent space keys will still fire
                    ' a KeyDown event, but won't keep changing button state
                    ' tell routines that mouse is over button & it is "down"
130                 myProps.bStatus = myProps.bStatus Or 4
132                 myProps.bStatus = myProps.bStatus Or 2
134                 RedrawButton

                    ' reset the mouse hover status if needed
136                 If Not bTimerActive Then myProps.bStatus = myProps.bStatus And Not 4

                End If

        End Select

138     If KeyCode Then RaiseEvent KeyDown(KeyCode, Shift)
    
        Exit Sub

UserControl_KeyDown_Err:
140     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_KeyDown", Erl)

142     Resume Next
    
End Sub

Private Sub UserControl_KeyUp(KeyCode As Integer, Shift As Integer)
    
        On Error GoTo UserControl_KeyUp_Err

        ' Key up events.

100     bKeyDown = False

102     Select Case KeyCode

            Case vbKeySpace

                ' if space bar released & button state is "down", we make button "normal"
104             If ((myProps.bStatus And 2) = 2) Then
106                 mButton = vbLeftButton
108                 myProps.bStatus = myProps.bStatus And Not 2

110                 If myProps.bMode > lv_CommandButton Then
112                     RaiseEvent KeyUp(KeyCode, Shift)
114                     KeyCode = 0
                    Else
116                     RedrawButton

                    End If

118                 Call UserControl_Click      ' simulate a click event

                End If

120         Case vbKeyRight, vbKeyDown, vbKeyLeft, vbKeyUp
122             KeyCode = 0

124             If myProps.bMode = lv_OptionButton And myProps.bValue = False Then
126                 mButton = vbLeftButton
128                 Call UserControl_Click

                End If

130             If KeyCode Then RaiseEvent KeyUp(KeyCode, Shift)

        End Select
    
        Exit Sub

UserControl_KeyUp_Err:
132     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_KeyUp", Erl)

134     Resume Next
    
End Sub

Private Sub UserControl_MouseDown(Button As Integer, _
                                  Shift As Integer, _
                                  X As Single, _
                                  y As Single)
    
        On Error GoTo UserControl_MouseDown_Err

        ' Only allow left clicks to fire a click event

        ' key variable... this tells our mouse routines & the click event
        ' whether or not the left button is doing the clicking
100     mButton = Button

102     If Button = vbLeftButton Then
104         bKeyDown = True
106         myProps.bStatus = myProps.bStatus Or 2      ' simulate a "down" state
108         bNoRefresh = False
110         RedrawButton
            ' we need this in case the user clicks & drags mouse off of the control
            ' Without it, we may never get the mouse up event
112         SetCapture UserControl.hWnd

        End If

114     RaiseEvent MouseDown(Button, Shift, X, y)
    
        Exit Sub

UserControl_MouseDown_Err:
116     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_MouseDown", Erl)

118     Resume Next
    
End Sub

Private Sub UserControl_MouseMove(Button As Integer, _
                                  Shift As Integer, _
                                  X As Single, _
                                  y As Single)

        ' Here we may fire 2 events: MouseMove & MouseOnButton

        On Error GoTo RaiseTheMouseEvent

        ' if we are already over the button, simply fire the MouseMove event
100     If bTimerActive Then GoTo RaiseTheMouseEvent
        ' if we are outside of the mouse we fire the MouseMove event only.
        ' Note. We don't use SetCapture/ReleaseCapture, except in one special
        ' case, because it affects the actual control (not my button control)
        ' that should rightfully have the focus. However, should the mouse
        ' be down on this button & the use drags mouse off of the button,
        ' we will continue to get mouse move events & will fire them accordingly;
        ' and this is the only appropriate exception for using SetCapture

        Dim mousePt As POINTAPI

102     GetCursorPos mousePt

104     If WindowFromPoint(mousePt.X, mousePt.y) <> UserControl.hWnd Then GoTo RaiseTheMouseEvent

        'If x < 0 Or y < 0 Or x > ScaleWidth Or y > ScaleHeight Then GoTo RaiseTheMouseEvent

        ' An improvement over most other button routines out there....
        ' A soft timer. No timer control needed. The trick is to get the timer
        ' to fire back to this instance of the button control. We do that by
        ' setting a reference to this instance in our Window properties. When
        ' the timer routine (see modLvTimer) gets an event, the hWnd is passed
        ' along & with that, the timer routine can retrieve the property we set.
        ' All this allows the timer routine to positively identify this instance.

106     myProps.bStatus = myProps.bStatus Or 4      ' set a mouse hover state
108     RaiseEvent MouseOnButton(True)              ' fire this event
        ' The MouseOnButton event allows users to change the properties of the
        ' button while the mouse is over it. For instance, you can supply a different
        ' image/font/etc & replace it when the mouse leaves the button area

110     SetProp UserControl.hWnd, "lv_ClassID", ObjPtr(Me)
        ' the next line is used with expandability in mind. May use multiple timers in future upgrade
112     SetProp UserControl.hWnd, "lv_TimerID", 237
114     SetTimer UserControl.hWnd, 237, 50, AddressOf lv_TimerCallBack
116     bTimerActive = True                         ' flag used for drawing
118     bNoRefresh = False                         ' ensure flag is reset

120     If Button = vbLeftButton Then bKeyDown = True
122     RedrawButton

RaiseTheMouseEvent:
124     RaiseEvent MouseMove(Button, Shift, X, y)

End Sub

Private Sub UserControl_MouseUp(Button As Integer, _
                                Shift As Integer, _
                                X As Single, _
                                y As Single)
    
        On Error GoTo UserControl_MouseUp_Err

        ' The only tweak here is to trigger a fake click event if user
        ' double clicked on this button

100     bKeyDown = False

102     If Button = vbLeftButton Then
104         ReleaseCapture
106         myProps.bStatus = myProps.bStatus And Not 2     ' "normal" state
108         bNoRefresh = False                              ' ensure flag is reset

110         If myProps.bMode = lv_CommandButton Then RedrawButton

        End If

112     RaiseEvent MouseUp(Button, Shift, X, y)            ' fire event
        ' key flag. Update
114     mButton = Button
    
        Exit Sub

UserControl_MouseUp_Err:
116     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_MouseUp", Erl)

118     Resume Next
    
End Sub

Private Sub UserControl_Click()
    
        On Error GoTo UserControl_Click_Err

        ' Again, only allow left mouse button to fire click events. Keyboard
        ' actions may set the mButton variable to ensure event is fired

100     If mButton = vbLeftButton Then
102         If myProps.bMode > lv_CommandButton Then
104             If myProps.bValue = True And myProps.bMode = lv_OptionButton Then Exit Sub
106             Me.Value = Not myProps.bValue

            End If

108         RaiseEvent Click

        End If
    
        Exit Sub

UserControl_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_Click", Erl)

112     Resume Next
    
End Sub

Private Sub UserControl_DblClick()
    
        On Error GoTo UserControl_DblClick_Err

        ' Typical Window buttons do not have a double click event. Each
        ' double click event on a typical button is registered as 2 clicks
        ' with 2 sets of MouseDown & MouseUp events. We simulate that too

        Dim mousePt As POINTAPI

        ' another plus... other button routines out there may not pass the
        ' true X,Y coordinates when firing a fake 2nd click event
100     GetCursorPos mousePt
102     ScreenToClient UserControl.hWnd, mousePt
104     RaiseEvent DoubleClick(CInt(mButton))   ' added benefit/information

106     If mButton = vbLeftButton Then
            ' double clicked with left mouse button fire a mouse down event
108         Call UserControl_MouseDown(vbLeftButton, 0, CSng(mousePt.X), CSng(mousePt.y))
            ' key variable. This flag indicates we will be sending a fake click event
110         mButton = -1
        Else
            ' double clicked with middle/right mouse button, send this event only
112         RaiseEvent MouseDown(vbLeftButton, 0, CSng(mousePt.X), CSng(mousePt.y))

        End If
    
        Exit Sub

UserControl_DblClick_Err:
114     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_DblClick", Erl)

116     Resume Next
    
End Sub

Private Sub UserControl_GotFocus()
    
        On Error GoTo UserControl_GotFocus_Err

        ' If no option button in the group is set to True, then the first one that
        ' gets the focus is set to True by default

100     If myProps.bMode = lv_OptionButton And myProps.bValue = False Then
102         If ToggleOptionButtons(2) = False Then
104             mButton = vbLeftButton
106             Call UserControl_Click

            End If

        End If
    
        Exit Sub

UserControl_GotFocus_Err:
108     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_GotFocus", Erl)

110     Resume Next
    
End Sub

Private Sub UserControl_OLECompleteDrag(Effect As Long)
        ' not used by me, but we'll send the event
    
        On Error GoTo UserControl_OLECompleteDrag_Err
    
100     RaiseEvent OLECompleteDrag(Effect)
    
        Exit Sub

UserControl_OLECompleteDrag_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_OLECompleteDrag", Erl)

104     Resume Next
    
End Sub

Private Sub UserControl_OLEDragDrop(data As DataObject, _
                                    Effect As Long, _
                                    Button As Integer, _
                                    Shift As Integer, _
                                    X As Single, _
                                    y As Single)
        ' not used by me, but we'll send the event
    
        On Error GoTo UserControl_OLEDragDrop_Err
    
100     RaiseEvent OLEDragDrop(data, Effect, Button, Shift, X, y)
    
        Exit Sub

UserControl_OLEDragDrop_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_OLEDragDrop", Erl)

104     Resume Next
    
End Sub

Private Sub UserControl_OLEDragOver(data As DataObject, _
                                    Effect As Long, _
                                    Button As Integer, _
                                    Shift As Integer, _
                                    X As Single, _
                                    y As Single, _
                                    State As Integer)
        ' not used by me, but we'll send the event
    
        On Error GoTo UserControl_OLEDragOver_Err
    
100     RaiseEvent OLEDragOver(data, Effect, Button, Shift, X, y, State)
    
        Exit Sub

UserControl_OLEDragOver_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_OLEDragOver", Erl)

104     Resume Next
    
End Sub

Private Sub UserControl_OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
        ' not used by me, but we'll send the event
    
        On Error GoTo UserControl_OLEGiveFeedback_Err
    
100     RaiseEvent OLEGiveFeedback(Effect, DefaultCursors)
    
        Exit Sub

UserControl_OLEGiveFeedback_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_OLEGiveFeedback", Erl)

104     Resume Next
    
End Sub

Private Sub UserControl_OLESetData(data As DataObject, DataFormat As Integer)
        ' not used by me, but we'll send the event
    
        On Error GoTo UserControl_OLESetData_Err
    
100     RaiseEvent OLESetData(data, DataFormat)
    
        Exit Sub

UserControl_OLESetData_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_OLESetData", Erl)

104     Resume Next
    
End Sub

Private Sub UserControl_OLEStartDrag(data As DataObject, AllowedEffects As Long)
        ' not used by me, but we'll send the event
    
        On Error GoTo UserControl_OLEStartDrag_Err
    
100     RaiseEvent OLEStartDrag(data, AllowedEffects)
    
        Exit Sub

UserControl_OLEStartDrag_Err:
102     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_OLEStartDrag", Erl)

104     Resume Next
    
End Sub

Private Sub UserControl_Paint()
    
        On Error GoTo UserControl_Paint_Err

        ' this routine typically called by Windows when another window covering
        ' this button is removed, or when the parent is moved/minimized/etc.

100     bNoRefresh = False
102     RedrawButton
    
        Exit Sub

UserControl_Paint_Err:
104     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_Paint", Erl)

106     Resume Next
    
End Sub

Private Sub UserControl_InitProperties()

        ' Initial properties for a new button

100     Tag = UserControl.ContainerHwnd

102     With myProps
104         .bCaption = ambient.DisplayName
106         .bCaptionAlign = vbCenter
108         .bShowFocus = True
110         .bForeHover = vbButtonText
112         .bBackHover = vbButtonFace

        End With

        On Error Resume Next

114     If Not (TypeOf Parent Is MDIForm) Then Set UserControl.font = Parent.font

        On Error GoTo 0

116     cParentBC = ConvertColor(ambient.BackColor)
118     curBackColor = vbButtonFace         ' this will be the button's initial backcolor
120     GetGDIMetrics "BackColor"
122     PropertyChanged "Caption"
124     PropertyChanged "CapAlign"
126     PropertyChanged "Focus"
128     PropertyChanged "cFHover"
130     PropertyChanged "cBHover"
132     PropertyChanged "Font"

End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)

        ' Write properties

100     Tag = UserControl.ContainerHwnd
102     cParentBC = ConvertColor(ambient.BackColor)
104     DelayDrawing True

106     With PropBag
108         myProps.bCaption = .ReadProperty("Caption", "")
110         myProps.bCaptionAlign = .ReadProperty("CapAlign", 2)
112         myProps.bBackStyle = .ReadProperty("BackStyle", 0)
114         myProps.bShape = .ReadProperty("Shape", 0)
116         myProps.bGradient = .ReadProperty("Gradient", 0)
118         myProps.bGradientColor = .ReadProperty("cGradient", vbButtonFace)
120         UserControl.ForeColor = .ReadProperty("cFore", vbButtonText)
122         Set UserControl.font = .ReadProperty("Font")
            '    If UserControl.FontName = "Webdings" Then Stop
124         myProps.bShowFocus = .ReadProperty("Focus", True)
126         myProps.bMode = .ReadProperty("Mode", 0)
128         myProps.bValue = .ReadProperty("Value", False)
130         myProps.bCustomClick = .ReadProperty("CustomClick", 0)
132         Set myImage.image = .ReadProperty("Image", Nothing)
134         myImage.Size = .ReadProperty("ImgSize", 16)
136         myImage.Align = .ReadProperty("ImgAlign", 0)
138         myProps.bForeHover = .ReadProperty("cFHover", vbButtonText)
140         UserControl.Enabled = .ReadProperty("Enabled", True)
142         curBackColor = .ReadProperty("cBack", Parent.BackColor)
144         myProps.bBackHover = .ReadProperty("cBHover", curBackColor)
146         myProps.bLockHover = .ReadProperty("LockHover", 0)
148         myProps.bCaptionStyle = .ReadProperty("CapStyle", 0)
150         Set Me.MouseIcon = .ReadProperty("mIcon", Nothing)
152         Me.MousePointer = .ReadProperty("mPointer", 0)

        End With

        On Error Resume Next

154     GetGDIMetrics "Picture"
156     GetGDIMetrics "BackColor"
158     Me.Caption = myProps.bCaption      ' sets the hot key if needed

160     If myProps.bMode = lv_OptionButton Then ToggleOptionButtons (1)
162     bNoRefresh = False
164     Call UserControl_Resize

End Sub

Private Sub UserControl_Show()
    
        On Error GoTo UserControl_Show_Err

        ' interesting, NT won't send the DisplayAsDefault (while in IDE) until after the button is shown
        ' Win98 fires this regardless. So fix is to put the test here also.
100     If ambient.UserMode = False Then
102         If ambient.DisplayAsDefault = True And myProps.bShowFocus = True Then
104             myProps.bStatus = myProps.bStatus Or 1
106             RedrawButton

            End If

        End If
    
        Exit Sub

UserControl_Show_Err:
108     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_Show", Erl)

110     Resume Next
    
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    
        On Error GoTo UserControl_WriteProperties_Err

        ' Store Properties

100     With PropBag
102         .WriteProperty "Caption", myProps.bCaption, ""
104         .WriteProperty "CapAlign", myProps.bCaptionAlign, 0
106         .WriteProperty "BackStyle", myProps.bBackStyle, 0
108         .WriteProperty "Shape", myProps.bShape, 0
110         .WriteProperty "Font", UserControl.font, Nothing
112         .WriteProperty "cFore", UserControl.ForeColor, vbButtonText
114         .WriteProperty "cFHover", myProps.bForeHover, vbButtonText
116         .WriteProperty "cBhover", myProps.bBackHover, curBackColor
118         .WriteProperty "Focus", myProps.bShowFocus, True
120         .WriteProperty "LockHover", myProps.bLockHover, 0
122         .WriteProperty "cGradient", myProps.bGradientColor, vbButtonFace
124         .WriteProperty "Gradient", myProps.bGradient, 0
126         .WriteProperty "CapStyle", myProps.bCaptionStyle, 0
128         .WriteProperty "Mode", myProps.bMode
130         .WriteProperty "Value", myProps.bValue
132         .WriteProperty "CustomClick", myProps.bCustomClick, 0
134         .WriteProperty "ImgAlign", myImage.Align, 0
136         .WriteProperty "Image", myImage.image, Nothing
138         .WriteProperty "ImgSize", myImage.Size, 16
140         .WriteProperty "Enabled", UserControl.Enabled, True
142         .WriteProperty "cBack", curBackColor
144         .WriteProperty "mPointer", UserControl.MousePointer, 0

146         If Not UserControl.MouseIcon Is Nothing Then
148             If UserControl.MouseIcon <> 0 Then .WriteProperty "mIcon", UserControl.MouseIcon, Nothing

            End If

        End With
    
        Exit Sub

UserControl_WriteProperties_Err:
150     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_WriteProperties", Erl)

152     Resume Next
    
End Sub

Private Sub UserControl_Resize()
    
    On Error GoTo UserControl_Resize_Err

    ' since we are using a separate DC for drawing, we need to resize the
    ' bitmap in that DC each time the control resizes

    If ButtonDC.hdc Then
        DeleteObject SelectObject(ButtonDC.hdc, ButtonDC.OldBitmap)
        ButtonDC.OldBitmap = 0  ' this will force a new bitmap for existing DC

    End If

    GetSetOffDC True

    If Not bNoRefresh Then
        CreateButtonRegion
        CalculateBoundingRects False
        RedrawButton

    End If
    
    Exit Sub

UserControl_Resize_Err:
    Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_Resize", Erl)

    Resume Next
    
End Sub

Private Sub UserControl_Terminate()
    ' Button is ending, let's clean up
    
    On Error GoTo UserControl_Terminate_Err

    ' should never happen that we have a timer left over; but just in case
    If bTimerActive Then KillTimer UserControl.hWnd, 1

    ' circular/custom buttons have clipping regions, kill them too
    If ButtonDC.ClipRgn Then DeleteObject ButtonDC.ClipRgn
    If ButtonDC.ClipBorder Then DeleteObject ButtonDC.ClipBorder
    If ButtonDC.hdc Then
        ' get rid of left over pen & brush
        SetButtonColors False, ButtonDC.hdc, cObj_Pen, 0
        ' get rid of logical font
        DeleteObject SelectObject(ButtonDC.hdc, ButtonDC.OldFont)
        ' destroy the separate Bitmap & select original back into DC
        DeleteObject SelectObject(ButtonDC.hdc, ButtonDC.OldBitmap)
        ' destroy the temporary DC
        DeleteDC ButtonDC.hdc

    End If

    ' kill image used for transparencies when selected button pic is a bitmap
    If myImage.TransImage Then DeleteObject myImage.TransImage
    
    Exit Sub

UserControl_Terminate_Err:
    Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.UserControl_Terminate", Erl)

    Resume Next
    
End Sub

Private Sub DrawButton_Win95(polyPts() As POINTAPI, _
                             polyColors() As Long, _
                             ActiveStatus As Integer, _
                             lastClipRgn As Integer)
        '==========================================================================
        ' If not used in your project, replace this entire routine from the
        ' Dim statements to the last line before the End Sub with
        ' a simple Exit Sub
        '==========================================================================
    
        On Error GoTo DrawButton_Win95_Err

        Dim midShade As Long, darkShade As Long, liteShade As Long, backShade As Long

        Dim lColor   As Long, fRect As RECT, i As Integer

100     If myProps.bMode = lv_CommandButton Or myProps.bValue = False Then
102         backShade = adjBackColorUp
        Else
104         backShade = cCheckBox

        End If

106     DrawButtonBackground backShade, ActiveStatus, lastClipRgn, ConvertColor(myProps.bGradientColor), adjHoverColor

108     If lastClipRgn = 0 Then Exit Sub

110     If myProps.bMode > lv_CommandButton And UserControl.Enabled = False Then
112         lColor = vbGray
        Else
114         lColor = -1

        End If

116     DrawCaptionIcon backShade, lColor, myProps.bValue = True, myProps.bMode > lv_CommandButton

118     If myProps.bShape < lv_Round3D Then

120         If (((myProps.bStatus And 6) = 6)) Then midShade = backShade Else midShade = RGB(233, 233, 233)
122         darkShade = vbGray
124         liteShade = vbWhite

126         If (bKeyDown = True And myProps.bMode > lv_CommandButton) Or myProps.bValue = True Then
128             ActiveStatus = 3
130             midShade = RGB(233, 233, 233)
132             lColor = vbBlack
            Else

134             If myProps.bShape > lv_Rectangular Then lColor = ShadeColor(backShade, -&H30, False, False)

            End If

            ' inner rectangle
136         polyColors(1) = Choose(ActiveStatus + 1, -1, midShade, -1, -1)
138         polyColors(2) = polyColors(1)
140         polyColors(3) = Choose(ActiveStatus + 1, -1, darkShade, -1, -1)
142         polyColors(4) = polyColors(3)
            ' middle rectangle
144         polyColors(5) = Choose(ActiveStatus + 1, midShade, liteShade, -1, -1)
146         polyColors(6) = polyColors(5)
148         polyColors(7) = Choose(ActiveStatus + 1, darkShade, vbBlack, darkShade, midShade)
150         polyColors(8) = polyColors(7)

            ' Outer Rectangle
152         If myProps.bValue = True Or (myProps.bMode > lv_CommandButton And bKeyDown = True) Then
154             polyColors(9) = vbBlack
156             polyColors(10) = vbBlack
158             polyColors(11) = vbWhite
160             polyColors(12) = vbWhite
            Else

162             If Abs((myProps.bStatus And 1) = 1) Then polyColors(9) = vbBlack Else polyColors(9) = liteShade
164             polyColors(10) = polyColors(9)
166             polyColors(11) = vbBlack
168             polyColors(12) = vbBlack

            End If

170         DrawButtonBorder polyPts(), polyColors(), ActiveStatus

        End If

172     If (myProps.bShape = lv_RoundFlat And (bTimerActive = True Or ((myProps.bStatus And 6) = 6))) Or myProps.bShape > lv_RoundFlat Then
174         polyColors(12) = 0
        Else
176         lastClipRgn = 1

        End If

178     DrawFocusRectangle lColor, myProps.bValue, False, polyPts()
    
        Exit Sub

DrawButton_Win95_Err:
180     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButton_Win95", Erl)

182     Resume Next
    
End Sub

Private Sub DrawButton_Win31(polyPts() As POINTAPI, _
                             polyColors() As Long, _
                             ActiveStatus As Integer, _
                             lastClipRgn As Integer)
        '==========================================================================
        ' If not used in your project, replace this entire routine from the
        ' Dim statements to the last line before the End Sub with
        ' a simple Exit Sub
        '==========================================================================
    
        On Error GoTo DrawButton_Win31_Err

        Dim backShade As Long, darkShade As Long, liteShade As Long

        Dim i         As Integer, lColor As Long

100     If myProps.bMode = lv_CommandButton Or myProps.bValue = False Then
102         backShade = adjBackColorUp
        Else
104         backShade = cCheckBox

        End If

106     DrawButtonBackground backShade, ActiveStatus, lastClipRgn, ConvertColor(myProps.bGradientColor), adjHoverColor

108     If lastClipRgn = 0 Then Exit Sub

110     If myProps.bMode > lv_CommandButton And UserControl.Enabled = False Then
112         lColor = vbGray
        Else
114         lColor = -1

        End If

116     DrawCaptionIcon backShade, lColor, myProps.bValue = True, myProps.bMode > lv_CommandButton

118     If myProps.bShape < lv_Round3D Then

120         darkShade = vbGray
122         liteShade = vbWhite

124         If (bKeyDown = True And myProps.bMode > lv_CommandButton) Or myProps.bValue = True Then
126             ActiveStatus = 2
128             lColor = vbBlack
            Else

130             If myProps.bShape > lv_Rectangular Then lColor = ShadeColor(backShade, -&H30, False, False)
132             If ActiveStatus < 2 Then ActiveStatus = 1
134             If myProps.bShape > lv_Rectangular Then lColor = ShadeColor(backShade, -&H30, False, False)

            End If

136         If ActiveStatus = 2 Then
138             polyColors(1) = darkShade
140             polyColors(3) = liteShade
            Else
142             polyColors(1) = liteShade
144             polyColors(3) = darkShade

            End If

146         polyColors(2) = polyColors(1)
148         polyColors(4) = polyColors(3)

150         For i = 5 To 6
152             polyColors(i) = polyColors(1)
154             polyColors(i + 2) = polyColors(3)
            Next

156         For i = 9 To 12
158             polyColors(i) = vbBlack
            Next
    
160         DrawButtonBorder polyPts(), polyColors(), ActiveStatus

        End If

162     If (myProps.bShape = lv_RoundFlat And (bTimerActive = True Or ((myProps.bStatus And 6) = 6))) Or myProps.bShape > lv_RoundFlat Then
164         polyColors(12) = 0
        Else
166         lastClipRgn = 1

        End If

168     DrawFocusRectangle lColor, myProps.bValue, False, polyPts()
    
        Exit Sub

DrawButton_Win31_Err:
170     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButton_Win31", Erl)

172     Resume Next
    
End Sub

Private Sub DrawButton_WinXP(polyPts() As POINTAPI, _
                             polyColors() As Long, _
                             ActiveStatus As Integer, _
                             lastClipRgn As Integer)
        '==========================================================================
        ' If not used in your project, replace this entire routine from the
        ' Dim statements to the last line before the End Sub with
        ' a simple Exit Sub
        '==========================================================================
    
        On Error GoTo DrawButton_WinXP_Err

        Dim backShade As Long, darkShade As Long, liteShade As Long, midShade As Long

        Dim i         As Integer, lColor As Long

        Dim cDisabled As Long, lGradientColor As Long

100     If myProps.bMode > lv_CommandButton Then
102         If myProps.bValue Then
104             lColor = cCheckBox
            Else
106             lColor = adjBackColorUp

            End If

108         backShade = lColor
        Else

110         lColor = adjBackColorUp

112         If ((myProps.bStatus And 6) = 6) And myProps.bGradient = lv_NoGradient Then
114             backShade = adjBackColorDn
            Else

116             If UserControl.Enabled = False Then
118                 backShade = ShadeColor(lColor, -&H18, True)
                Else
120                 backShade = lColor

                End If

            End If

        End If

122     If Not UserControl.Enabled Then cDisabled = ShadeColor(backShade, -&H68, True)
124     If myProps.bShape < lv_CustomFlat Then
126         If myProps.bGradient Then
128             lGradientColor = ShadeColor(ConvertColor(myProps.bGradientColor), &H30, True)
            Else
130             lGradientColor = backShade

            End If

        End If

132     DrawButtonBackground backShade, ActiveStatus, lastClipRgn, lGradientColor, adjHoverColor

134     If lastClipRgn = 0 Then Exit Sub
    
136     DrawCaptionIcon backShade, cDisabled, myProps.bValue = True, True
    
138     If myProps.bShape > lv_FullDiagonal Then 'And myProps.bShape < lv_CustomFlat Then

140         If ((myProps.bStatus And 1) = 1) And bTimerActive = False Then
142             polyColors(12) = &HEF826B
            Else

144             If bTimerActive = True Then polyColors(12) = &H96E7& Else lastClipRgn = 1

            End If

146     ElseIf myProps.bShape < lv_RoundFlat Then

148         If UserControl.Enabled Then
150             If (bKeyDown = True And myProps.bMode > lv_CommandButton) Or myProps.bValue = True Then
152                 If ((myProps.bStatus And 1) = 1) Then ActiveStatus = 1 Else ActiveStatus = 2

                End If

154             If ((myProps.bStatus And 4) = 4) And ((myProps.bStatus And 2) <> 2) Then
156                 ActiveStatus = 3
                Else

158                 If ActiveStatus = 1 And myProps.bShowFocus = False Then ActiveStatus = 0

                End If

160             liteShade = lColor
                ' inner Rectangle
162             polyColors(1) = Choose(ActiveStatus + 1, ShadeColor(lColor, -&HA, True), &HF0D1B5, ShadeColor(liteShade, -&H16, True), &H6BCBFF)
164             polyColors(2) = Choose(ActiveStatus + 1, ShadeColor(lColor, &HA, True), &HF7D7BD, ShadeColor(liteShade, -&H18, True), &H8CDBFF)
166             polyColors(3) = Choose(ActiveStatus + 1, ShadeColor(lColor, -&H18, True), &HF0D1B5, lColor, &H6BCBFF)
168             polyColors(4) = Choose(ActiveStatus + 1, ShadeColor(lColor, -&H20, True), &HE7AE8C, ShadeColor(liteShade, &HA, True), &H31B2FF)
                ' middle Rectangle
170             polyColors(5) = Choose(ActiveStatus + 1, ShadeColor(lColor, -&H5, True), &HE7AE8C, ShadeColor(liteShade, -&H20, True), &H31B2FF)
172             polyColors(6) = Choose(ActiveStatus + 1, ShadeColor(lColor, &H10, True), &HFFDFBF, ShadeColor(liteShade, -&H20, True), &HA6E9FF)
174             polyColors(7) = Choose(ActiveStatus + 1, ShadeColor(lColor, -&H24, True), &HE7AE8C, ShadeColor(liteShade, &H5, True), &H31B2FF)
176             polyColors(8) = Choose(ActiveStatus + 1, ShadeColor(lColor, -&H30, True), &HEF826B, ShadeColor(liteShade, &H10, True), &H96E7&)
178             lColor = &H733C00
            Else

180             For i = 1 To 8
182                 polyColors(i) = -1
                Next
184             lColor = ShadeColor(lColor, -&H54, True)

            End If

186         For i = 9 To 12
188             polyColors(i) = lColor
            Next
    
190         DrawButtonBorder polyPts(), polyColors(), ActiveStatus
    
192         If myProps.bSegPts.X = 0 Then
194             SetPixel ButtonDC.hdc, 1, ScaleHeight - 2, lColor
196             SetPixel ButtonDC.hdc, 1, 1, lColor

            End If

198         If myProps.bSegPts.y = ScaleWidth Then
200             SetPixel ButtonDC.hdc, ScaleWidth - 2, ScaleHeight - 2, lColor
202             SetPixel ButtonDC.hdc, ScaleWidth - 2, 1, lColor

            End If

        End If
    
        Exit Sub

DrawButton_WinXP_Err:
204     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButton_WinXP", Erl)

206     Resume Next
    
End Sub

Private Sub DrawButton_Macintosh(polyPts() As POINTAPI, _
                                 polyColors() As Long, _
                                 ActiveStatus As Integer, _
                                 lastClipRgn As Integer)
        '==========================================================================
        ' If not used in your project, replace this entire routine from the
        ' Dim statements to the last line before the End Sub with
        ' a simple Exit Sub
        '==========================================================================
    
        On Error GoTo DrawButton_Macintosh_Err

        Dim backShade      As Long, darkShade As Long, liteShade As Long, midShade As Long

        Dim lGradientColor As Long, lFocusColor As Long

        Dim i              As Integer, lColor As Long

100     backShade = adjBackColorUp

102     If myProps.bMode = lv_CommandButton Then
104         If ((myProps.bStatus And 6) = 6) Then backShade = adjBackColorDn
106         If myProps.bShape > lv_Rectangular Then lFocusColor = ShadeColor(backShade, -&H40, False)
        Else

108         If myProps.bValue Then
110             backShade = cCheckBox
112             lFocusColor = ShadeColor(vbGray, -&H20, False)

            End If

        End If

114     If myProps.bGradient And myProps.bValue = False Then
116         lGradientColor = ShadeColor(ConvertColor(myProps.bGradientColor), &H1F, False)

118         If ((myProps.bStatus And 6) = 6) Then backShade = adjBackColorUp
        Else
120         lGradientColor = backShade

        End If

122     DrawButtonBackground backShade, ActiveStatus, lastClipRgn, lGradientColor, adjHoverColor

124     If lastClipRgn = 0 Then Exit Sub

126     If ((myProps.bStatus And 6) = 6 And myProps.bMode = lv_CommandButton) Or myProps.bValue = True Then

128         If myProps.bValue = True And UserControl.Enabled = False Then
130             lColor = ShadeColor(backShade, -&H20, True)
            Else
132             lColor = adjBackColorUp

            End If

        Else

134         If (myProps.bValue = False And myProps.bMode > lv_CommandButton) And UserControl.Enabled = False Then
136             lColor = vbGray
            Else

138             If UserControl.Enabled Then lColor = ConvertColor(UserControl.ForeColor) Else lColor = -1

            End If

        End If

140     If UserControl.ForeColor = myProps.bForeHover Or myProps.bValue = True Then
142         lFocusColor = myProps.bForeHover
144         myProps.bForeHover = lColor
        Else
146         lFocusColor = -1

        End If

148     DrawCaptionIcon backShade, lColor, myProps.bValue = True, myProps.bMode > lv_CommandButton

150     If lFocusColor <> -1 Then myProps.bForeHover = lFocusColor

152     If myProps.bShape < lv_Round3D Then
    
154         If (bKeyDown = True And myProps.bMode > lv_CommandButton) Or myProps.bValue = True Then
156             If myProps.bValue Then ActiveStatus = 2 Else ActiveStatus = 0

            End If

158         midShade = ShadeColor(backShade, &H1F, True)
160         darkShade = ShadeColor(backShade, -&H40, True)
162         liteShade = vbWhite

164         If ActiveStatus = 2 Then
166             If myProps.bGradient = lv_NoGradient Then
168                 lColor = vbGray
                Else
170                 lColor = adjBackColorUp

                End If

172             backShade = lColor
174             liteShade = ShadeColor(lColor, -&H20, False)
176             midShade = ShadeColor(lColor, -&H40, False)
178             darkShade = ShadeColor(lColor, -&H10, False)

            End If

180         polyColors(1) = liteShade
182         polyColors(2) = liteShade
184         polyColors(3) = backShade
186         polyColors(4) = backShade
            ' middle Rectangle
188         polyColors(5) = midShade
190         polyColors(6) = midShade
192         polyColors(7) = darkShade
194         polyColors(8) = darkShade

            ' Outer Rectangle
196         For i = 9 To 12
198             polyColors(i) = vbBlack
            Next
    
200         DrawButtonBorder polyPts(), polyColors(), ActiveStatus
    
202         If myProps.bSegPts.X = 0 Then
204             SetPixel ButtonDC.hdc, 3, 3, liteShade
206             SetPixel ButtonDC.hdc, 1, ScaleHeight - 3, backShade
208             SetPixel ButtonDC.hdc, 2, 2, midShade
210             SetPixel ButtonDC.hdc, 1, ScaleHeight - 2, 0
212             SetPixel ButtonDC.hdc, 1, 1, 0

            End If

214         If myProps.bSegPts.y = ScaleWidth Then
216             SetPixel ButtonDC.hdc, ScaleWidth - 4, ScaleHeight - 4, backShade
218             SetPixel ButtonDC.hdc, ScaleWidth - 3, 1, backShade
220             SetPixel ButtonDC.hdc, ScaleWidth - 3, ScaleHeight - 3, darkShade
222             SetPixel ButtonDC.hdc, ScaleWidth - 2, ScaleHeight - 2, 0
224             SetPixel ButtonDC.hdc, ScaleWidth - 2, 1, 0

            End If
    
        End If

226     If (myProps.bShape = lv_RoundFlat And (bTimerActive = True Or ((myProps.bStatus And 6) = 6))) Or myProps.bShape > lv_RoundFlat Then
228         polyColors(12) = 0
        Else
230         lastClipRgn = 1

        End If

232     DrawFocusRectangle lFocusColor, myProps.bValue, True, polyPts()
    
        Exit Sub

DrawButton_Macintosh_Err:
234     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButton_Macintosh", Erl)

236     Resume Next
    
End Sub

Private Sub DrawButton_Flat(polyPts() As POINTAPI, _
                            polyColors() As Long, _
                            ActiveStatus As Integer, _
                            lastClipRgn As Integer)
        '==========================================================================
        ' If not used in your project, replace this entire routine from the
        ' Dim statements to the last line before the End Sub with
        ' a simple Exit Sub
        '==========================================================================
    
        On Error GoTo DrawButton_Flat_Err

        Dim darkShade As Long, liteShade As Long, backShade As Long

        Dim i         As Integer, lColor As Long

100     If myProps.bMode = lv_CommandButton Or myProps.bValue = False Then
102         backShade = adjBackColorUp
        Else
104         backShade = cCheckBox

        End If

106     DrawButtonBackground backShade, ActiveStatus, lastClipRgn, ConvertColor(myProps.bGradientColor), adjHoverColor

108     If lastClipRgn = 0 Then Exit Sub

110     If myProps.bMode > lv_CommandButton And UserControl.Enabled = False Then
112         lColor = vbGray
        Else
114         lColor = -1

        End If

116     DrawCaptionIcon backShade, lColor, myProps.bValue = True, myProps.bMode > lv_CommandButton

118     If myProps.bShape < lv_Round3D Then
120         darkShade = vbGray
122         liteShade = vbWhite

            ' inner rectangle & outer edges
124         For i = 1 To 8
126             polyColors(i) = -1
            Next

            ' Outer Rectangle
128         If (bKeyDown = True And myProps.bMode > lv_CommandButton) Or myProps.bValue = True Then
130             ActiveStatus = 2
132             lColor = vbBlack
            Else

134             If myProps.bShape > lv_Rectangular Then lColor = ShadeColor(backShade, -&H30, False, False)
136             If ActiveStatus < 2 Then ActiveStatus = 1

            End If

138         polyColors(9) = Choose(ActiveStatus, liteShade, darkShade)
140         polyColors(10) = polyColors(9)
142         polyColors(11) = Choose(ActiveStatus, darkShade, liteShade)
144         polyColors(12) = polyColors(11)
    
146         DrawButtonBorder polyPts(), polyColors(), ActiveStatus

        End If

148     If (myProps.bShape = lv_RoundFlat And (bTimerActive = True Or ((myProps.bStatus And 6) = 6))) Or myProps.bShape > lv_RoundFlat Then
150         polyColors(12) = 0
        Else
152         lastClipRgn = 1

        End If

154     DrawFocusRectangle lColor, myProps.bValue, False, polyPts()
    
        Exit Sub

DrawButton_Flat_Err:
156     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButton_Flat", Erl)

158     Resume Next
    
End Sub

Private Sub DrawButton_Hover(polyPts() As POINTAPI, _
                             polyColors() As Long, _
                             ActiveStatus As Integer, _
                             lastClipRgn As Integer)
        '==========================================================================
        ' If not used in your project, replace this entire routine from the
        ' Dim statements to the last line before the End Sub with
        ' a simple Exit Sub
        '==========================================================================
    
        On Error GoTo DrawButton_Hover_Err

        Dim backShade As Long, i As Integer, lColor As Long, lFocusColor As Long

100     If myProps.bMode = lv_CommandButton Or myProps.bValue = False Then
102         backShade = adjBackColorUp

104         If myProps.bShape > lv_Rectangular Then lFocusColor = ShadeColor(cParentBC, -&H20, False)
        Else
106         backShade = cCheckBox

        End If

108     DrawButtonBackground backShade, ActiveStatus, lastClipRgn, ConvertColor(myProps.bGradientColor), adjHoverColor

110     If lastClipRgn = 0 Then Exit Sub

112     If myProps.bMode > lv_CommandButton And UserControl.Enabled = False Then
114         lColor = vbGray
        Else
116         lColor = -1

        End If

118     DrawCaptionIcon backShade, lColor, myProps.bValue = True, myProps.bMode > lv_CommandButton

120     If myProps.bShape > lv_FullDiagonal And UserControl.ambient.UserMode = False And myProps.bShape < lv_CustomFlat Then
122         SelectClipRgn ButtonDC.hdc, 0
124         SetButtonColors True, ButtonDC.hdc, cObj_Pen, ShadeColor(cParentBC, -&H20, False), , , , 2
126         Arc ButtonDC.hdc, 0, 0, ScaleWidth - 1, ScaleHeight - 1, 0, 0, 0, 0
128         SelectClipRgn ButtonDC.hdc, ButtonDC.ClipBorder
        Else

130         If myProps.bShape < lv_Round3D Then

132             For i = 1 To 8
134                 polyColors(i) = -1
                Next

136             If ((myProps.bStatus And 4) = 4) Or myProps.bValue = True Then
138                 If (bKeyDown = True And myProps.bMode > lv_CommandButton) Or myProps.bValue = True Then ActiveStatus = 2
140                 If ActiveStatus < 2 Then ActiveStatus = 1
142                 polyColors(9) = Choose(ActiveStatus, vbWhite, vbGray)
144                 polyColors(10) = polyColors(9)
146                 polyColors(11) = Choose(ActiveStatus, vbGray, vbWhite)
148                 polyColors(12) = polyColors(11)
                Else

150                 If ambient.UserMode = False Then
152                     lColor = ShadeColor(cParentBC, -&H40, False)

154                     If lColor = vbBlack Then lColor = vbWhite
                    Else
156                     lColor = -1

                    End If

158                 For i = 9 To 12
160                     polyColors(i) = lColor
                    Next

                End If
        
162             DrawButtonBorder polyPts(), polyColors(), ActiveStatus, Abs(UserControl.ambient.UserMode = False) * 2

            End If

        End If

164     If ((myProps.bShape = lv_RoundFlat And (bTimerActive = True Or ((myProps.bStatus And 6) = 6))) Or myProps.bShape > lv_RoundFlat) Or (myProps.bShape = lv_CustomFlat And myProps.bValue = False) Then
166         polyColors(12) = 0
        Else
168         lastClipRgn = 1

        End If

170     DrawFocusRectangle lFocusColor, myProps.bValue, False, polyPts()
    
        Exit Sub

DrawButton_Hover_Err:
172     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButton_Hover", Erl)

174     Resume Next
    
End Sub

Private Sub DrawButton_Netscape(polyPts() As POINTAPI, _
                                polyColors() As Long, _
                                ActiveStatus As Integer, _
                                lastClipRgn As Integer)
        '==========================================================================
        ' If not used in your project, replace this entire routine from the
        ' Dim statements to the last line before the End Sub with
        ' a simple Exit Sub
        '==========================================================================
    
        On Error GoTo DrawButton_Netscape_Err

        Dim backShade As Long, darkShade As Long, liteShade As Long

        Dim i         As Integer, lColor As Long

100     If myProps.bMode = lv_CommandButton Or myProps.bValue = False Then
102         backShade = adjBackColorUp
        Else
104         backShade = cCheckBox

        End If

106     DrawButtonBackground backShade, ActiveStatus, lastClipRgn, ConvertColor(myProps.bGradientColor), adjHoverColor

108     If lastClipRgn = 0 Then Exit Sub

110     If myProps.bMode > lv_CommandButton And UserControl.Enabled = False Then
112         lColor = vbGray
        Else
114         lColor = -1

        End If

116     DrawCaptionIcon backShade, lColor, myProps.bValue = True, myProps.bMode > lv_CommandButton

118     If myProps.bShape < lv_Round3D Then
    
120         darkShade = vbGray
122         liteShade = ShadeColor(&HDFDFDF, &H8, False)

124         For i = 1 To 4
126             polyColors(i) = -1
            Next

128         If (bKeyDown = True And myProps.bMode > lv_CommandButton) Or myProps.bValue = True Then
130             ActiveStatus = 1
132             lColor = vbBlack
            Else
134             ActiveStatus = Abs((myProps.bStatus And 6) = 6)

136             If myProps.bShape > lv_Rectangular Then lColor = ShadeColor(backShade, -&H30, False, False)

            End If

138         polyColors(5) = Choose(ActiveStatus + 1, liteShade, darkShade)
140         polyColors(6) = polyColors(5)
142         polyColors(9) = polyColors(5)
144         polyColors(10) = polyColors(5)
146         polyColors(7) = Choose(ActiveStatus + 1, darkShade, liteShade)
148         polyColors(8) = polyColors(7)
150         polyColors(11) = polyColors(7)
152         polyColors(12) = polyColors(7)

154         DrawButtonBorder polyPts(), polyColors(), ActiveStatus

        End If

156     If (myProps.bShape = lv_RoundFlat And (bTimerActive = True Or ((myProps.bStatus And 6) = 6))) Or myProps.bShape > lv_RoundFlat Then
158         polyColors(12) = 0
        Else
160         lastClipRgn = 1

        End If

162     DrawFocusRectangle lColor, myProps.bValue, False, polyPts()
    
        Exit Sub

DrawButton_Netscape_Err:
164     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButton_Netscape", Erl)

166     Resume Next
    
End Sub

Private Sub DrawButton_Java(polyPts() As POINTAPI, _
                            polyColors() As Long, _
                            ActiveStatus As Integer, _
                            lastClipRgn As Integer)
        '==========================================================================
        ' If not used in your project, replace this entire routine from the
        ' Dim statements to the last line before the End Sub with
        ' a simple Exit Sub
        '==========================================================================
    
        On Error GoTo DrawButton_Java_Err

        Dim backShade As Long, darkShade As Long, liteShade As Long

        Dim i         As Integer, lColor As Long

100     backShade = adjBackColorUp

102     If myProps.bMode = lv_CommandButton Then
104         If ((myProps.bStatus And 6) = 6) Then backShade = adjBackColorDn
        Else

106         If myProps.bValue Then backShade = cCheckBox

        End If

108     DrawButtonBackground backShade, ActiveStatus, lastClipRgn, ConvertColor(myProps.bGradientColor), adjHoverColor

110     If lastClipRgn = 0 Then Exit Sub

112     If UserControl.Enabled Then lColor = vbGray Else lColor = ShadeColor(vbGray, -&H10, False)

114     DrawCaptionIcon backShade, lColor, , True

116     If myProps.bShape < lv_Round3D Then
    
118         darkShade = ShadeColor(vbGray, -&H1A, False)
120         liteShade = vbWhite

122         If UserControl.Enabled Or myProps.bMode > lv_CommandButton Then

124             For i = 1 To 4
126                 polyColors(i) = -1
                Next

128             If myProps.bMode > lv_CommandButton Then
130                 If (myProps.bValue Or bKeyDown) Then ActiveStatus = 2 Else ActiveStatus = 3

                End If

132             If ActiveStatus < 2 Then ActiveStatus = 1
134             polyColors(5) = Choose(ActiveStatus, liteShade, backShade, liteShade)
136             polyColors(6) = polyColors(5)
138             polyColors(7) = darkShade
140             polyColors(8) = darkShade
            Else

142             For i = 1 To 8
144                 polyColors(i) = backShade
                Next
146             liteShade = darkShade

            End If

148         polyColors(9) = darkShade
150         polyColors(10) = darkShade
152         polyColors(11) = liteShade
154         polyColors(12) = liteShade

156         DrawButtonBorder polyPts(), polyColors(), ActiveStatus

        End If

158     If (myProps.bShape = lv_RoundFlat And (bTimerActive = True Or ((myProps.bStatus And 6) = 6))) Or myProps.bShape > lv_RoundFlat Then
160         polyColors(12) = 0
        Else
162         lastClipRgn = 1

        End If

164     DrawFocusRectangle &HCC9999, True, True, polyPts()
    
        Exit Sub

DrawButton_Java_Err:
166     Call RegistrarError(Err.Number, Err.Description, "lvButtons_H.DrawButton_Java", Erl)

168     Resume Next
    
End Sub
