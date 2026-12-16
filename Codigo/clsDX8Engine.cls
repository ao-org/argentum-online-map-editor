VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDX8Engine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'MOTOR DX8 POR LADDER
Option Explicit

Public bRunning As Boolean

Private Const FVF = D3DFVF_XYZRHW Or D3DFVF_TEX1 Or D3DFVF_DIFFUSE Or D3DFVF_SPECULAR

Private Const TILE_MARK_OFFSET_Y          As Long = 8
Private Const MARK_COLUMNS                As Long = 2
Private Const MARK_SLOT_WIDTH             As Long = 16
Private Const MARK_ROW_HEIGHT             As Long = 10
Private Const MARK_BASE_OFFSET_Y          As Long = 20
Private Const MARK_CHAR_WIDTH             As Long = 8
Private Const MARK_CLIP_PADDING           As Long = 4
Private Const OBJECT_MARK_COLOR           As Long = &HFFFF8000
Private Const TRIGGER_MARK_COLOR          As Long = &HFF80FF80
Private Const TILE_MARK_WIDTH             As Long = 14
Private Const TILE_MARK_HEIGHT            As Long = 16
Private Const LIGHT_MARK_COLOR            As Long = &HFFFFFF00
Private Const PARTICLE_MARK_COLOR         As Long = &HFF00FFFF

Dim font_count      As Long

Dim font_last       As Long

Private font_list() As D3DXFont

Public Enum FontAlignment

    fa_center = DT_CENTER
    fa_top = DT_TOP
    fa_left = DT_LEFT
    fa_topleft = DT_TOP Or DT_LEFT
    fa_bottomleft = DT_BOTTOM Or DT_LEFT
    fa_bottom = DT_BOTTOM
    fa_right = DT_RIGHT
    fa_bottomright = DT_BOTTOM Or DT_RIGHT
    fa_topright = DT_TOP Or DT_RIGHT

End Enum

Dim texture      As Direct3DTexture8

Dim TransTexture As Direct3DTexture8

Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long

Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long

Public FPS                     As Integer

Private FramesPerSecCounter    As Long

Private timerElapsedTime       As Single

Private timerTicksPerFrame     As Double

Public engineBaseSpeed         As Single

Private lFrameTimer            As Long

Private lFrameLimiter          As Long

Private ScrollPixelsPerFrameX  As Byte

Private ScrollPixelsPerFrameY  As Byte

Private TileBufferPixelOffsetX As Integer

Private TileBufferPixelOffsetY As Integer

Private MainViewTop            As Integer

Private MainViewLeft           As Integer

Private MainDestRect           As RECT

Private MainViewRect           As RECT

Private BackBufferRect         As RECT

Private MainViewWidth          As Integer

Private MainViewHeight         As Integer

Private MouseTileX             As Byte

Private MouseTileY             As Byte

Private RLluvia(7)             As RECT  'RECT de la lluvia

Private iFrameIndex            As Byte  'Frame actual de la LL

Private llTick                 As Long  'Contador

Private LTLluvia(4)            As Integer

Private WindowTileWidth        As Integer

Private WindowTileHeight       As Integer

Private HalfWindowTileWidth    As Integer

Private HalfWindowTileHeight   As Integer

Private Const GrhFogata        As Integer = 1521

Private Const OBJECT_GHOST_ALPHA   As Long = 150
Private Const COLOR_CHANNEL_MAX    As Long = 255
Private Const OBJECT_FUNC_INDEX    As Integer = 2

Private objectGhostGrh             As Grh
Private objectGhostColors(3)       As Long
Private drawObjectGhost            As Boolean
Private objectGhostTileX           As Integer
Private objectGhostTileY           As Integer

Private Const NPC_FUNC_INDEX       As Integer = 0

Private npcGhostBody               As Grh
Private npcGhostHead               As Grh
Private npcGhostIndex              As Long
Private npcGhostBodyOffsetX        As Integer
Private npcGhostBodyOffsetY        As Integer
Private npcGhostHeadOffsetX        As Integer
Private npcGhostHeadOffsetY        As Integer
Private npcGhostTileX              As Integer
Private npcGhostTileY              As Integer
Private drawNpcGhost               As Boolean

Private Const PARTICLE_GHOST_ID    As Long = -1

Private particleGhostGroup         As Long
Private particleGhostIndex         As Long
Private particleGhostTileX         As Integer
Private particleGhostTileY         As Integer

Private Const INFO_TILE_COLOR      As Long = &HFFFFFF00

Private infoTileScreenX            As Long
Private infoTileScreenY            As Long
Private drawInfoTile               As Boolean

Private pasteGhostActive           As Boolean
Private pasteGhostTileX            As Integer
Private pasteGhostTileY            As Integer
Private pasteGhostWidth            As Integer
Private pasteGhostHeight           As Integer
Private pasteGhostLayerMask        As Byte
Private pasteGhostIncludeObjects   As Boolean

Private Type Light
    active As Boolean 'Do we ignore this light?
    id As Long
    map_x As Integer 'Coordinates
    map_y As Integer
    color As Long 'Start colour
    range As Byte

End Type

'Light list
Dim light_list() As Light

Dim light_count  As Long

Dim light_last   As Long

Private Type Particle

    friction As Single
    X As Single
    Y As Single
    vector_x As Single
    vector_y As Single
    angle As Single
    Grh As Grh
    alive_counter As Long
    X1 As Integer
    X2 As Integer
    Y1 As Integer
    Y2 As Integer
    vecx1 As Integer
    vecx2 As Integer
    vecy1 As Integer
    vecy2 As Integer
    life1 As Long
    life2 As Long
    fric As Integer
    spin_speedL As Single
    spin_speedH As Single
    gravity As Boolean
    grav_strength As Long
    bounce_strength As Long
    spin As Boolean
    XMove As Boolean
    YMove As Boolean
    move_x1 As Integer
    move_x2 As Integer
    move_y1 As Integer
    move_y2 As Integer
    rgb_list(0 To 3) As Long
    grh_resize As Boolean
    grh_resizex As Integer
    grh_resizey As Integer

End Type

'Modified by: Ryan Cain (Onezero)
'Last modify date: 5/14/2003
Private Type particle_group

    active As Boolean
    id As Long
    map_x As Integer
    map_y As Integer
    char_index As Long
    frame_counter As Single
    frame_speed As Single
    stream_type As Byte
    particle_stream() As Particle
    particle_count As Long
    grh_index_list() As Long
    grh_index_count As Long
    alpha_blend As Boolean
    alive_counter As Long
    never_die As Boolean
    X1 As Integer
    X2 As Integer
    Y1 As Integer
    Y2 As Integer
    angle As Integer
    vecx1 As Integer
    vecx2 As Integer
    vecy1 As Integer
    vecy2 As Integer
    life1 As Long
    life2 As Long
    fric As Long
    spin_speedL As Single
    spin_speedH As Single
    gravity As Boolean
    grav_strength As Long
    bounce_strength As Long
    spin As Boolean
    XMove As Boolean
    YMove As Boolean
    move_x1 As Integer
    move_x2 As Integer
    move_y1 As Integer
    move_y2 As Integer
    rgb_list(0 To 3) As Long
    'Added by Juan Martín Sotuyo Dodero
    speed As Single
    life_counter As Long
    'Added by David Justus
    grh_resize As Boolean
    grh_resizex As Integer
    grh_resizey As Integer

End Type

'Particle system
Dim particle_group_list() As particle_group

Dim particle_group_count  As Long

Dim particle_group_last   As Long

'Loaded Particle groups list
Dim StreamData()          As particle_group

Dim TotalStreams          As Long

Dim valoreBlur            As Long

Dim dimeTex               As Long

Dim tex                   As Direct3DTexture8

Dim D3DbackBuffer         As Direct3DSurface8

Dim zTarget               As Direct3DSurface8

Dim stencil               As Direct3DSurface8

Dim superTex              As Direct3DSurface8

Dim blur                  As Boolean

Public blur_factor        As Byte

Dim bump_map_texture      As Direct3DTexture8

Dim bump_map_texture_ex   As Direct3DTexture8

Dim bump_map_supported    As Boolean

Dim bump_map_powa         As Boolean

'Sets a Grh animation to loop indefinitely.
#Const HARDCODED = False 'True ' == MÃS FPS ^^
Public Function change_day_effect(ByVal o_r As Long, ByVal og As Long, ByVal ob As Long, ByVal r_ As Long, ByVal g_ As Long, ByVal b_ As Long) As Long

        On Error GoTo change_day_effect_Err

        Dim r As Long

        Dim g As Long

        Dim b As Long

100     r = o_r
102     g = og
104     b = ob

106     If o_r > r_ Then
108         r = r - 1
110     ElseIf o_r < r_ Then
112         r = r + 1

        End If

114     If og > g_ Then
116         g = g - 1
118     ElseIf og < r Then
120         g = g + 1

        End If

122     If ob > b_ Then
124         b = b - 1
126     ElseIf og < r Then
128         b = b + 1

        End If

130     If r > 255 Then r = 255
132     If g > 255 Then g = 255
134     If b > 255 Then b = 255
136     day_r_old = r
138     day_g_old = g
140     day_b_old = b

142     If r < 0 Or g < 0 Or b < 0 Then
144         r = 1
146         g = 1
148         b = 1

        End If

150     change_day_effect = ARGB(r, g, b, 255)
        Exit Function
change_day_effect_Err:
152     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.change_day_effect", Erl)

154     Resume Next

End Function

Public Sub setup_ambient()

        On Error GoTo setup_ambient_Err

        'Noche 87, 61, 43
100     luz_dia(0).r = 87
102     luz_dia(0).g = 61
104     luz_dia(0).b = 43
106     luz_dia(1).r = 143
108     luz_dia(1).g = 137
110     luz_dia(1).b = 135
112     luz_dia(2).r = 143
114     luz_dia(2).g = 137
116     luz_dia(2).b = 135
118     luz_dia(3).r = 143
120     luz_dia(3).g = 137
122     luz_dia(3).b = 135
        '4 am 124,117,91
124     luz_dia(4).r = 143
126     luz_dia(4).g = 137
128     luz_dia(4).b = 135
        '5,6 am 143,137,135
130     luz_dia(5).r = 143
132     luz_dia(5).g = 137
134     luz_dia(5).b = 135
136     luz_dia(6).r = 143
138     luz_dia(6).g = 137
140     luz_dia(6).b = 135
        '7 am 212,205,207
142     luz_dia(7).r = 212
144     luz_dia(7).g = 205
146     luz_dia(7).b = 207
148     luz_dia(8).r = 212
150     luz_dia(8).g = 205
152     luz_dia(8).b = 207
154     luz_dia(9).r = 212
156     luz_dia(9).g = 205
158     luz_dia(9).b = 207
160     luz_dia(10).r = 212
162     luz_dia(10).g = 205
164     luz_dia(10).b = 207
166     luz_dia(11).r = 212
168     luz_dia(11).g = 205
170     luz_dia(11).b = 207
172     luz_dia(12).r = 212
174     luz_dia(12).g = 205
176     luz_dia(12).b = 207
        'Dia 255, 255, 255
178     luz_dia(12).r = 255
180     luz_dia(12).g = 255
182     luz_dia(12).b = 255
184     luz_dia(13).r = 255
186     luz_dia(13).g = 255
188     luz_dia(13).b = 255
        'Medio Dia 255, 200, 255
190     luz_dia(14).r = 255
192     luz_dia(14).g = 250
194     luz_dia(14).b = 255
196     luz_dia(15).r = 255
198     luz_dia(15).g = 240
200     luz_dia(15).b = 255
202     luz_dia(16).r = 255
204     luz_dia(16).g = 230
206     luz_dia(16).b = 255
        '17/18 0, 100, 255
208     luz_dia(17).r = 230
210     luz_dia(17).g = 230
212     luz_dia(17).b = 255
        '18/19 0, 100, 255
214     luz_dia(18).r = 230
216     luz_dia(18).g = 230
218     luz_dia(18).b = 255
        '19/20 156, 142, 83
220     luz_dia(19).r = 156
222     luz_dia(19).g = 142
224     luz_dia(19).b = 83
226     luz_dia(20).r = 87
228     luz_dia(20).g = 61
230     luz_dia(20).b = 43
232     luz_dia(21).r = 87
234     luz_dia(21).g = 61
236     luz_dia(21).b = 43
238     luz_dia(22).r = 87
240     luz_dia(22).g = 61
242     luz_dia(22).b = 43
244     luz_dia(23).r = 87
246     luz_dia(23).g = 61
248     luz_dia(23).b = 43
250     luz_dia(24).r = 87
252     luz_dia(24).g = 61
254     luz_dia(24).b = 43
        Exit Sub
setup_ambient_Err:
256     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.setup_ambient", Erl)

258     Resume Next

End Sub

Public Function GetElapsedTime() As Single

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        'Gets the time that past since the last call
        '**************************************************************
        On Error GoTo GetElapsedTime_Err

        Dim start_time    As Currency

        Static end_time   As Currency

        Static timer_freq As Currency

        'Get the timer frequency
100     If timer_freq = 0 Then
102         QueryPerformanceFrequency timer_freq

        End If

        'Get current time
104     Call QueryPerformanceCounter(start_time)
        'Calculate elapsed time
106     GetElapsedTime = (start_time - end_time) / timer_freq * 1000
        'Get next end time
108     Call QueryPerformanceCounter(end_time)
        Exit Function
GetElapsedTime_Err:
110     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.GetElapsedTime", Erl)

112     Resume Next

End Function

Public Sub Text_Render(ByVal font As D3DXFont, _
                       ByVal Text As String, _
                       ByVal top As Long, _
                       ByVal Left As Long, _
                       ByVal Width As Long, _
                       ByVal Height As Long, _
                       ByVal color As Long, _
                       ByVal Format As Long, _
                       Optional ByVal shadow As Boolean = False)

        '*****************************************************
        '****** Coded by Menduz (lord.yo.wo@gmail.com) *******
        '*****************************************************
        On Error GoTo Text_Render_Err

        Dim TextRect   As RECT

        Dim ShadowRect As RECT

100     TextRect.top = top
102     TextRect.Left = Left
104     TextRect.Bottom = top + Height
106     TextRect.Right = Left + Width

108     If shadow Then
110         ShadowRect.top = top - 1
112         ShadowRect.Left = Left - 2
114         ShadowRect.Bottom = (top + Height) - 1
116         ShadowRect.Right = (Left + Width) - 2
118         D3DX.DrawText font, &HFF000000, Text, ShadowRect, Format

        End If

120     D3DX.DrawText font, color, Text, TextRect, Format
        Exit Sub
Text_Render_Err:
122     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Text_Render", Erl)

124     Resume Next

End Sub

Public Sub Text_Render_ext(ByVal Text As String, _
                           ByVal top As Long, _
                           ByVal Left As Long, _
                           ByVal Width As Long, _
                           ByVal Height As Long, _
                           ByVal color As Long, _
                           Optional ByVal shadow As Boolean = False, _
                           Optional ByVal center As Boolean = False)

        On Error GoTo Text_Render_ext_Err

100     If center = True Then
102         Call Text_Render(font_list(1), Text, top, Left, Width, Height, color, fa_center, shadow)
        Else
104         Call Text_Render(font_list(1), Text, top, Left, Width, Height, color, DT_TOP Or DT_LEFT, shadow)

        End If

        Exit Sub
Text_Render_ext_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Text_Render_ext", Erl)

108     Resume Next

End Sub

Private Function ContarLineas(ByVal texto As String) As Long

        Dim p As Long

        ContarLineas = 1

        p = InStr(1, texto, vbCrLf)

        Do While p > 0
            ContarLineas = ContarLineas + 1
            p = InStr(p + 2, texto, vbCrLf)
        Loop

End Function

Private Function FormatearDescripcionNPC(ByVal texto As String, ByVal MaxChars As Long) As String

        Dim i           As Long

        Dim c           As String

        Dim ContadorE   As Long

        If MaxChars < 1 Then MaxChars = 1

        texto = Replace(texto, vbCrLf, vbLf)

        For i = 1 To Len(texto)

            c = mid$(texto, i, 1)

            If c = vbLf Then
                If Right$(FormatearDescripcionNPC, 2) <> vbCrLf Then
                    FormatearDescripcionNPC = FormatearDescripcionNPC & vbCrLf
                End If

                ContadorE = 0
                GoTo Continuar

            End If

            If c = " " Then
                If ContadorE >= MaxChars Then
                    If Right$(FormatearDescripcionNPC, 2) <> vbCrLf Then
                        FormatearDescripcionNPC = FormatearDescripcionNPC & vbCrLf
                    End If

                    ContadorE = 0
                Else
                    FormatearDescripcionNPC = FormatearDescripcionNPC & c
                    ContadorE = ContadorE + 1
                End If
            Else
                FormatearDescripcionNPC = FormatearDescripcionNPC & c
                ContadorE = ContadorE + 1
            End If

Continuar:
        Next i

        FormatearDescripcionNPC = Trim$(FormatearDescripcionNPC)

End Function

Private Function MedirAnchoTexto(ByVal texto As String) As Long

        Dim TextRect As RECT

        If LenB(texto) = 0 Then
            MedirAnchoTexto = 0
            Exit Function

        End If

        TextRect.top = 0
        TextRect.Left = 0
        TextRect.Bottom = 0
        TextRect.Right = 0

        D3DX.DrawText font_list(1), &HFFFFFFFF, texto, TextRect, DT_TOP Or DT_LEFT Or &H400

        MedirAnchoTexto = TextRect.Right - TextRect.Left

End Function

Private Function MedirAnchoMaximoLinea(ByVal texto As String) As Long

        Dim lineas() As String

        Dim i        As Long

        Dim w        As Long

        lineas = Split(texto, vbCrLf)

        For i = LBound(lineas) To UBound(lineas)
            w = MedirAnchoTexto(lineas(i))
            If w > MedirAnchoMaximoLinea Then MedirAnchoMaximoLinea = w
        Next i

End Function

Private Sub Font_Make(ByVal font_index As Long, ByVal Style As String, ByVal bold As Boolean, ByVal italic As Boolean, ByVal Size As Long)

        On Error GoTo Font_Make_Err

100     If font_index > font_last Then
102         font_last = font_index
104         ReDim Preserve font_list(1 To font_last)

        End If

106     font_count = font_count + 1

        Dim font_desc As IFont

        Dim fnt       As New StdFont

108     fnt.name = Style
110     fnt.Size = Size
112     fnt.bold = bold
114     fnt.italic = italic
116     Set font_desc = fnt
118     Set font_list(font_index) = D3DX.CreateFont(D3DDevice, font_desc.hFont)
        Exit Sub
Font_Make_Err:
120     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Font_Make", Erl)

122     Resume Next

End Sub

Public Function Font_Create(ByVal Style As String, ByVal Size As Long, ByVal bold As Boolean, ByVal italic As Boolean) As Long

        On Error GoTo ErrorHandler:

100     Font_Create = Font_Next_Open
102     Font_Make Font_Create, Style, bold, italic, Size
ErrorHandler:
104     Font_Create = 0

End Function

Private Function Font_Next_Open() As Long

        On Error GoTo Font_Next_Open_Err

100     Font_Next_Open = font_last + 1
        Exit Function
Font_Next_Open_Err:
102     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Font_Next_Open", Erl)

104     Resume Next

End Function

Private Function Font_Check(ByVal font_index As Long) As Boolean

        On Error GoTo Font_Check_Err

        '*****************************************************
        '****** Coded by Menduz (lord.yo.wo@gmail.com) *******
        '*****************************************************
100     If font_index > 0 And font_index <= font_last Then
102         Font_Check = True

        End If

        Exit Function
Font_Check_Err:
104     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Font_Check", Erl)

106     Resume Next

End Function

Function MakeVector(ByVal X As Single, ByVal Y As Single, ByVal z As Single) As D3DVECTOR

        '*****************************************************
        '****** Coded by Menduz (lord.yo.wo@gmail.com) *******
        '*****************************************************
        On Error GoTo MakeVector_Err

100     MakeVector.X = X
102     MakeVector.Y = Y
104     MakeVector.z = z
        Exit Function
MakeVector_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.MakeVector", Erl)

108     Resume Next

End Function

Public Sub Engine_Init()

        '*****************************************************
        '****** Coded by Menduz (lord.yo.wo@gmail.com) *******
        '*****************************************************
        'On Error GoTo ErrHandler:
        On Error GoTo Engine_Init_Err

        Dim DispMode    As D3DDISPLAYMODE

        Dim DispModeBK  As D3DDISPLAYMODE

        Dim D3DWindow   As D3DPRESENT_PARAMETERS

        Dim ColorKeyVal As Long

100     Set SurfaceDB = New clsTexManager
102     Set dX = New DirectX8
104     Set D3D = dX.Direct3DCreate()
106     Set D3DX = New D3DX8
108     D3D.GetAdapterDisplayMode D3DADAPTER_DEFAULT, DispMode
110     D3D.GetAdapterDisplayMode D3DADAPTER_DEFAULT, DispModeBK

112     With D3DWindow
114         .Windowed = True
116         .SwapEffect = D3DSWAPEFFECT_COPY
118         .BackBufferFormat = DispMode.Format
120         .BackBufferWidth = 3200
122         .BackBufferHeight = 3200
124         .EnableAutoDepthStencil = 1
126         .AutoDepthStencilFormat = D3DFMT_D16
128         .hDeviceWindow = FrmMain.renderer.hWnd

        End With

130     DispMode.Format = D3DFMT_X8R8G8B8

132     If D3D.CheckDeviceFormat(0, D3DDEVTYPE_HAL, DispMode.Format, 0, D3DRTYPE_TEXTURE, D3DFMT_A8R8G8B8) = D3D_OK Then

            Dim Caps8 As D3DCAPS8

134         D3D.GetDeviceCaps 0, D3DDEVTYPE_HAL, Caps8

136         If (Caps8.TextureOpCaps And D3DTEXOPCAPS_DOTPRODUCT3) = D3DTEXOPCAPS_DOTPRODUCT3 Then
138             bump_map_supported = True
            Else
140             bump_map_supported = False
142             DispMode.Format = DispModeBK.Format

            End If

        Else
144         bump_map_supported = False
146         DispMode.Format = DispModeBK.Format

        End If

148     Set D3DDevice = D3D.CreateDevice(D3DADAPTER_DEFAULT, D3DDEVTYPE_HAL, FrmMain.renderer.hWnd, D3DCREATE_SOFTWARE_VERTEXPROCESSING, D3DWindow)
150     HalfWindowTileHeight = (FrmMain.renderer.ScaleHeight / 32) \ 2
152     HalfWindowTileWidth = (FrmMain.renderer.ScaleWidth / 32) \ 2
154     TileBufferSize = 9
156     TileBufferPixelOffsetX = (TileBufferSize - 1) * 32
158     TileBufferPixelOffsetY = (TileBufferSize - 1) * 32
160     D3DDevice.SetVertexShader FVF
        '//Transformed and lit vertices dont need lighting
        '   so we disable it...
162     D3DDevice.SetRenderState D3DRS_LIGHTING, False
164     D3DDevice.SetRenderState D3DRS_SRCBLEND, D3DBLEND_SRCALPHA
166     D3DDevice.SetRenderState D3DRS_DESTBLEND, D3DBLEND_INVSRCALPHA
168     D3DDevice.SetRenderState D3DRS_ALPHABLENDENABLE, True

        Dim viewport As D3DVIEWPORT8

170     viewport.Width = FrmMain.renderer.ScaleWidth
172     viewport.Height = FrmMain.renderer.ScaleHeight
        ' Direct3D 8 requires the viewport depth range to be between 0 and 1.
        ' Some legacy drivers accepted the old inverted range, but current
        ' drivers (including recent AMD hardware) can reject SetViewport.
174     viewport.MinZ = 0
176     viewport.MaxZ = 1
178     D3DDevice.SetViewport viewport
180     Call SurfaceDB.Init(D3DX, D3DDevice, General_Get_Free_Ram_Bytes)
182     engineBaseSpeed = 0.017
184     ReDim MapData(XMinMapSize To XMaxMapSize, YMinMapSize To YMaxMapSize) As MapBlock
        'Set FPS value to 60 for startup
186     FPS = 60
188     FramesPerSecCounter = 60
190     ScrollPixelsPerFrameX = 8
192     ScrollPixelsPerFrameY = 8
194     UserPos.X = 50
196     UserPos.Y = 50
198     MinXBorder = XMinMapSize + (FrmMain.renderer.ScaleWidth / 64)
200     MaxXBorder = XMaxMapSize - (FrmMain.renderer.ScaleWidth / 64)
202     MinYBorder = YMinMapSize + (FrmMain.renderer.ScaleHeight / 64)
204     MaxYBorder = YMaxMapSize - (FrmMain.renderer.ScaleHeight / 64)
206     Font_Create "Tahoma", 8, True, 0
208     Font_Create "Verdana", 8, False, 0
210     COLOR_WHITE(0) = -1
212     COLOR_WHITE(1) = -1
214     COLOR_WHITE(2) = -1
216     COLOR_WHITE(3) = -1
218     bRunning = True
        Exit Sub
ErrHandler:
220     Debug.Print "Error Number Returned: " & Err.Number
222     bRunning = False
        Exit Sub
Engine_Init_Err:
224     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Engine_Init", Erl)

226     Resume Next

End Sub

Public Sub Engine_Deinit()

        On Error GoTo Engine_Deinit_Err

100     Erase MapData
102     Erase CharList
104     Set D3DDevice = Nothing
106     Set D3D = Nothing
108     Set dX = Nothing
110     End
        Exit Sub
Engine_Deinit_Err:
112     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Engine_Deinit", Erl)

114     Resume Next

End Sub

Private Function CreateTLVertex(X As Single, Y As Single, z As Single, rhw As Single, color As Long, Specular As Long, tu As Single, tv As Single) As TLVERTEX

        '*****************************************************
        '****** Coded by Menduz (lord.yo.wo@gmail.com) *******
        '*****************************************************
        On Error GoTo CreateTLVertex_Err

100     CreateTLVertex.X = X
102     CreateTLVertex.Y = Y
104     CreateTLVertex.z = z
106     CreateTLVertex.rhw = rhw
108     CreateTLVertex.color = color
110     CreateTLVertex.Specular = Specular
112     CreateTLVertex.tu = tu
114     CreateTLVertex.tv = tv
        Exit Function
CreateTLVertex_Err:
116     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.CreateTLVertex", Erl)

118     Resume Next

End Function

Public Sub Engine_ActFPS()

        On Error GoTo Engine_ActFPS_Err

100     If GetTickCount - lFrameTimer > 1000 Then
102         FPS = FramesPerSecCounter
104         FramesPerSecCounter = 0
106         lFrameTimer = GetTickCount

        End If

        Exit Sub
Engine_ActFPS_Err:
108     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Engine_ActFPS", Erl)

110     Resume Next

End Sub

Function InMapBounds(ByVal X As Integer, ByVal Y As Integer) As Boolean

        On Error GoTo InMapBounds_Err

        '*****************************************************************
        'Checks to see if a tile position is in the maps bounds
        '*****************************************************************
100     If X < XMinMapSize Or X > XMaxMapSize Or Y < YMinMapSize Or Y > YMaxMapSize Then
            Exit Function

        End If

102     InMapBounds = True
        Exit Function
InMapBounds_Err:
104     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.InMapBounds", Erl)

106     Resume Next

End Function

Public Sub Draw_GrhIndex(ByVal grh_index As Long, ByVal X As Integer, ByVal Y As Integer)

        On Error GoTo Draw_GrhIndex_Err

100     If grh_index <= 0 Then Exit Sub

        Dim rgb_list(3) As Long

102     rgb_list(0) = D3DColorXRGB(255, 255, 255)
104     rgb_list(1) = D3DColorXRGB(255, 255, 255)
106     rgb_list(2) = D3DColorXRGB(255, 255, 255)
108     rgb_list(3) = D3DColorXRGB(255, 255, 255)
110     Device_Box_Textured_Render grh_index, X, Y, GrhData(grh_index).pixelWidth, GrhData(grh_index).pixelHeight, rgb_list, GrhData(grh_index).sX, GrhData(grh_index).sY
        Exit Sub
Draw_GrhIndex_Err:
112     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Draw_GrhIndex", Erl)

114     Resume Next

End Sub

Public Sub Draw_GrhIndexColor(ByVal grh_index As Integer, ByVal X As Integer, ByVal Y As Integer)

        On Error GoTo Draw_GrhIndexColor_Err

100     If grh_index <= 0 Then Exit Sub

        Dim rgb_list(3) As Long

102     rgb_list(0) = D3DColorXRGB(120, 120, 120)
104     rgb_list(1) = D3DColorXRGB(255, 255, 255)
106     rgb_list(2) = D3DColorXRGB(255, 255, 255)
108     rgb_list(3) = D3DColorXRGB(255, 255, 255)
110     Device_Box_Textured_Render grh_index, X, Y, GrhData(grh_index).pixelWidth, GrhData(grh_index).pixelHeight, rgb_list, GrhData(grh_index).sX, GrhData(grh_index).sY, True
        Exit Sub
Draw_GrhIndexColor_Err:
112     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Draw_GrhIndexColor", Erl)

114     Resume Next

End Sub

Private Sub Draw_Grh(ByRef Grh As Grh, _
                     ByVal X As Integer, _
                     ByVal Y As Integer, _
                     ByVal center As Byte, _
                     ByVal Animate As Byte, _
                     ByRef rgb_list() As Long, _
                     Optional ByVal Alpha As Boolean, _
                     Optional ByVal map_x As Byte = 1, _
                     Optional ByVal map_y As Byte = 1, _
                     Optional ByVal angle As Single)

        On Error Resume Next

        Dim CurrentGrhIndex As Long

100     If Grh.grhindex = 0 Then Exit Sub
102     If Animate Then
104         If Grh.Started = 1 Then
106             Grh.FrameCounter = Grh.FrameCounter + (timerElapsedTime * GrhData(Grh.grhindex).NumFrames / Grh.speed)

108             If Grh.FrameCounter > GrhData(Grh.grhindex).NumFrames Then
110                 Grh.FrameCounter = (Grh.FrameCounter Mod GrhData(Grh.grhindex).NumFrames) + 1

112                 If Grh.Loops <> -1 Then
114                     If Grh.Loops > 0 Then
116                         Grh.Loops = Grh.Loops - 1
                        Else
118                         Grh.Started = 0

                        End If

                    End If

                End If

            End If

        End If

120     If GrhData(Grh.grhindex).NumFrames = 0 Then
122         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Hay un error en el grh " & Grh.grhindex & " (" & map_x & ", " & map_y & ")", 255, 100, 100, False, False, False)

            On Error Resume Next

            Dim ff As Integer

124         ff = FreeFile
126         Open App.Path & "\GraficosFaltantes.txt" For Append As #ff
128         Print #ff, "Mapa: " & FrmMain.MapPest(4).Caption & " - GRH " & Grh.grhindex & " faltante en (" & map_x & ", " & map_y & ")"
130         Close #ff

            On Error GoTo 0

132         If FrmRender.chkReparar.value = 1 Then

                Dim g As Byte

134             For g = 1 To MAP_LAYER_COUNT

136                 If MapData(map_x, map_y).Graphic(g).grhindex = Grh.grhindex Then
138                     MapData(map_x, map_y).Graphic(g).grhindex = 0
140                     MapInfo.Changed = 1

                    End If

142             Next g

            End If

            Exit Sub

        End If

        'Figure out what frame to draw (always 1 if not animated)
144     CurrentGrhIndex = GrhData(Grh.grhindex).Frames(Grh.FrameCounter)

146     If CurrentGrhIndex = 0 Then

            Dim IX As Byte
            Dim IY As Byte
            Dim capaLimpieza As Long

148         For IY = 1 To 100
150             For IX = 1 To 100

152                 For capaLimpieza = 1 To MAP_LAYER_COUNT
154                     If MapData(IX, IY).Graphic(capaLimpieza).grhindex = Grh.grhindex Then
156                         MapData(IX, IY).Graphic(capaLimpieza).grhindex = 0
                        End If
158                 Next capaLimpieza

168             Next IX
170         Next IY

        End If

        'Center Grh over X,Y pos
172     If center Then
174         If GrhData(CurrentGrhIndex).TileWidth <> 1 Then
176             X = X - Int(GrhData(CurrentGrhIndex).TileWidth * (32 \ 2)) + 32 \ 2

            End If

178         If GrhData(Grh.grhindex).TileHeight <> 1 Then
180             Y = Y - Int(GrhData(CurrentGrhIndex).TileHeight * 32) + 32

            End If

        End If

182     Device_Box_Textured_Render CurrentGrhIndex, X, Y, GrhData(CurrentGrhIndex).pixelWidth, GrhData(CurrentGrhIndex).pixelHeight, rgb_list, GrhData(CurrentGrhIndex).sX, GrhData( _
                CurrentGrhIndex).sY, Alpha, angle

        'exits:
End Sub

Public Function Map_Base_Light_Get() As Long

        '**************************************************************
        'Author: Aaron Perkins - Modified by Augusto José Rando
        'Last Modify Date: 6/12/2005
        '
        '**************************************************************
        On Error GoTo Map_Base_Light_Get_Err

100     Map_Base_Light_Get = map_base_light
        Exit Function
Map_Base_Light_Get_Err:
102     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Map_Base_Light_Get", Erl)

104     Resume Next

End Function

Public Function Map_Base_Light_Set(ByVal base_light As Long)

        On Error GoTo Map_Base_Light_Set_Err

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        '
        '**************************************************************
100     If map_base_light <> base_light Then
102         If base_light = 0 Then
104             map_base_light = &HFFFFFFFF
            Else
106             map_base_light = base_light

            End If

        End If

        Exit Function
Map_Base_Light_Set_Err:
108     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Map_Base_Light_Set", Erl)

110     Resume Next

End Function

Public Function Map_Fill(ByVal grh_index As Long, _
                         ByVal LAYER As Byte, _
                         Optional ByVal light_base_color As Long = -1, _
                         Optional ByVal alpha_blend As Boolean, _
                         Optional ByVal angle As Single) As Boolean

        '**************************************************************
        'Author: Aaron Perkins - Modified by Juan Martín Sotuyo Dodero
        'Last Modify Date: 1/04/2003
        '
        '**************************************************************
        On Error GoTo Map_Fill_Err

        Dim X As Integer

        Dim Y As Integer

        'Base light color
100     If light_base_color <> -1 Then
102         If Not Map_Base_Light_Set(light_base_color) Then Exit Function

        End If

104     Map_Fill = True
        Exit Function
Map_Fill_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Map_Fill", Erl)

108     Resume Next

End Function

Public Sub Render()

        '*****************************************************
        '****** Coded by Menduz (lord.yo.wo@gmail.com) *******
        '*****************************************************
        On Error Resume Next

100     D3DDevice.BeginScene

102     If FrmMain.PreviewGrh.visible = True Then

            ' Call modPaneles.VistaPreviaDeSup
        End If

        Static RE As RECT

104     With RE
106         .Left = 0
108         .top = 0
110         .Bottom = FrmMain.renderer.ScaleHeight
112         .Right = FrmMain.renderer.ScaleWidth

        End With

114     D3DDevice.Clear 0, ByVal 0, D3DCLEAR_TARGET, 0, 1#, 0
116     ShowNextFrame
117     If drawInfoTile Then Call DrawBox(infoTileScreenX, infoTileScreenY, infoTileScreenX + TilePixelWidth - 1, infoTileScreenY + TilePixelHeight - 1, INFO_TILE_COLOR)

118     If bRefreshRadar = True Then
120         Call RefreshAllChars
122         bRefreshRadar = False

        End If

124     Text_Render font_list(1), "FPS: " & FPS, 10, 10, 70, 20, &HFFFFFFFF, DT_TOP Or DT_LEFT, True
126     Text_Render font_list(1), SeleccionAncho & "," & SeleccionAlto, 30, 10, 70, 20, &HFFFFFFFF, DT_TOP Or DT_LEFT, True
128     Text_Render font_list(1), SeleccionFX - SeleccionIX + 1 & "," & SeleccionFY - SeleccionIY + 1, 40, 10, 70, 20, &HFFFFFFFF, DT_TOP Or DT_LEFT, True
130     Text_Render font_list(1), "Ultimo Click: X: " & UltimoClickX & " Y: " & UltimoClickY, 20, 10, 150, 20, &HFFFFFFFF, DT_TOP Or DT_LEFT, True
        If MostrarNpcDesc = True Then
            If MostrarNpcDescBody > 0 And MostrarNpcDescBody <= UBound(BodyData) Then

                Dim TextoDesc As String

                Dim AnchoDesc     As Long

                Dim AltoDesc      As Long

                Dim PosXDesc      As Long

                Dim PosYDesc      As Long

                Dim CharScreenX   As Long

                Dim CharScreenY   As Long

                Dim AnchoCentro   As Long
                Dim BaseXDesc     As Long
                Dim BaseYDesc     As Long
                Dim HeadOffsetY   As Long
                Dim HeadOffsetX   As Long
                Dim DeltaOffsetX  As Long
                Dim DeltaOffsetY  As Long
                Dim TextoDescBody As String
                Dim ColorTextoDesc As Long
                Dim NpcSeleccionado As Integer
                Dim BodyOffsetSource As Integer

                TextoDescBody = FormatearDescripcionNPC(MostrarNpcDescTexto, 20)
                TextoDesc = TextoDescBody
                If MostrarNpcDescTexto = "200" Then
                    ColorTextoDesc = &HFFFF3C3C
                Else
                    ColorTextoDesc = &HFFFFFFFF
                End If

                AnchoCentro = MedirAnchoMaximoLinea(TextoDesc)
                If AnchoCentro < 24 Then AnchoCentro = 24

                AnchoDesc = AnchoCentro
                If AnchoDesc < 125 Then AnchoDesc = 125
                If AnchoDesc > 145 Then AnchoDesc = 145

                AltoDesc = ContarLineas(TextoDesc) * 14
                If AltoDesc < 14 Then AltoDesc = 14

                BodyOffsetSource = MostrarNpcDescBody
                If MostrarNpcDescCombo = 1 Or MostrarNpcDescCombo = 2 Then
                    If MostrarNpcDescX >= XMinMapSize And MostrarNpcDescX <= XMaxMapSize And MostrarNpcDescY >= YMinMapSize And MostrarNpcDescY <= YMaxMapSize Then
                        NpcSeleccionado = MapData(MostrarNpcDescX, MostrarNpcDescY).npcIndex
                        If NpcSeleccionado > 0 Then BodyOffsetSource = NpcData(NpcSeleccionado).Body
                    End If
                End If

                If BodyOffsetSource > 0 And BodyOffsetSource <= UBound(BodyData) Then
                    HeadOffsetX = BodyData(BodyOffsetSource).HeadOffset.X
                    HeadOffsetY = BodyData(BodyOffsetSource).HeadOffset.Y
                Else
                    HeadOffsetX = 0
                    HeadOffsetY = 0
                End If
                CharScreenX = ((MostrarNpcDescX - UserPos.X + 18) * 32)
                CharScreenY = ((MostrarNpcDescY - UserPos.Y + 13) * 32)

                BaseXDesc = CharScreenX + 16
                BaseYDesc = CharScreenY + 16

                DeltaOffsetX = HeadOffsetX - MostrarNpcDescBaseOffsetX
                DeltaOffsetY = HeadOffsetY - MostrarNpcDescBaseOffsetY

                If MostrarNpcDescCombo = 1 Then
                    PosXDesc = BaseXDesc - (AnchoCentro \ 2) - HeadOffsetX
                ElseIf MostrarNpcDescCombo = 2 Then
                    PosXDesc = BaseXDesc - (AnchoDesc \ 2)
                Else
                    PosXDesc = BaseXDesc - (AnchoCentro \ 2) + DeltaOffsetX
                End If
                If MostrarNpcDescCombo = 1 Then
                    PosYDesc = BaseYDesc - AltoDesc + HeadOffsetY - 32
                ElseIf MostrarNpcDescCombo = 2 Then
                    PosYDesc = (BaseYDesc - 32) - AltoDesc + HeadOffsetY
                Else
                    PosYDesc = BaseYDesc - AltoDesc + HeadOffsetY
                End If

                Text_Render font_list(1), TextoDesc, PosYDesc, PosXDesc, AnchoDesc, AltoDesc + 2, ColorTextoDesc, DT_TOP Or DT_LEFT, True
            End If
        End If
        Call DrawNpcHoverName
134     D3DDevice.EndScene
135     D3DDevice.Present RE, ByVal 0, FrmMain.renderer.hWnd, ByVal 0
136     lFrameLimiter = GetTickCount
138     FramesPerSecCounter = FramesPerSecCounter + 1
140     timerElapsedTime = GetElapsedTime()
142     timerTicksPerFrame = timerElapsedTime * engineBaseSpeed

End Sub

Private Sub DrawNpcHoverName()
        On Error GoTo DrawNpcHoverName_Err

        Dim hoverTileX    As Byte
        Dim hoverTileY    As Byte
        Dim hoverNpcIndex As Integer
        Dim nameLeft      As Long
        Dim nameTop       As Long

100     If Not VerNpcs Then Exit Sub

        'Se recalcula en cada frame: el mapa puede moverse con el mouse quieto
102     Call ConvertCPtoTP(hoverViewX, hoverViewY, hoverTileX, hoverTileY)

104     If hoverTileX < XMinMapSize Or hoverTileX > XMaxMapSize Then Exit Sub
106     If hoverTileY < YMinMapSize Or hoverTileY > YMaxMapSize Then Exit Sub

108     hoverNpcIndex = MapData(hoverTileX, hoverTileY).NpcIndex
110     If hoverNpcIndex <= 0 Then Exit Sub
112     If hoverNpcIndex > UBound(NpcData) Then Exit Sub

        'Centrado en el tile, justo debajo de los pies
114     nameLeft = (hoverViewX \ TilePixelWidth) * TilePixelWidth + (TilePixelWidth - NPC_HOVER_NAME_WIDTH) \ 2
116     nameTop = (hoverViewY \ TilePixelHeight + 1) * TilePixelHeight

118     Call Text_Render_ext(NpcData(hoverNpcIndex).Name & " (" & hoverNpcIndex & ")", nameTop, nameLeft, NPC_HOVER_NAME_WIDTH, NPC_HOVER_NAME_HEIGHT, NPC_HOVER_NAME_COLOR, True, True)

        Exit Sub
DrawNpcHoverName_Err:
120     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.DrawNpcHoverName", Erl)
End Sub

Sub ShowNextFrame()

        On Error GoTo ShowNextFrame_Err

100     Call RenderScreen(UserPos.X - AddtoUserPos.X, UserPos.Y - AddtoUserPos.Y, 0, 0)
        Exit Sub
ShowNextFrame_Err:
102     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.ShowNextFrame", Erl)

104     Resume Next

End Sub

Private Sub UpdateObjectGhost()
        On Error GoTo UpdateObjectGhost_Err

        Dim objectIndex As Long
        Dim colorIndex  As Long

100     drawObjectGhost = False

102     If Not MapaCargado Then Exit Sub
104     If MovingObjIndex > 0 Then
105         objectIndex = MovingObjIndex
        ElseIf FrmMain.cInsertarFunc(OBJECT_FUNC_INDEX).value = True Then
106         objectIndex = Val(FrmMain.cNumFunc(OBJECT_FUNC_INDEX).Text)
        Else
107         Exit Sub
        End If

108     If objectIndex < 1 Or objectIndex > NumOBJs Then Exit Sub
110     If ObjData(objectIndex).grhindex <= 0 Then Exit Sub

112     If objectGhostGrh.grhindex <> ObjData(objectIndex).grhindex Then
114         Call InitGrh(objectGhostGrh, ObjData(objectIndex).grhindex)

116         For colorIndex = 0 To 3
118             objectGhostColors(colorIndex) = D3DColorARGB(OBJECT_GHOST_ALPHA, COLOR_CHANNEL_MAX, COLOR_CHANNEL_MAX, COLOR_CHANNEL_MAX)
120         Next colorIndex
        End If

122     objectGhostTileX = FrmMain.tX
124     objectGhostTileY = FrmMain.tY
126     drawObjectGhost = True

        Exit Sub
UpdateObjectGhost_Err:
128     drawObjectGhost = False
130     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.UpdateObjectGhost", Erl)

132     Resume Next
End Sub

Private Sub UpdateNpcGhost()
        On Error GoTo UpdateNpcGhost_Err

        Dim npcIndex  As Long
        Dim bodyIndex As Long
        Dim headIndex As Long
        Dim heading   As Long

100     drawNpcGhost = False

102     If Not MapaCargado Then Exit Sub
104     If MovingNpcIndex > 0 Then
105         npcIndex = MovingNpcIndex
        ElseIf FrmMain.cInsertarFunc(NPC_FUNC_INDEX).Value = True Then
106         npcIndex = Val(FrmMain.cNumFunc(NPC_FUNC_INDEX).Text)
        Else
107         Exit Sub
        End If
108     If npcIndex < 1 Or npcIndex > NumNPCs Then Exit Sub

110     If npcIndex <> npcGhostIndex Then
112         heading = NpcData(npcIndex).heading
114         bodyIndex = ObtenerBodyNpcVisual(npcIndex)
116         headIndex = NpcData(npcIndex).head

118         If heading < 1 Then Exit Sub
120         If bodyIndex < 1 Or bodyIndex > UBound(BodyData) Then Exit Sub
122         If BodyData(bodyIndex).Walk(heading).grhindex = 0 Then Exit Sub

124         Call InitGrh(npcGhostBody, BodyData(bodyIndex).Walk(heading).grhindex)
126         npcGhostBodyOffsetX = BodyData(bodyIndex).BodyOffset.X
128         npcGhostBodyOffsetY = BodyData(bodyIndex).BodyOffset.y
130         npcGhostHeadOffsetX = BodyData(bodyIndex).HeadOffset.X
132         npcGhostHeadOffsetY = BodyData(bodyIndex).HeadOffset.y

134         npcGhostHead.grhindex = 0
136         If headIndex > 0 And headIndex <= UBound(HeadData) Then
138             If HeadData(headIndex).head(heading).grhindex <> 0 Then Call InitGrh(npcGhostHead, HeadData(headIndex).head(heading).grhindex)
            End If

140         npcGhostIndex = npcIndex
        End If

142     If objectGhostColors(0) = 0 Then Call InitGhostColors

144     npcGhostTileX = FrmMain.tX
146     npcGhostTileY = FrmMain.tY
148     drawNpcGhost = True

        Exit Sub
UpdateNpcGhost_Err:
150     drawNpcGhost = False
152     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.UpdateNpcGhost", Erl)

154     Resume Next

End Sub

Private Sub InitGhostColors()

        Dim colorIndex As Long

100     For colorIndex = 0 To 3
102         objectGhostColors(colorIndex) = D3DColorARGB(OBJECT_GHOST_ALPHA, COLOR_CHANNEL_MAX, COLOR_CHANNEL_MAX, COLOR_CHANNEL_MAX)
104     Next colorIndex

End Sub

Private Sub UpdateParticleGhost()

        On Error GoTo UpdateParticleGhost_Err

        Dim particleIndex As Long
        Dim tileX         As Integer
        Dim tileY         As Integer

100     If Not MapaCargado Then
102         Call RemoveParticleGhost
            Exit Sub
        End If

104     If FrmMain.insertarParticula.Value = False Then
106         Call RemoveParticleGhost
            Exit Sub
        End If

108     particleIndex = Val(FrmMain.numerodeparticula.Text)

110     If particleIndex < 1 Or particleIndex > ParticulasTotales Then
112         Call RemoveParticleGhost
            Exit Sub
        End If

114     tileX = FrmMain.tX
116     tileY = FrmMain.tY

118     If tileX < XMinMapSize Or tileX > XMaxMapSize Or tileY < YMinMapSize Or tileY > YMaxMapSize Then
120         Call RemoveParticleGhost
            Exit Sub
        End If

        ' Mismo tile y misma particula: el fantasma sigue donde esta
122     If particleGhostGroup <> 0 And particleIndex = particleGhostIndex And tileX = particleGhostTileX And tileY = particleGhostTileY Then
124         If IsParticleGhostAlive() Then Exit Sub
        End If

126     Call RemoveParticleGhost

        ' No se muestra sobre tiles que ya tienen particula
128     If MapData(tileX, tileY).particle_group <> 0 Then Exit Sub

130     particleGhostGroup = General_Particle_Create(particleIndex, tileX, tileY)
132     If particleGhostGroup = 0 Then Exit Sub

134     particle_group_list(particleGhostGroup).id = PARTICLE_GHOST_ID
136     particleGhostIndex = particleIndex
138     particleGhostTileX = tileX
140     particleGhostTileY = tileY

        Exit Sub
UpdateParticleGhost_Err:
142     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.UpdateParticleGhost", Erl)

144     Resume Next

End Sub

Private Function IsParticleGhostAlive() As Boolean
        On Error GoTo IsParticleGhostAlive_Err

100     If particleGhostGroup = 0 Then Exit Function
102     If Not Particle_Group_Check(particleGhostGroup) Then Exit Function
104     IsParticleGhostAlive = (particle_group_list(particleGhostGroup).id = PARTICLE_GHOST_ID)

        Exit Function
IsParticleGhostAlive_Err:
106     IsParticleGhostAlive = False

End Function

Public Sub RemoveParticleGhost()
        On Error GoTo RemoveParticleGhost_Err

100     If IsParticleGhostAlive() Then Call Particle_Group_Remove(particleGhostGroup)

102     particleGhostGroup = 0
104     particleGhostIndex = 0

        Exit Sub
RemoveParticleGhost_Err:
106     particleGhostGroup = 0
108     particleGhostIndex = 0
110     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.RemoveParticleGhost", Erl)

112     Resume Next

End Sub

Private Sub UpdatePasteGhost()

        On Error GoTo UpdatePasteGhost_Err

100     pasteGhostActive = False
102     If Not PasteModeActive Then Exit Sub

104     pasteGhostWidth = SeleccionAncho
106     pasteGhostHeight = SeleccionAlto
108     If pasteGhostWidth < 1 Or pasteGhostHeight < 1 Then Exit Sub

110     pasteGhostTileX = FrmMain.tX
112     pasteGhostTileY = FrmMain.tY
114     pasteGhostLayerMask = GetPasteLayerMask()
116     pasteGhostIncludeObjects = PasteIncludesObjects()

118     If objectGhostColors(0) = 0 Then Call InitGhostColors
120     pasteGhostActive = True

        Exit Sub
UpdatePasteGhost_Err:
122     pasteGhostActive = False
124     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.UpdatePasteGhost", Erl)

End Sub

Private Sub DrawPasteGhostTile(ByVal mapX As Integer, ByVal mapY As Integer, ByVal screenX As Integer, ByVal screenY As Integer)

        On Error GoTo DrawPasteGhostTile_Err

        Dim offsetX    As Integer
        Dim offsetY    As Integer
        Dim layerIndex As Integer

100     offsetX = mapX - pasteGhostTileX
102     offsetY = mapY - pasteGhostTileY
104     If offsetX < 0 Or offsetY < 0 Or offsetX >= pasteGhostWidth Or offsetY >= pasteGhostHeight Then Exit Sub

106     Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, D3DTOP_MODULATE)

108     For layerIndex = 1 To MAP_LAYER_COUNT
110         If (pasteGhostLayerMask And (2 ^ (layerIndex - 1))) <> 0 Then
112             If IsGrhDrawable(SeleccionMap(offsetX, offsetY).Graphic(layerIndex).grhIndex) Then
114                 Call Draw_Grh(SeleccionMap(offsetX, offsetY).Graphic(layerIndex), screenX, screenY, 1, 1, objectGhostColors, False, mapX, mapY)
                End If
            End If
116     Next layerIndex

118     If pasteGhostIncludeObjects Then
120         If SeleccionMap(offsetX, offsetY).objInfo.objindex <> 0 Then
122             If IsGrhDrawable(SeleccionMap(offsetX, offsetY).objGrh.grhIndex) Then
124                 Call Draw_Grh(SeleccionMap(offsetX, offsetY).objGrh, screenX, screenY, 1, 1, objectGhostColors, False, mapX, mapY)
                End If
            End If
        End If

126     Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, D3DTOP_SELECTARG1)

        Exit Sub
DrawPasteGhostTile_Err:
128     Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, D3DTOP_SELECTARG1)
130     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.DrawPasteGhostTile", Erl)

End Sub

Private Function IsGrhDrawable(ByVal grhIndex As Long) As Boolean

100     If grhIndex <= 0 Then Exit Function
102     If grhIndex > UBound(GrhData) Then Exit Function
104     IsGrhDrawable = (GrhData(grhIndex).NumFrames > 0)

End Function

Sub RenderScreen(ByVal TileX As Integer, ByVal TileY As Integer, ByVal PixelOffsetX As Integer, ByVal PixelOffsetY As Integer)
        On Error GoTo RenderScreen_Err

        Dim Y                As Integer     'Keeps track of where on map we are

        Dim X                As Integer     'Keeps track of where on map we are

        Dim bCapa            As Byte

        Dim Sobre            As Long

        Dim screenminY       As Integer  'Start Y pos on current screen

        Dim screenmaxY       As Integer  'End Y pos on current screen

        Dim screenminX       As Integer  'Start X pos on current screen

        Dim screenmaxX       As Integer  'End X pos on current screen

        Dim miny             As Integer  'Start Y pos on current map

        Dim maxy             As Integer  'End Y pos on current map

        Dim minx             As Integer  'Start X pos on current map

        Dim maxx             As Integer  'End X pos on current map

        Dim ScreenX          As Integer  'Keeps track of where to place tile on screen

        Dim ScreenY          As Integer  'Keeps track of where to place tile on screen

        Dim minXOffset       As Integer

        Dim minYOffset       As Integer

        Dim PixelOffsetXTemp As Integer 'For centering grhs

        Dim PixelOffsetYTemp As Integer 'For centering grhs

        Dim CurrentGrhIndex  As Long

        Dim offx             As Integer

        Dim offy             As Integer

        Dim Grh              As Grh

        Dim TempChar         As char

        Dim i                As Integer

        'Figure out Ends and Starts of screen
100     screenminY = TileY - HalfWindowTileHeight
102     screenmaxY = TileY + HalfWindowTileHeight
104     screenminX = TileX - HalfWindowTileWidth
106     screenmaxX = TileX + HalfWindowTileWidth
108     miny = screenminY - TileBufferSize
110     maxy = screenmaxY + TileBufferSize
112     minx = screenminX - TileBufferSize
114     maxx = screenmaxX + TileBufferSize

        'Make sure mins and maxs are allways in map bounds
        '******************************************************
        'Ultima modificacion 08/05/2020 por ReyarB
        '******************************************************
116     If miny < XMinMapSize Then
118         minYOffset = YMinMapSize - miny
120         miny = YMinMapSize

        End If

122     If maxy > YMaxMapSize Then maxy = YMaxMapSize
124     If minx < XMinMapSize Then
126         minXOffset = XMinMapSize - minx
128         minx = XMinMapSize

        End If

130     If maxx > XMaxMapSize Then maxx = XMaxMapSize

        'If we can, we render around the view area to make it smoother ver ReyarB
132     If screenminY > YMinMapSize Then
134         screenminY = screenminY - 1
        Else
136         screenminY = screenminY - 1

            'ScreenY = 1
        End If

138     If screenmaxY < YMaxMapSize Then screenmaxY = screenmaxY + 1
140     If screenminX > XMinMapSize Then
142         screenminX = screenminX - 1
        Else
144         screenminX = screenminX - 1

            'ScreenX = 1
        End If

146     If screenmaxX < XMaxMapSize Then screenmaxX = screenmaxX + 1
148     If Val(FrmMain.cCapas.Text) >= 1 And Val(FrmMain.cCapas.Text) <= MAP_LAYER_COUNT Then
150         bCapa = Val(FrmMain.cCapas.Text)
        Else
152         bCapa = 1

        End If

154     GenerarVista 'Loopzer

156     If screenmaxX > 100 Then screenmaxX = 100
158     If screenminX < XMinMapSize Then
160         ScreenX = XMinMapSize - screenminX
162         screenminX = XMinMapSize

        End If

164     If screenminY < YMinMapSize Then
166         ScreenY = YMinMapSize - screenminY
168         screenminY = YMinMapSize

        End If

        'Draw floor layer
170     For Y = screenminY To screenmaxY
172         For X = screenminX To screenmaxX

                'Layer 1 **********************************
174             If VerCapa1 Then
176                 Call Draw_Grh(MapData(X, Y).Graphic(1), (ScreenX - 1) * 32 + PixelOffsetX, (ScreenY - 1) * 32 + PixelOffsetY, 0, 1, MapData(X, Y).light_value, False, X, Y)

                End If

                'Layer 2  **********************************
                '******************************************
178             ScreenX = ScreenX + 1

180             If X > 100 Then Exit For
182         Next X

            'Reset ScreenX to original value and increment ScreenY
184         ScreenX = ScreenX - X + screenminX
186         ScreenY = ScreenY + 1

188         If Y > 99 Then Exit For
190     Next Y

        'Layer 2: pasada completa antes de la capa 3, igual que el cliente
        If VerCapa2 Then Call RenderLayer2Pass(minx, maxx, miny, maxy, minXOffset, minYOffset, PixelOffsetX, PixelOffsetY)

192     ScreenY = minYOffset - TileBufferSize
9300    Call UpdateObjectGhost
9301    Call UpdateNpcGhost
9303    Call UpdateParticleGhost
9305    drawInfoTile = False
9307    Call UpdatePasteGhost

194     For Y = miny To maxy
196         ScreenX = minXOffset - TileBufferSize

198         For X = minx To maxx
200             PixelOffsetXTemp = ScreenX * 32 + PixelOffsetX
202             PixelOffsetYTemp = ScreenY * 32 + PixelOffsetY

204             With MapData(X, Y)

                    'Layer 3 (costas/puentes sobre la capa 2) ********
206                 If .Graphic(3).grhindex <> 0 And VerCapa3 Then
208                     Call Draw_Grh(.Graphic(3), PixelOffsetXTemp, PixelOffsetYTemp, 1, 1, .light_value, False, X, Y)
                    End If
                    
                    'If MapData(X, y).Graphic(6).grhindex <> 1 Then
                    '    Call Draw_Grh(MapData(X, y).Graphic(6), (ScreenX - 1) * 32 + PixelOffsetX, (ScreenY - 1) * 32 + PixelOffsetY, 0, 1, MapData(X, y).light_value, False, X, y)
                    'End If
                    
9302                If drawObjectGhost Then
9304                    If X = objectGhostTileX And y = objectGhostTileY Then
9306                        Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, D3DTOP_MODULATE)
9308                        Call Draw_Grh(objectGhostGrh, PixelOffsetXTemp, PixelOffsetYTemp, 1, 1, objectGhostColors, False, X, y)
9310                        Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, D3DTOP_SELECTARG1)
                        End If
                    End If

9324                If X = InfoTileX And y = InfoTileY Then
9326                    infoTileScreenX = PixelOffsetXTemp
9328                    infoTileScreenY = PixelOffsetYTemp
9330                    drawInfoTile = True
                    End If

9332                If pasteGhostActive Then Call DrawPasteGhostTile(X, Y, PixelOffsetXTemp, PixelOffsetYTemp)

9312                If drawNpcGhost Then
9314                    If X = npcGhostTileX And y = npcGhostTileY Then
9316                        Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, D3DTOP_MODULATE)
9318                        Call Draw_Grh(npcGhostBody, PixelOffsetXTemp + npcGhostBodyOffsetX, PixelOffsetYTemp + npcGhostBodyOffsetY, 1, 1, objectGhostColors, False, X, y)
9320                        If npcGhostHead.grhindex <> 0 Then Call Draw_Grh(npcGhostHead, PixelOffsetXTemp + npcGhostBodyOffsetX + npcGhostHeadOffsetX, PixelOffsetYTemp + npcGhostBodyOffsetY + npcGhostHeadOffsetY, 1, 0, objectGhostColors, False, X, y)
9322                        Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, D3DTOP_SELECTARG1)
                        End If
                    End If

                    '***********************************************
                    'If MapData(X, Y).Graphic(7).grhindex <> 1 Then
                    'Call Draw_Grh(MapData(X, Y).Graphic(7), _
                     (ScreenX - 1) * 32 + PixelOffsetX, _
                     (ScreenY - 1) * 32 + PixelOffsetY, _
                     0, 1, MapData(X, Y).light_value, False, X, Y)

                    ' End If
                    '************************************************
                End With

214             ScreenX = ScreenX + 1
216         Next X

218         ScreenY = ScreenY + 1
220     Next Y

222     ScreenY = minYOffset - TileBufferSize

224     For Y = miny To maxy
226         ScreenX = minXOffset - TileBufferSize

228         For X = minx To maxx
230             PixelOffsetXTemp = ScreenX * 32 + PixelOffsetX
232             PixelOffsetYTemp = ScreenY * 32 + PixelOffsetY

                'Re-draw capa 2 para cubrir diagonales del personaje/NPC
234             If VerCapa2 And VerNpcs Then
236                 If MapData(X, Y).Graphic(2).grhindex <> 0 Then
238                     If ShouldRenderOverDiagonalChar(X, Y, 4) Then
240                         Call Draw_Grh(MapData(X, Y).Graphic(2), PixelOffsetXTemp, PixelOffsetYTemp, 1, 1, MapData(X, Y).light_value, False, X, Y)
                        End If
                    End If
                End If

242             ScreenX = ScreenX + 1
244         Next X

246         ScreenY = ScreenY + 1
248     Next Y

250     ScreenY = minYOffset - 5
252     ScreenY = minYOffset - TileBufferSize

254     For Y = miny To maxy
256         ScreenX = minXOffset - TileBufferSize

258         For X = minx To maxx
260             PixelOffsetXTemp = ScreenX * 32 + PixelOffsetX
262             PixelOffsetYTemp = ScreenY * 32 + PixelOffsetY

                'Object Layer (por fila, para respetar la profundidad con los personajes) ****
210             If MapData(X, Y).objInfo.ObjIndex <> 0 And VerObjetos Then
212                 Call Draw_Grh(MapData(X, Y).objGrh, PixelOffsetXTemp, PixelOffsetYTemp, 1, 1, MapData(X, Y).light_value, , X, Y)
                End If

                'Layer 4 (arboles/paredes) ***********************
264             If MapData(X, Y).Graphic(4).grhindex <> 0 And VerCapa4 Then
266                 Call Draw_Grh(MapData(X, Y).Graphic(4), PixelOffsetXTemp, PixelOffsetYTemp, 1, 1, MapData(X, Y).light_value, , X, Y)
                End If

268             ScreenX = ScreenX + 1
270         Next X

308         ScreenX = minXOffset - TileBufferSize

310         For X = minx To maxx
312             PixelOffsetXTemp = ScreenX * 32 + PixelOffsetX
314             PixelOffsetYTemp = ScreenY * 32 + PixelOffsetY

                'Char layer (misma fila, delante de la capa 4 de esa fila) ****
316             If MapData(X, Y).CharIndex <> 0 And VerNpcs Then
318                 Call Char_Render(MapData(X, Y).CharIndex, PixelOffsetXTemp, PixelOffsetYTemp, X, Y)
                End If

320             ScreenX = ScreenX + 1
322         Next X

272         screenY = screenY + 1
274     Next Y

327     If VerLuces Then Call RenderFloorLightGlows(minX, maxX, minY, maxY, (minXOffset - TileBufferSize) * 32 + PixelOffsetX, (minYOffset - TileBufferSize) * 32 + PixelOffsetY)

328     ScreenY = minYOffset - TileBufferSize

330     For Y = miny To maxy
332         ScreenX = minXOffset - TileBufferSize

334         For X = minx To maxx
336             PixelOffsetXTemp = ScreenX * 32 + PixelOffsetX
338             PixelOffsetYTemp = ScreenY * 32 + PixelOffsetY

340             If MapData(X, Y).particle_group > 0 And VerParticulas Then
342                 If Particle_Group_Check(MapData(X, Y).particle_group) Then
344                     Call Particle_Group_Render(MapData(X, Y).particle_group, ScreenX * 32 + PixelOffsetX + 15, ScreenY * 32 + PixelOffsetY + 15)
                    Else
346                     MapData(X, Y).particle_group = 0
                    End If

                End If

348             ScreenX = ScreenX + 1
350         Next X

352         ScreenY = ScreenY + 1
354     Next Y

356     ScreenY = minYOffset - 5

        Dim TmpRGB(3) As Long

        TmpRGB(0) = D3DColorARGB(255, 255, 255, 255)
        TmpRGB(1) = TmpRGB(0)
        TmpRGB(2) = TmpRGB(0)
        TmpRGB(3) = TmpRGB(0)

        Dim HeadingIt As Byte

        Dim showLightMark    As Boolean
        Dim showParticleMark As Boolean

        ScreenY = minYOffset - TileBufferSize

        For Y = miny To maxy
            ScreenX = minXOffset - TileBufferSize

            For X = minx To maxx
                PixelOffsetXTemp = ScreenX * 32 + PixelOffsetX
                PixelOffsetYTemp = ScreenY * 32 + PixelOffsetY

                'Layer 5 (techos) ********************************
                If MapData(X, Y).Graphic(5).grhindex <> 0 And VerCapa5 Then
                    Call Draw_Grh(MapData(X, Y).Graphic(5), ScreenX * 32 + PixelOffsetX, ScreenY * 32 + PixelOffsetY, 1, 1, MapData(X, Y).light_value, AlphaTecho, X, Y)
                End If

                '************************************************
                If MapData(X, Y).TileExit.Map <> 0 And VerTranslados Then
                    Grh.grhindex = 3
                    Grh.FrameCounter = 1
                    Grh.Started = 0
                    Call Draw_Grh(Grh, PixelOffsetXTemp, PixelOffsetYTemp, 1, 1, TmpRGB(), True, X, Y)

                End If

                Dim showObjectMark  As Boolean
                Dim showTriggerMark As Boolean
                Dim triggerText     As String
                Dim markSlot        As Long

                showObjectMark = (VerObjetos And (MapData(X, Y).objInfo.ObjIndex <> 0))
                showTriggerMark = (VerTriggers And (MapData(X, Y).Trigger <> 0))
                showLightMark = False
                showParticleMark = False

                If VerMarcasLuces Then showLightMark = TileHasLight(X, Y)
                If VerMarcasParticulas Then showParticleMark = (MapData(X, Y).particle_Index > 0 Or MapData(X, Y).particle_group > 0)

                If showObjectMark Or showTriggerMark Or showLightMark Or showParticleMark Then
                    markSlot = 0

                    If showObjectMark Then Call RenderTileMark("O", OBJECT_MARK_COLOR, PixelOffsetXTemp, PixelOffsetYTemp, markSlot)
                    If showLightMark Then Call RenderTileMark("L", LIGHT_MARK_COLOR, PixelOffsetXTemp, PixelOffsetYTemp, markSlot)
                    If showParticleMark Then Call RenderTileMark("P", PARTICLE_MARK_COLOR, PixelOffsetXTemp, PixelOffsetYTemp, markSlot)

                    If showTriggerMark Then
                        triggerText = CStr(MapData(X, Y).Trigger)
                        Call RenderTileMark(triggerText, TRIGGER_MARK_COLOR, PixelOffsetXTemp, PixelOffsetYTemp, markSlot)
                    End If
                End If

                If Seleccionando Then
                   If X >= SeleccionIX And Y >= SeleccionIY Then
                        If X <= SeleccionFX And Y <= SeleccionFY Then
                            Engine_Draw_Box PixelOffsetXTemp, PixelOffsetYTemp, 30, 30, D3DColorARGB(75, 0, 200, 100)

                        End If

                    End If

                End If

                For i = 1 To NumZonas

                    If Zonas(i).Mapa = MapaActual Then
                        If (Zonas(i).X1 <= X And Zonas(i).X2 >= X) And (Zonas(i).Y1 <= Y And Zonas(i).Y2 >= Y) Then
                            Call Draw_GrhIndex(15798, ScreenX * 32, ScreenY * 32)

                        End If

                    End If

                Next i

               ScreenX = ScreenX + 1
            Next X

           ScreenY = ScreenY + 1
        Next Y

        If VerBlockeados Then
            ScreenY = minYOffset - TileBufferSize

            For Y = miny To maxy
                ScreenX = minXOffset - TileBufferSize

                For X = minx To maxx
                    PixelOffsetXTemp = ScreenX * 32 + PixelOffsetX
                    PixelOffsetYTemp = ScreenY * 32 + PixelOffsetY
                    HeadingIt = 1

                    If MapData(X, Y).Blocked > 0 Then
                        For i = 1 To 4 ' Headings

                            If (MapData(X, Y).Blocked And HeadingIt) <> 0 Then
                                Grh.grhindex = 1150 + i
                                Grh.FrameCounter = 1
                                Grh.Started = 0
                                Call Draw_Grh(Grh, PixelOffsetXTemp, PixelOffsetYTemp, 1, 1, TmpRGB(), False, X, Y)

                            End If

                            HeadingIt = HeadingIt * 2
                        Next i

                    End If

                    ScreenX = ScreenX + 1
                Next X

                ScreenY = ScreenY + 1
            Next Y

        End If

        If FrmMain.cSeleccionarSuperficie.value = True Then

            Dim mGrh As Grh

            Dim aux  As Long

            Dim dy   As Integer

            Dim dX   As Integer

358         If frmConfigSup.DespMosaic.value = vbChecked Then
360             dy = Val(frmConfigSup.DMLargo.Text)
362             dX = Val(frmConfigSup.DMAncho.Text)
            Else
364             dy = 0
366             dX = 0

            End If

368         If frmConfigSup.mAncho.Text = "0" Then frmConfigSup.mAncho.Text = "1"
370         If frmConfigSup.mLargo.Text = "0" Then frmConfigSup.mLargo.Text = "1"
372         If FrmMain.mnuAutoCompletarSuperficies.Checked = False Then
374             aux = Val(FrmMain.cGrh.Text) + (((SobreY + dy) Mod frmConfigSup.mLargo.Text) * frmConfigSup.mAncho.Text) + ((SobreX + dX) Mod frmConfigSup.mAncho.Text)
376             mGrh.grhindex = aux
378             InitGrh mGrh, aux
380             Call Draw_Grh(mGrh, (SobreX - UserPos.X + 18) * 32 + PixelOffsetX, (SobreY - UserPos.Y + 13) * 32 + PixelOffsetY, 1, 1, MapData(1, 1).light_value, 0, X, Y)
            Else

382             For X = 1 To frmConfigSup.mAncho.Text
384                 For Y = 1 To frmConfigSup.mLargo.Text
386                     aux = Val(FrmMain.cGrh.Text) + (Y - 1) * frmConfigSup.mAncho.Text + X - 1
388                     mGrh.grhindex = aux
390                     InitGrh mGrh, aux
392                     Call Draw_Grh(mGrh, (SobreX - UserPos.X + 18 + X - 1) * 32 + PixelOffsetX, (SobreY - UserPos.Y + 13 + Y - 1) * 32 + PixelOffsetY, 1, 1, MapData(1, _
                                1).light_value, 0, X, Y)
394                 Next Y
396             Next X

            End If

        End If

398     ScreenY = minYOffset - 5
400     TmpRGB(0) = D3DColorARGB(254, 128, 128, 128)
402     TmpRGB(1) = D3DColorARGB(255, 128, 128, 128)
404     TmpRGB(2) = D3DColorARGB(255, 128, 128, 128)
406     TmpRGB(3) = D3DColorARGB(255, 128, 128, 128)

408     If VerGrilla Then

            Dim A As Byte

            Dim b As Byte

410         For A = 0 To 35
412             For b = 0 To 26
414                 Call Draw_GrhIndex(2, 32 * A, 32 * b)
                    '
                    'Engine_Draw_Box 32 * A, 32 * b, 30, 30, D3DColorARGB(10, 255, 255, 255)
416             Next b
418         Next A

        End If

420     If VerMarco Then
422         Call Draw_GrhIndex(2476, 212, 128)

        End If

        Exit Sub
RenderScreen_Err:
424     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.RenderScreen", Erl)

426     Resume Next

End Sub


Private Sub RenderLayer2Pass(ByVal minTileX As Integer, ByVal maxTileX As Integer, ByVal minTileY As Integer, ByVal maxTileY As Integer, ByVal minXOffset As Integer, ByVal minYOffset As Integer, ByVal PixelOffsetX As Integer, ByVal PixelOffsetY As Integer)

        On Error GoTo RenderLayer2Pass_Err

        Dim tileX   As Integer
        Dim tileY   As Integer
        Dim screenX As Integer
        Dim screenY As Integer

100     screenY = minYOffset - TileBufferSize

102     For tileY = minTileY To maxTileY
104         screenX = minXOffset - TileBufferSize

106         For tileX = minTileX To maxTileX
108             If MapData(tileX, tileY).Graphic(2).grhindex <> 0 Then
110                 Call Draw_Grh(MapData(tileX, tileY).Graphic(2), screenX * 32 + PixelOffsetX, screenY * 32 + PixelOffsetY, 1, 1, MapData(tileX, tileY).light_value, False, tileX, tileY)
                End If

112             screenX = screenX + 1
114         Next tileX

116         screenY = screenY + 1
118     Next tileY

        Exit Sub

RenderLayer2Pass_Err:
120     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.RenderLayer2Pass", Erl)
122     Resume Next

End Sub

Private Sub DrawBox(ByVal X As Long, ByVal Y As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal color As Long)

        Dim Lines(7) As TLVERTEX

100     If X < 0 Then X = -1
102     If Y < 0 Then Y = -1
104     If X > 2000 Or Y > 2000 Then Exit Sub
106     If X2 > 2000 Then X2 = 2000
108     If Y2 > 2000 Then Y2 = 2000
110     Lines(0) = Geometry_Create_TLVertex(X, Y, 0, 1, color, 0, 0, 0)
112     Lines(1) = Geometry_Create_TLVertex(X2, Y, 0, 1, color, 0, 0, 0)
114     Lines(2) = Geometry_Create_TLVertex(X2, Y, 0, 1, color, 0, 0, 0)
116     Lines(3) = Geometry_Create_TLVertex(X2, Y2, 0, 1, color, 0, 0, 0)
118     Lines(4) = Geometry_Create_TLVertex(X2, Y2, 0, 1, color, 0, 0, 0)
120     Lines(5) = Geometry_Create_TLVertex(X, Y2, 0, 1, color, 0, 0, 0)
122     Lines(6) = Geometry_Create_TLVertex(X, Y2, 0, 1, color, 0, 0, 0)
124     Lines(7) = Geometry_Create_TLVertex(X, Y, 0, 1, color, 0, 0, 0)
126     D3DDevice.SetTexture 0, Nothing
128     D3DDevice.DrawPrimitiveUP D3DPT_LINELIST, 4, Lines(0), Len(Lines(0))

End Sub

Private Function Convert_Tile_To_View_X(ByVal X As Integer) As Integer

        '**************************************************************
        'Author: Aaron Perkins - Modified by Juan Martín Sotuyo Dodero
        'Last Modify Date: 10/07/2002
        'Convert tile position into position in view area
        '**************************************************************
        'If engine_windowed Then
        On Error GoTo Convert_Tile_To_View_X_Err

100     Convert_Tile_To_View_X = ((X - 1) * 32)
        ' Else
        '  Convert_Tile_To_View_X = view_screen_left + ((x - 1) * base_tile_size)
        '  End If
        Exit Function
Convert_Tile_To_View_X_Err:
102     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Convert_Tile_To_View_X", Erl)

104     Resume Next

End Function

Private Function Convert_Tile_To_View_Y(ByVal Y As Integer) As Integer

        '**************************************************************
        'Author: Aaron Perkins - Modified by Juan Martín Sotuyo Dodero
        'Last Modify Date: 10/07/2002
        'Convert tile position into position in view area
        '**************************************************************
        ' If engine_windowed Then
        On Error GoTo Convert_Tile_To_View_Y_Err

100     Convert_Tile_To_View_Y = ((Y - 1) * 32)
        'Else
        '   Convert_Tile_To_View_Y = view_screen_top + ((y - 1) * base_tile_size)
        'End If
        Exit Function
Convert_Tile_To_View_Y_Err:
102     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Convert_Tile_To_View_Y", Erl)

104     Resume Next

End Function

Private Function Geometry_Create_TLVertex(ByVal X As Single, _
                                          ByVal Y As Single, _
                                          ByVal z As Single, _
                                          ByVal rhw As Single, _
                                          ByVal color As Long, _
                                          ByVal Specular As Long, _
                                          tu As Single, _
                                          ByVal tv As Single) As TLVERTEX

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        '**************************************************************
        On Error GoTo Geometry_Create_TLVertex_Err

100     Geometry_Create_TLVertex.X = X
102     Geometry_Create_TLVertex.Y = Y
104     Geometry_Create_TLVertex.z = z
106     Geometry_Create_TLVertex.rhw = rhw
108     Geometry_Create_TLVertex.color = color
110     Geometry_Create_TLVertex.Specular = Specular
112     Geometry_Create_TLVertex.tu = tu
114     Geometry_Create_TLVertex.tv = tv
        Exit Function
Geometry_Create_TLVertex_Err:
116     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Geometry_Create_TLVertex", Erl)

118     Resume Next

End Function

Private Function Geometry_Create_TLVertex2(X As Single, _
                                           Y As Single, _
                                           z As Single, _
                                           rhw As Single, _
                                           color As Long, _
                                           Specular As Long, _
                                           tu1 As Single, _
                                           tv1 As Single, _
                                           tu2 As Single, _
                                           tv2 As Single) As TLVERTEX2

        'mz
        On Error GoTo Geometry_Create_TLVertex2_Err

100     Geometry_Create_TLVertex2.X = X
102     Geometry_Create_TLVertex2.Y = Y
104     Geometry_Create_TLVertex2.z = z
106     Geometry_Create_TLVertex2.rhw = rhw
108     Geometry_Create_TLVertex2.color = color
110     Geometry_Create_TLVertex2.Specular = Specular
112     Geometry_Create_TLVertex2.tu1 = tu1
114     Geometry_Create_TLVertex2.tv1 = tv1
116     Geometry_Create_TLVertex2.tu2 = tu2
118     Geometry_Create_TLVertex2.tv2 = tv2
        Exit Function
Geometry_Create_TLVertex2_Err:
120     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Geometry_Create_TLVertex2", Erl)

122     Resume Next

End Function

Private Sub Geometry_Create_Box(ByRef verts() As TLVERTEX, _
                                ByRef dest As RECT, _
                                ByRef src As RECT, _
                                ByRef rgb_list() As Long, _
                                Optional ByRef Textures_Width As Long, _
                                Optional ByRef Textures_Height As Long, _
                                Optional ByVal angle As Single)

        '**************************************************************
        'Author: Aaron Perkins
        'Modified by Juan Martín Sotuyo Dodero
        'Last Modify Date: 11/17/2002
        '
        ' * v1      * v3
        ' |\        |
        ' |  \      |
        ' |    \    |
        ' |      \  |
        ' |        \|
        ' * v0      * v2
        '**************************************************************
        On Error GoTo Geometry_Create_Box_Err

        Dim x_center    As Single

        Dim y_center    As Single

        Dim radius      As Single

        Dim x_Cor       As Single

        Dim y_Cor       As Single

        Dim left_point  As Single

        Dim right_point As Single

        Dim temp        As Single

100     If angle > 0 Then
            'Center coordinates on screen of the square
102         x_center = dest.Left + (dest.Right - dest.Left) / 2
104         y_center = dest.top + (dest.Bottom - dest.top) / 2
            'Calculate radius
106         radius = Sqr((dest.Right - x_center) ^ 2 + (dest.Bottom - y_center) ^ 2)
            'Calculate left and right points
108         temp = (dest.Right - x_center) / radius
110         right_point = Atn(temp / Sqr(-temp * temp + 1))
112         left_point = PI - right_point

        End If

        'Calculate screen coordinates of sprite, and only rotate if necessary
114     If angle = 0 Then
116         x_Cor = dest.Left
118         y_Cor = dest.Bottom
        Else
120         x_Cor = x_center + Cos(-left_point - angle) * radius
122         y_Cor = y_center - Sin(-left_point - angle) * radius

        End If

        '0 - Bottom left vertex
124     If Textures_Width And Textures_Height Then
126         verts(0) = Geometry_Create_TLVertex(x_Cor, y_Cor, 0, 1, rgb_list(0), 0, src.Left / Textures_Width, (src.Bottom + 1) / Textures_Height)
        Else
128         verts(0) = Geometry_Create_TLVertex(x_Cor, y_Cor, 0, 1, rgb_list(0), 0, 0, 0)

        End If

        'Calculate screen coordinates of sprite, and only rotate if necessary
130     If angle = 0 Then
132         x_Cor = dest.Left
134         y_Cor = dest.top
        Else
136         x_Cor = x_center + Cos(left_point - angle) * radius
138         y_Cor = y_center - Sin(left_point - angle) * radius

        End If

        '1 - Top left vertex
140     If Textures_Width And Textures_Height Then
142         verts(1) = Geometry_Create_TLVertex(x_Cor, y_Cor, 0, 1, rgb_list(1), 0, src.Left / Textures_Width, src.top / Textures_Height)
        Else
144         verts(1) = Geometry_Create_TLVertex(x_Cor, y_Cor, 0, 1, rgb_list(1), 0, 0, 1)

        End If

        'Calculate screen coordinates of sprite, and only rotate if necessary
146     If angle = 0 Then
148         x_Cor = dest.Right
150         y_Cor = dest.Bottom
        Else
152         x_Cor = x_center + Cos(-right_point - angle) * radius
154         y_Cor = y_center - Sin(-right_point - angle) * radius

        End If

        '2 - Bottom right vertex
156     If Textures_Width And Textures_Height Then
158         verts(2) = Geometry_Create_TLVertex(x_Cor, y_Cor, 0, 1, rgb_list(2), 0, (src.Right + 1) / Textures_Width, (src.Bottom + 1) / Textures_Height)
        Else
160         verts(2) = Geometry_Create_TLVertex(x_Cor, y_Cor, 0, 1, rgb_list(2), 0, 1, 0)

        End If

        'Calculate screen coordinates of sprite, and only rotate if necessary
162     If angle = 0 Then
164         x_Cor = dest.Right
166         y_Cor = dest.top
        Else
168         x_Cor = x_center + Cos(right_point - angle) * radius
170         y_Cor = y_center - Sin(right_point - angle) * radius

        End If

        '3 - Top right vertex
172     If Textures_Width And Textures_Height Then
174         verts(3) = Geometry_Create_TLVertex(x_Cor, y_Cor, 0, 1, rgb_list(3), 0, (src.Right + 1) / Textures_Width, src.top / Textures_Height)
        Else
176         verts(3) = Geometry_Create_TLVertex(x_Cor, y_Cor, 0, 1, rgb_list(3), 0, 1, 1)

        End If

        Exit Sub
Geometry_Create_Box_Err:
178     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Geometry_Create_Box", Erl)

180     Resume Next

End Sub

Private Sub Device_Box_Textured_Render_Advance(ByVal grhindex As Long, _
                                               ByVal dest_x As Integer, _
                                               ByVal dest_y As Integer, _
                                               ByVal src_width As Integer, _
                                               ByVal src_height As Integer, _
                                               ByRef rgb_list() As Long, _
                                               ByVal src_x As Integer, _
                                               ByVal src_y As Integer, _
                                               ByVal dest_width As Integer, _
                                               Optional ByVal dest_height As Integer, _
                                               Optional ByVal alpha_blend As Boolean, _
                                               Optional ByVal angle As Single)
        On Error GoTo Device_Box_Textured_Render_Advance_Err
        Static src_rect            As RECT
        Static dest_rect           As RECT

        Static temp_verts(3)       As TLVERTEX

        Static d3dTextures         As D3D8Textures

        Static light_value(0 To 3) As Long

100     If grhindex = 0 Then Exit Sub
102     Set d3dTextures.texture = SurfaceDB.GetTexture(GrhData(grhindex).fileNum, d3dTextures.texwidth, d3dTextures.texheight)
104     light_value(0) = rgb_list(0)
106     light_value(1) = rgb_list(1)
108     light_value(2) = rgb_list(2)
110     light_value(3) = rgb_list(3)

        'If Not char_current_blind Then
        '    If (light_value(0) = 0) Then light_value(0) = 0
        '    If (light_value(1) = 0) Then light_value(1) = 0
        '    If (light_value(2) = 0) Then light_value(2) = 0
        '    If (light_value(3) = 0) Then light_value(3) = 0
        'Else
        ' light_value(0) = &HFFFFFFFF 'blind_color
        'light_value(1) = &HFFFFFFFF 'blind_color
        'light_value(2) = &HFFFFFFFF 'blind_color
        'light_value(3) = &HFFFFFFFF 'blind_color
        'End If
        'Set up the source rectangle
112     With src_rect
114         .Bottom = src_y + src_height
116         .Left = src_x
118         .Right = src_x + src_width
120         .top = src_y

        End With

        'Set up the destination rectangle
122     With dest_rect
124         .Bottom = dest_y + dest_height
126         .Left = dest_x
128         .Right = dest_x + dest_width
130         .top = dest_y

        End With

        'Set up the TempVerts(3) vertices
132     Geometry_Create_Box temp_verts(), dest_rect, src_rect, light_value(), d3dTextures.texwidth, d3dTextures.texheight, angle
        'Set Textures
134     D3DDevice.SetTexture 0, d3dTextures.texture

136     If alpha_blend Then
            'Set Rendering for alphablending
138         D3DDevice.SetRenderState D3DRS_SRCBLEND, D3DBLEND_SRCALPHA
140         D3DDevice.SetRenderState D3DRS_DESTBLEND, D3DBLEND_ONE

        End If

        'Draw the triangles that make up our square Textures
142     D3DDevice.DrawPrimitiveUP D3DPT_TRIANGLESTRIP, 2, temp_verts(0), Len(temp_verts(0))

144     If alpha_blend Then
            'Set Rendering for colokeying
146         D3DDevice.SetRenderState D3DRS_SRCBLEND, D3DBLEND_SRCALPHA
148         D3DDevice.SetRenderState D3DRS_DESTBLEND, D3DBLEND_INVSRCALPHA

        End If

        Exit Sub
Device_Box_Textured_Render_Advance_Err:
150     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Device_Box_Textured_Render_Advance", Erl)

152     Resume Next

End Sub

Public Sub Device_Box_Textured_Render(ByVal grhindex As Long, _
                                      ByVal dest_x As Integer, _
                                      ByVal dest_y As Integer, _
                                      ByVal src_width As Integer, _
                                      ByVal src_height As Integer, _
                                      ByRef rgb_list() As Long, _
                                      ByVal src_x As Integer, _
                                      ByVal src_y As Integer, _
                                      Optional ByVal alpha_blend As Boolean, _
                                      Optional ByVal angle As Single)

        '**************************************************************
        'Author: Juan Martín Sotuyo Dodero
        'Last Modify Date: 2/12/2004
        'Just copies the Textures
        '**************************************************************
        On Error GoTo Device_Box_Textured_Render_Err

        Static src_rect            As RECT

        Static dest_rect           As RECT

        Static temp_verts(3)       As TLVERTEX

        Static d3dTextures         As D3D8Textures

        Static light_value(0 To 3) As Long

100     If grhindex = 0 Then Exit Sub
102     Set d3dTextures.texture = SurfaceDB.GetTexture(GrhData(grhindex).fileNum, d3dTextures.texwidth, d3dTextures.texheight)
104     light_value(0) = rgb_list(0)
106     light_value(1) = rgb_list(1)
108     light_value(2) = rgb_list(2)
110     light_value(3) = rgb_list(3)

112     If (light_value(0) = 0) Then light_value(0) = map_base_light
114     If (light_value(1) = 0) Then light_value(1) = map_base_light
116     If (light_value(2) = 0) Then light_value(2) = map_base_light
118     If (light_value(3) = 0) Then light_value(3) = map_base_light

        'Set up the source rectangle
120     With src_rect
122         .Bottom = src_y + src_height
124         .Left = src_x
126         .Right = src_x + src_width
128         .top = src_y

        End With

        'Set up the destination rectangle
130     With dest_rect
132         .Bottom = dest_y + src_height
134         .Left = dest_x
136         .Right = dest_x + src_width
138         .top = dest_y

        End With
        
        'Set up the TempVerts(3) vertices
140     Geometry_Create_Box temp_verts(), dest_rect, src_rect, light_value(), d3dTextures.texwidth, d3dTextures.texheight, angle
        'Set Textures
142     D3DDevice.SetTexture 0, d3dTextures.texture

144     If alpha_blend Then
            'Set Rendering for alphablending
146         D3DDevice.SetRenderState D3DRS_SRCBLEND, D3DBLEND_SRCALPHA
148         D3DDevice.SetRenderState D3DRS_DESTBLEND, D3DBLEND_ONE

        End If

        'Draw the triangles that make up our square Textures
150     D3DDevice.DrawPrimitiveUP D3DPT_TRIANGLESTRIP, 2, temp_verts(0), Len(temp_verts(0))

152     If alpha_blend Then
            'Set Rendering for colokeying
154         D3DDevice.SetRenderState D3DRS_SRCBLEND, D3DBLEND_SRCALPHA
156         D3DDevice.SetRenderState D3DRS_DESTBLEND, D3DBLEND_INVSRCALPHA

        End If

        Exit Sub
Device_Box_Textured_Render_Err:
158     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Device_Box_Textured_Render", Erl)

160     Resume Next

End Sub

Public Sub Engine_MoveScreen(ByVal nHeading As E_Heading)

        '******************************************
        'Starts the screen moving in a direction
        '******************************************
        On Error GoTo Engine_MoveScreen_Err

        Dim X  As Integer

        Dim Y  As Integer

        Dim tX As Integer

        Dim tY As Integer

        'Figure out which way to move
100     Select Case nHeading

            Case E_Heading.NORTH
102             Y = -1

104         Case E_Heading.EAST
106             X = 1

108         Case E_Heading.SOUTH
110             Y = 1

112         Case E_Heading.WEST
114             X = -1

        End Select

        'Fill temp pos
116     tX = UserPos.X + X
118     tY = UserPos.Y + Y

        'Check to see if its out of bounds
120     If tX < MinXBorder Or tX > MaxXBorder Or tY < MinYBorder Or tY > MaxYBorder Then
            Exit Sub
        Else
            'Start moving... MainLoop does the rest
122         AddtoUserPos.X = X
124         UserPos.X = tX
126         AddtoUserPos.Y = Y
128         UserPos.Y = tY

        End If

        Exit Sub
Engine_MoveScreen_Err:
130     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Engine_MoveScreen", Erl)

132     Resume Next

End Sub

Private Sub Char_Render(ByVal CharIndex As Long, ByVal PixelOffsetX As Integer, ByVal PixelOffsetY As Integer, ByVal X As Byte, ByVal Y As Byte)

        '***************************************************
        'Author: Juan Martín Sotuyo Dodero (Maraxus)
        'Last Modify Date: 12/03/04
        'Draw char's to screen without offcentering them
        '***************************************************
        On Error GoTo Char_Render_Err

        Dim Moved As Boolean

        Dim pos   As Integer

        Dim line  As String

        Dim color As Long

        Dim i     As Long
        
        Dim BaseBodySpeed As Single

100     With CharList(CharIndex)

102         If .Heading = 0 Then Exit Sub

            ' Mantener animaciones de cuerpo en loop cuando tienen mas de 1 frame.
            ' Esto permite que NPCs con body animado sigan animando aun sin moverse.
104         If .Body.Walk(.Heading).grhindex > 0 Then
106             BaseBodySpeed = .Body.Walk(.Heading).speed
                If .iBody > 0 Then
                    If .iBody <= UBound(BodyData) Then
                        If BodyData(.iBody).Walk(.Heading).grhindex > 0 Then
                            BaseBodySpeed = BodyData(.iBody).Walk(.Heading).speed
                        End If
                    End If
                End If
                .Body.Walk(.Heading).speed = BaseBodySpeed

107             If GrhData(.Body.Walk(.Heading).grhindex).NumFrames > 1 And .Head.Head(.Heading).grhindex = 0 Then
108                 .Body.Walk(.Heading).Started = 1
110                 .Body.Walk(.Heading).Loops = INFINITE_LOOPS
112                 If Cfg_NpcIdleAnimSpeed > 0 Then
114                     .Body.Walk(.Heading).speed = .Body.Walk(.Heading).speed / Cfg_NpcIdleAnimSpeed
                    End If
                Else
116                 .Body.Walk(.Heading).Started = 0
118                 .Body.Walk(.Heading).FrameCounter = 1
                End If
            End If

120         If Not .Moving Then
122             .Escudo.ShieldWalk(.Heading).Started = 0
124             .Escudo.ShieldWalk(.Heading).FrameCounter = 1
126             .Moving = False

            End If

128         PixelOffsetX = PixelOffsetX + .MoveOffsetX
130         PixelOffsetY = PixelOffsetY + .MoveOffsetY

132         If .Body.Walk(.Heading).grhindex Then

                Dim colorz(3) As Long

                'Draw Body
134             colorz(0) = MapData(X, Y).light_value(0)
136             colorz(1) = MapData(X, Y).light_value(1)
138             colorz(2) = MapData(X, Y).light_value(2)
140             colorz(3) = MapData(X, Y).light_value(3)

142             If .Body.Walk(.Heading).grhindex Then
144                 Call Draw_Grh(.Body.Walk(.Heading), PixelOffsetX + .Body.BodyOffset.X, PixelOffsetY + .Body.BodyOffset.Y, 1, 1, MapData(X, Y).light_value, False, X, Y)

146                 If .Head.Head(.Heading).grhindex Then Call Draw_Grh(.Head.Head(.Heading), PixelOffsetX + .Body.BodyOffset.X + .Body.HeadOffset.X, PixelOffsetY + .Body.BodyOffset.Y + .Body.HeadOffset.Y, 1, 0, MapData(X, _
                            Y).light_value, False, X, Y)
148                 If .Casco.Head(.Heading).grhindex Then Call Draw_Grh(.Casco.Head(.Heading), PixelOffsetX + .Body.BodyOffset.X + .Body.HeadOffset.X, PixelOffsetY + .Body.BodyOffset.Y + .Body.HeadOffset.Y, 1, 0, MapData( _
                            X, Y).light_value, False, X, Y)
150                 If .Arma.WeaponWalk(.Heading).grhindex Then Call Draw_Grh(.Arma.WeaponWalk(.Heading), PixelOffsetX + .Body.BodyOffset.X, PixelOffsetY + .Body.BodyOffset.Y, 1, 1, MapData(X, Y).light_value, False, X, Y)
152                 If .Escudo.ShieldWalk(.Heading).grhindex Then Call Draw_Grh(.Escudo.ShieldWalk(.Heading), PixelOffsetX + .Body.BodyOffset.X, PixelOffsetY + .Body.BodyOffset.Y, 1, 1, MapData(X, Y).light_value, False, X, Y)

                    'Draw name over head
                End If

            End If

        End With

        Exit Sub
Char_Render_Err:
        Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Char_Render", Erl)

        Resume Next
End Sub

Private Function ShouldRenderOverDiagonalChar(ByVal TileX As Integer, ByVal TileY As Integer, Optional ByVal MaxDiagonalDistance As Integer = 4) As Boolean

        On Error GoTo ShouldRenderOverDiagonalChar_Err

        Dim offsetX As Integer
        Dim targetY As Integer
        Dim targetX As Integer

100     targetY = TileY + 1
102     If targetY < YMinMapSize Or targetY > YMaxMapSize Then Exit Function

104     For offsetX = 1 To MaxDiagonalDistance
106         targetX = TileX + offsetX
108         If targetX >= XMinMapSize And targetX <= XMaxMapSize Then
110             If MapData(targetX, targetY).CharIndex <> 0 Then
112                 ShouldRenderOverDiagonalChar = True
114                 Exit Function
                End If
            End If

116         targetX = TileX - offsetX
118         If targetX >= XMinMapSize And targetX <= XMaxMapSize Then
120             If MapData(targetX, targetY).CharIndex <> 0 Then
122                 ShouldRenderOverDiagonalChar = True
124                 Exit Function
                End If
            End If
126     Next offsetX

        Exit Function
ShouldRenderOverDiagonalChar_Err:
128     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.ShouldRenderOverDiagonalChar", Erl)
End Function

Public Sub Start()

        On Error GoTo Start_Err

100     day_r_old = luz_dia(Hour(time)).r
102     day_g_old = luz_dia(Hour(time)).g
104     day_b_old = luz_dia(Hour(time)).b
106     base_light = ARGB(day_r_old, day_g_old, day_b_old, 255)
108     DoEvents
110     vertList(0).X = 0
112     vertList(0).Y = 0
114     vertList(1).X = 800
116     vertList(1).Y = 0
118     vertList(2).X = 0
120     vertList(2).Y = 600
122     vertList(3).X = 800
124     vertList(3).Y = 600
126     vertList(0).rhw = 1
128     vertList(1).rhw = 1
130     vertList(2).rhw = 1
132     vertList(3).rhw = 1
134     vertList(0).color = D3DColorXRGB(255, 255, 255)
136     vertList(1).color = D3DColorXRGB(255, 255, 255)
138     vertList(2).color = D3DColorXRGB(255, 255, 255)
140     vertList(3).color = D3DColorXRGB(255, 255, 255)
142     vertList(0).tu = 0
144     vertList(0).tv = 0
146     vertList(1).tu = 1
148     vertList(1).tv = 0
150     vertList(2).tu = 0
152     vertList(2).tv = 1
154     vertList(3).tu = 1
156     vertList(3).tv = 1

        '    ColorBlanco = D3DColorRGBA(255, 255, 255, 255)
        '    ColorRojo = D3DColorRGBA(255, 0, 0, 255)
        '    ColorVerde = D3DColorRGBA(0, 255, 0, 255)
        '    ColorAmarillo = D3DColorRGBA(255, 255, 0, 255)
        '    ColorNaranja = D3DColorRGBA(255, 165, 0, 255)
        '    ColorCian = D3DColorRGBA(0, 255, 255, 255)
        '    ColorAzul = D3DColorRGBA(0, 0, 255, 255)
158     Do While prgRun

160         If FrmMain.WindowState <> vbMinimized And FrmMain.visible = True Then
162             CheckKeys
164             engine.Render
            Else
166             Sleep 10&

            End If

168         DoEvents

            Rem Limitar FPS
170         While GetTickCount - lFrameLimiter < 10

172             Sleep 5
            Wend
        Loop
174     engine.Engine_Deinit
        Exit Sub
Start_Err:
176     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Start", Erl)

178     Resume Next

End Sub

Public Sub SetCharacterFx(ByVal CharIndex As Integer, ByVal fx As Integer, ByVal Loops As Integer)

    '***************************************************
    'Author: Juan Martín Sotuyo Dodero (Maraxus)
    'Last Modify Date: 12/03/04
    'Sets an FX to the character.
    '***************************************************
End Sub

Public Sub Char_Move_by_Head(ByVal CharIndex As Integer, ByVal nHeading As E_Heading)

        '*****************************************************************
        'Starts the movement of a character in nHeading direction
        '*****************************************************************
        On Error GoTo Char_Move_by_Head_Err

        Dim addx As Integer

        Dim addy As Integer

        Dim X    As Integer

        Dim Y    As Integer

        Dim nX   As Integer

        Dim nY   As Integer

100     With CharList(CharIndex)
102         X = .pos.X
104         Y = .pos.Y

            'Figure out which way to move
106         Select Case nHeading

                Case E_Heading.NORTH
108                 addy = -1

110             Case E_Heading.EAST
112                 addx = 1

114             Case E_Heading.SOUTH
116                 addy = 1

118             Case E_Heading.WEST
120                 addx = -1

            End Select

122         nX = X + addx
124         nY = Y + addy
126         MapData(nX, nY).CharIndex = CharIndex
128         .pos.X = nX
130         .pos.Y = nY
132         MapData(X, Y).CharIndex = 0
134         .MoveOffsetX = -1 * (32 * addx)
136         .MoveOffsetY = -1 * (32 * addy)
138         .Moving = 1
140         .Heading = nHeading
142         .scrollDirectionX = addx
144         .scrollDirectionY = addy

        End With

        Exit Sub
Char_Move_by_Head_Err:
146     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Char_Move_by_Head", Erl)

148     Resume Next

End Sub

Public Sub Char_Move_by_Pos(ByVal CharIndex As Integer, ByVal nX As Integer, ByVal nY As Integer)

        On Error Resume Next

        Dim X        As Integer

        Dim Y        As Integer

        Dim addx     As Integer

        Dim addy     As Integer

        Dim nHeading As E_Heading

100     With CharList(CharIndex)
102         X = .pos.X
104         Y = .pos.Y
106         MapData(X, Y).CharIndex = 0
108         addx = nX - X
110         addy = nY - Y

112         If Sgn(addx) = 1 Then
114             nHeading = E_Heading.EAST

            End If

116         If Sgn(addx) = -1 Then
118             nHeading = E_Heading.WEST

            End If

120         If Sgn(addy) = -1 Then
122             nHeading = E_Heading.NORTH

            End If

124         If Sgn(addy) = 1 Then
126             nHeading = E_Heading.SOUTH

            End If

128         MapData(nX, nY).CharIndex = CharIndex
130         .pos.X = nX
132         .pos.Y = nY
134         .MoveOffsetX = -1 * (32 * addx)
136         .MoveOffsetY = -1 * (32 * addy)
138         .Moving = 1
140         .Heading = nHeading
142         .scrollDirectionX = Sgn(addx)
144         .scrollDirectionY = Sgn(addy)

            'parche para que no medite cuando camina
        End With

End Sub

Private Function EstaPCarea(ByVal CharIndex As Integer) As Boolean

        On Error GoTo EstaPCarea_Err

100     With CharList(CharIndex).pos
102         EstaPCarea = .X > UserPos.X - MinXBorder And .X < UserPos.X + MinXBorder And .Y > UserPos.Y - MinYBorder And .Y < UserPos.Y + MinYBorder

        End With

        Exit Function
EstaPCarea_Err:
104     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.EstaPCarea", Erl)

106     Resume Next

End Function

Private Function Engine_FToDW(f As Single) As Long

        ' single > long
        On Error GoTo Engine_FToDW_Err

        Dim buf As D3DXBuffer

100     Set buf = D3DX.CreateBuffer(4)
102     D3DX.BufferSetData buf, 0, 4, 1, f
104     D3DX.BufferGetData buf, 0, 4, 1, Engine_FToDW
        Exit Function
Engine_FToDW_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Engine_FToDW", Erl)

108     Resume Next

End Function

Private Function VectorToRGBA(Vec As D3DVECTOR, fHeight As Single) As Long

        On Error GoTo VectorToRGBA_Err

        Dim r As Integer, g As Integer, b As Integer, A As Integer

100     r = 127 * Vec.X + 128
102     g = 127 * Vec.Y + 128
104     b = 127 * Vec.z + 128
106     A = 255 * fHeight
108     VectorToRGBA = D3DColorARGB(A, r, g, b)
        Exit Function
VectorToRGBA_Err:
110     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.VectorToRGBA", Erl)

112     Resume Next

End Function

Public Function Light_Remove(ByVal light_index As Long) As Boolean

        On Error GoTo Light_Remove_Err

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 1/04/2003
        '
        '*****************************************************************
        'Make sure it's a legal index
100     If Light_Check(light_index) Then
102         Light_Destroy light_index
104         Light_Remove = True

        End If

        Exit Function
Light_Remove_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Remove", Erl)

108     Resume Next

End Function

Public Function Light_Color_Value_Get(ByVal light_index As Long, ByRef color_value As Long) As Boolean

        On Error GoTo Light_Color_Value_Get_Err

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 2/28/2003
        '
        '*****************************************************************
        'Make sure it's a legal index
100     If Light_Check(light_index) Then
102         color_value = light_list(light_index).color
104         Light_Color_Value_Get = True

        End If

        Exit Function
Light_Color_Value_Get_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Color_Value_Get", Erl)

108     Resume Next

End Function

Public Function Light_Create(ByVal map_x As Integer, _
                             ByVal map_y As Integer, _
                             Optional ByVal color_value As Long = &HFFFFFFFF, _
                             Optional ByVal range As Byte = 1, _
                             Optional ByVal id As Long) As Long

        On Error GoTo Light_Create_Err

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        'Returns the light_index if successful, else 0
        'Edited by Juan Martín Sotuyo Dodero
        '**************************************************************
100     If InMapBounds(map_x, map_y) Then
            'Make sure there is no light in the given map pos
            'If Map_Light_Get(map_x, map_y) <> 0 Then
            '    Light_Create = 0
            '    Exit Function
            'End If
102         Light_Create = Light_Next_Open
104         Light_Make Light_Create, map_x, map_y, color_value, range, id

        End If

        Exit Function
Light_Create_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Create", Erl)

108     Resume Next

End Function

Public Function Light_Move(ByVal light_index As Long, ByVal map_x As Integer, ByVal map_y As Integer) As Boolean

        On Error GoTo Light_Move_Err

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        'Returns true if successful, else false
        '**************************************************************
        'Make sure it's a legal CharIndex
100     If Light_Check(light_index) Then

            'Make sure it's a legal move
102         If InMapBounds(map_x, map_y) Then
                'Move it
104             Light_Erase light_index
106             light_list(light_index).map_x = map_x
108             light_list(light_index).map_y = map_y
110             Light_Move = True

            End If

        End If

        Exit Function
Light_Move_Err:
112     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Move", Erl)

114     Resume Next

End Function

Public Function Light_Move_By_Head(ByVal light_index As Long, ByVal Heading As Byte) As Boolean

        '**************************************************************
        'Author: Juan Martín Sotuyo Dodero
        'Last Modify Date: 15/05/2002
        'Returns true if successful, else false
        '**************************************************************
        On Error GoTo Light_Move_By_Head_Err

        Dim map_x As Integer

        Dim map_y As Integer

        Dim nX    As Integer

        Dim nY    As Integer

        Dim addy  As Byte

        Dim addx  As Byte

        'Check for valid heading
100     If Heading < 1 Or Heading > 8 Then
102         Light_Move_By_Head = False
            Exit Function

        End If

        'Make sure it's a legal CharIndex
104     If Light_Check(light_index) Then
106         map_x = light_list(light_index).map_x
108         map_y = light_list(light_index).map_y

110         Select Case Heading

                Case NORTH
112                 addy = -1

114             Case EAST
116                 addx = 1

118             Case SOUTH
120                 addy = 1

122             Case WEST
124                 addx = -1

            End Select

126         nX = map_x + addx
128         nY = map_y + addy

            'Make sure it's a legal move
130         If InMapBounds(nX, nY) Then
                'Move it
132             Light_Erase light_index
134             light_list(light_index).map_x = nX
136             light_list(light_index).map_y = nY
138             Light_Move_By_Head = True

            End If

        End If

        Exit Function
Light_Move_By_Head_Err:
140     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Move_By_Head", Erl)

142     Resume Next

End Function

Private Sub Light_Make(ByVal light_index As Long, ByVal map_x As Integer, ByVal map_y As Integer, ByVal rgb_value As Long, ByVal range As Long, Optional ByVal id As Long)

        On Error GoTo Light_Make_Err

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        '
        '*****************************************************************
        'Update array size
100     If light_index > light_last Then
102         light_last = light_index
104         ReDim Preserve light_list(1 To light_last)

        End If

106     light_count = light_count + 1
        'Make active
108     light_list(light_index).active = True
110     light_list(light_index).map_x = map_x
112     light_list(light_index).map_y = map_y
114     light_list(light_index).color = rgb_value
116     light_list(light_index).range = range
118     light_list(light_index).id = id
        Exit Sub
Light_Make_Err:
120     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Make", Erl)

122     Resume Next

End Sub

Private Function Light_Check(ByVal light_index As Long) As Boolean

        On Error GoTo Light_Check_Err

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 1/04/2003
        '
        '**************************************************************
        'check light_index
100     If light_index > 0 And light_index <= light_last Then
102         If light_list(light_index).active Then
104             Light_Check = True

            End If

        End If

        Exit Function
Light_Check_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Check", Erl)

108     Resume Next

End Function

Public Sub Light_Render_All()

        On Error GoTo Light_Render_All_Err

100     LightA.LightRenderAll

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        '
        '**************************************************************
        Dim loop_counter As Long

102     For loop_counter = 1 To light_count

104         If light_list(loop_counter).active Then
106             Light_Render loop_counter

            End If

108     Next loop_counter

        Exit Sub
Light_Render_All_Err:
110     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Render_All", Erl)

112     Resume Next

End Sub

Private Sub Light_Render(ByVal light_index As Long)

        'menduz
        On Error GoTo Light_Render_Err

        Dim min_x As Integer

        Dim min_y As Integer

        Dim max_x As Integer

        Dim max_y As Integer

        Dim X     As Integer

        Dim Y     As Integer

        Dim ia    As Single

        Dim i     As Integer

        Dim color As Long

        'Set up light borders
100     min_x = light_list(light_index).map_x - light_list(light_index).range
102     min_y = light_list(light_index).map_y - light_list(light_index).range
104     max_x = light_list(light_index).map_x + light_list(light_index).range
106     max_y = light_list(light_index).map_y + light_list(light_index).range
        'Set color
108     color = light_list(light_index).color
110     MapData(light_list(light_index).map_x, light_list(light_index).map_y).light_value(0) = color
112     MapData(light_list(light_index).map_x, light_list(light_index).map_y).light_value(1) = color
114     MapData(light_list(light_index).map_x, light_list(light_index).map_y).light_value(2) = color
116     MapData(light_list(light_index).map_x, light_list(light_index).map_y).light_value(3) = color

        'NE
118     If InMapBounds(min_x, min_y) Then
120         MapData(min_x, min_y).light_value(2) = color

        End If

        'NW
122     If InMapBounds(max_x, min_y) Then
124         MapData(max_x, min_y).light_value(0) = color

        End If

        'SW
126     If InMapBounds(max_x, max_y) Then
128         MapData(max_x, max_y).light_value(1) = color

        End If

        'SE
130     If InMapBounds(min_x, max_y) Then
132         MapData(min_x, max_y).light_value(3) = color

        End If

        'Arrange borders
        'Upper border
134     For X = min_x + 1 To max_x - 1

136         If InMapBounds(X, min_y) Then
138             MapData(X, min_y).light_value(0) = color
140             MapData(X, min_y).light_value(2) = color

            End If

142     Next X

        'Lower border
144     For X = min_x + 1 To max_x - 1

146         If InMapBounds(X, max_y) Then
148             MapData(X, max_y).light_value(1) = color
150             MapData(X, max_y).light_value(3) = color

            End If

152     Next X

        'Left border
154     For Y = min_y + 1 To max_y - 1

156         If InMapBounds(min_x, Y) Then
158             MapData(min_x, Y).light_value(2) = color
160             MapData(min_x, Y).light_value(3) = color

            End If

162     Next Y

        'Right border
164     For Y = min_y + 1 To max_y - 1

166         If InMapBounds(max_x, Y) Then
168             MapData(max_x, Y).light_value(0) = color
170             MapData(max_x, Y).light_value(1) = color

            End If

172     Next Y

        'Set the inner part of the light
174     For X = min_x + 1 To max_x - 1
176         For Y = min_y + 1 To max_y - 1

178             If InMapBounds(X, Y) Then
180                 MapData(X, Y).light_value(0) = color
182                 MapData(X, Y).light_value(1) = color
184                 MapData(X, Y).light_value(2) = color
186                 MapData(X, Y).light_value(3) = color

                End If

188         Next Y
190     Next X

        Exit Sub
Light_Render_Err:
192     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Render", Erl)

194     Resume Next

End Sub

Private Function Light_Next_Open() As Long

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        '
        '*****************************************************************
        On Error GoTo ErrorHandler:

100     If light_last = 0 Then
102         Light_Next_Open = 1
            Exit Function

        End If

        Dim loopc As Long

104     loopc = 1

106     Do Until light_list(loopc).active = False

108         If loopc = light_last Then
110             Light_Next_Open = light_last + 1
                Exit Function

            End If

112         loopc = loopc + 1
        Loop
114     Light_Next_Open = loopc
        Exit Function
ErrorHandler:
116     Light_Next_Open = 1

End Function

Public Function Light_Find(ByVal id As Long) As Long

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 1/04/2003
        'Find the index related to the handle
        '*****************************************************************
        On Error GoTo ErrorHandler:

        Dim loopc As Long

100     loopc = 1

102     Do Until light_list(loopc).id = id

104         If loopc = light_last Then
106             Light_Find = 0
                Exit Function

            End If

108         loopc = loopc + 1
        Loop
110     Light_Find = loopc
        Exit Function
ErrorHandler:
112     Light_Find = 0

End Function

Public Function Light_Remove_All() As Boolean

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 1/04/2003
        '
        '*****************************************************************
        On Error GoTo Light_Remove_All_Err

        Dim index As Long

100     For index = 1 To light_last

            'Make sure it's a legal index
102         If Light_Check(index) Then
104             Light_Destroy index

            End If

106     Next index

108     Light_Remove_All = True
        Exit Function
Light_Remove_All_Err:
110     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Remove_All", Erl)

112     Resume Next

End Function

Private Sub Light_Destroy(ByVal light_index As Long)

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        '
        '**************************************************************
        On Error GoTo Light_Destroy_Err

        Dim temp As Light

100     Light_Erase light_index
102     light_list(light_index) = temp

        'Update array size
104     If light_index = light_last Then

106         Do Until light_list(light_last).active
108             light_last = light_last - 1

110             If light_last = 0 Then
112                 light_count = 0
                    Exit Sub

                End If

            Loop
114         ReDim Preserve light_list(1 To light_last)

        End If

116     light_count = light_count - 1
        Exit Sub
Light_Destroy_Err:
118     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Destroy", Erl)

120     Resume Next

End Sub

Private Sub Light_Erase(ByVal light_index As Long)

        '***************************************'
        'Author: Juan Martín Sotuyo Dodero
        'Last modified: 3/31/2003
        'Correctly erases a light
        '***************************************'
        On Error GoTo Light_Erase_Err

        Dim min_x As Integer

        Dim min_y As Integer

        Dim max_x As Integer

        Dim max_y As Integer

        Dim X     As Integer

        Dim Y     As Integer

        'Set up light borders
100     min_x = light_list(light_index).map_x - light_list(light_index).range
102     min_y = light_list(light_index).map_y - light_list(light_index).range
104     max_x = light_list(light_index).map_x + light_list(light_index).range
106     max_y = light_list(light_index).map_y + light_list(light_index).range

        'Arrange corners
        'NE
108     If InMapBounds(min_x, min_y) Then
110         MapData(min_x, min_y).light_value(2) = 0

        End If

        'NW
112     If InMapBounds(max_x, min_y) Then
114         MapData(max_x, min_y).light_value(0) = 0

        End If

        'SW
116     If InMapBounds(max_x, max_y) Then
118         MapData(max_x, max_y).light_value(1) = 0

        End If

        'SE
120     If InMapBounds(min_x, max_y) Then
122         MapData(min_x, max_y).light_value(3) = 0

        End If

        'Arrange borders
        'Upper border
124     For X = min_x + 1 To max_x - 1

126         If InMapBounds(X, min_y) Then
128             MapData(X, min_y).light_value(0) = 0
130             MapData(X, min_y).light_value(2) = 0

            End If

132     Next X

        'Lower border
134     For X = min_x + 1 To max_x - 1

136         If InMapBounds(X, max_y) Then
138             MapData(X, max_y).light_value(1) = 0
140             MapData(X, max_y).light_value(3) = 0

            End If

142     Next X

        'Left border
144     For Y = min_y + 1 To max_y - 1

146         If InMapBounds(min_x, Y) Then
148             MapData(min_x, Y).light_value(2) = 0
150             MapData(min_x, Y).light_value(3) = 0

            End If

152     Next Y

        'Right border
154     For Y = min_y + 1 To max_y - 1

156         If InMapBounds(max_x, Y) Then
158             MapData(max_x, Y).light_value(0) = 0
160             MapData(max_x, Y).light_value(1) = 0

            End If

162     Next Y

        'Set the inner part of the light
164     For X = min_x + 1 To max_x - 1
166         For Y = min_y + 1 To max_y - 1

168             If InMapBounds(X, Y) Then
170                 MapData(X, Y).light_value(0) = 0
172                 MapData(X, Y).light_value(1) = 0
174                 MapData(X, Y).light_value(2) = 0
176                 MapData(X, Y).light_value(3) = 0

                End If

178         Next Y
180     Next X

        Exit Sub
Light_Erase_Err:
182     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Light_Erase", Erl)

184     Resume Next

End Sub

Public Sub DrawInv()

End Sub

Public Sub Draw_FilledBox(ByVal X As Integer, ByVal Y As Integer, ByVal Width As Integer, ByVal Height As Integer, color As Long, outlinecolor As Long)

        On Error GoTo Draw_FilledBox_Err

        Static box_rect     As RECT

        Static Outline      As RECT

        Static rgb_list(3)  As Long

        Static rgb_list2(3) As Long

        Static Vertex(3)    As TLVERTEX

        Static Vertex2(3)   As TLVERTEX

100     rgb_list(0) = color
102     rgb_list(1) = color
104     rgb_list(2) = color
106     rgb_list(3) = color
108     rgb_list2(0) = outlinecolor
110     rgb_list2(1) = outlinecolor
112     rgb_list2(2) = outlinecolor
114     rgb_list2(3) = outlinecolor

116     With box_rect
118         .Bottom = Y + Height
120         .Left = X
122         .Right = X + Width
124         .top = Y

        End With

126     With Outline
128         .Bottom = Y + Height + 2
130         .Left = X - 2
132         .Right = X + Width + 2
134         .top = Y - 2

        End With

136     Geometry_Create_Box Vertex2(), Outline, Outline, rgb_list2(), 0, 0
138     Geometry_Create_Box Vertex(), box_rect, box_rect, rgb_list(), 0, 0
140     D3DDevice.SetTexture 0, Nothing
142     D3DDevice.DrawPrimitiveUP D3DPT_TRIANGLESTRIP, 2, Vertex2(0), Len(Vertex2(0))
144     D3DDevice.DrawPrimitiveUP D3DPT_TRIANGLESTRIP, 2, Vertex(0), Len(Vertex(0))
        Exit Sub
Draw_FilledBox_Err:
146     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Draw_FilledBox", Erl)

148     Resume Next

End Sub

Private Sub Grh_Render_Advance(ByRef Grh As Grh, _
                               ByVal screen_x As Integer, _
                               ByVal screen_y As Integer, _
                               ByVal Height As Integer, _
                               ByVal Width As Integer, _
                               ByRef rgb_list() As Long, _
                               Optional ByVal h_center As Boolean, _
                               Optional ByVal v_center As Boolean, _
                               Optional ByVal alpha_blend As Boolean = False)

        '**************************************************************
        'Author: Juan Martín Sotuyo Dodero (juansotuyo@hotmail.com)
        'Last Modify Date: 11/19/2003
        'Similar to Grh_Render, but letÂ´s you resize the Grh
        '**************************************************************
        On Error Resume Next

        Dim tile_width  As Integer

        Dim tile_height As Integer

        Dim grh_index   As Long

        'Animation
100     If Grh.Started Then
102         Grh.FrameCounter = Grh.FrameCounter + (timerTicksPerFrame * Grh.speed)

104         If Grh.FrameCounter > GrhData(Grh.grhindex).NumFrames Then
                'If Grh.noloop Then
                '    Grh.FrameCounter = GrhData(Grh.GrhIndex).NumFrames
                'Else
106             Grh.FrameCounter = 1

                'End If
            End If

        End If

        'Figure out what frame to draw (always 1 if not animated)
108     If Grh.FrameCounter = 0 Then Grh.FrameCounter = 1
110     grh_index = GrhData(Grh.grhindex).Frames(Grh.FrameCounter)

        'Center Grh over X, Y pos
112     If GrhData(Grh.grhindex).TileWidth <> 1 Then
114         screen_x = screen_x - Int(GrhData(Grh.grhindex).TileWidth * (32 \ 2)) + 32 \ 2

        End If

116     If GrhData(Grh.grhindex).TileHeight <> 1 Then
118         screen_y = screen_y - Int(GrhData(Grh.grhindex).TileHeight * 32) + 32

        End If

        'Draw it to device
120     Device_Box_Textured_Render_Advance grh_index, screen_x, screen_y, GrhData(grh_index).pixelWidth, GrhData(grh_index).pixelHeight, rgb_list, GrhData(grh_index).sX, GrhData( _
                grh_index).sY, Width, Height, alpha_blend, Grh.angle

End Sub

Private Sub Grh_Render(ByRef Grh As Grh, _
                       ByVal screen_x As Integer, _
                       ByVal screen_y As Integer, _
                       ByRef rgb_list() As Long, _
                       Optional ByVal h_centered As Boolean = True, _
                       Optional ByVal v_centered As Boolean = True, _
                       Optional ByVal alpha_blend As Boolean = False)

        On Error Resume Next

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 2/28/2003
        'Modified by Juan Martín Sotuyo Dodero
        'Added centering
        '**************************************************************
        Dim tile_width  As Integer

        Dim tile_height As Integer

        Dim grh_index   As Long

100     If Grh.grhindex = 0 Then Exit Sub

        'Animation
102     If Grh.Started Then
104         Grh.FrameCounter = Grh.FrameCounter + (timerTicksPerFrame * Grh.speed)

106         If Grh.FrameCounter > GrhData(Grh.grhindex).NumFrames Then
                'If Grh.noloop Then
                '    Grh.FrameCounter = GrhData(Grh.GrhIndex).NumFrames
                'Else
108             Grh.FrameCounter = 1

                'End If
            End If

        End If

        'Figure out what frame to draw (always 1 if not animated)
110     If Grh.FrameCounter = 0 Then Grh.FrameCounter = 1
112     If Not Grh_Check(Grh.grhindex) Then Exit Sub
114     grh_index = GrhData(Grh.grhindex).Frames(Grh.FrameCounter)

116     If grh_index <= 0 Then Exit Sub
118     If GrhData(grh_index).fileNum = 0 Then Exit Sub

        'Modified by Augusto José Rando
        'Simplier function - according to basic ORE engine
120     If h_centered Then
122         If GrhData(Grh.grhindex).TileWidth <> 1 Then
124             screen_x = screen_x - Int(GrhData(Grh.grhindex).TileWidth * (32 \ 2)) + 32 \ 2

            End If

        End If

126     If v_centered Then
128         If GrhData(Grh.grhindex).TileHeight <> 1 Then
130             screen_y = screen_y - Int(GrhData(Grh.grhindex).TileHeight * 32) + 32

            End If

        End If

        'Draw it to device
132     Device_Box_Textured_Render grh_index, screen_x, screen_y, GrhData(grh_index).pixelWidth, GrhData(grh_index).pixelHeight, rgb_list(), GrhData(grh_index).sX, GrhData( _
                grh_index).sY, alpha_blend, Grh.angle

End Sub

Private Function Grh_Check(ByVal grh_index As Long) As Boolean

        On Error GoTo Grh_Check_Err

        '**************************************************************
        'Author: Aaron Perkins - Modified by Juan Martín Sotuyo Dodero
        'Last Modify Date: 1/04/2003
        '
        '**************************************************************
        'check grh_index
100     If grh_index > 0 And grh_index <= MaxGrhs Then
102         Grh_Check = GrhData(grh_index).NumFrames

        End If

        Exit Function
Grh_Check_Err:
104     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Grh_Check", Erl)

106     Resume Next

End Function

Private Function Char_Check(ByVal char_index As Integer) As Boolean

        On Error GoTo Char_Check_Err

        '**************************************************************
        'Author: Aaron Perkins - Modified by Juan Martín Sotuyo Dodero
        'Last Modify Date: 1/04/2003
        '
        '**************************************************************
        'check char_index
100     If char_index > 0 And char_index <= LastChar Then
102         Char_Check = (CharList(char_index).Heading > 0)

        End If

        Exit Function
Char_Check_Err:
104     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Char_Check", Erl)

106     Resume Next

End Function

Private Function Particle_Group_Next_Open() As Long

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        '
        '*****************************************************************
        On Error GoTo ErrorHandler:

        Dim loopc As Long

100     If particle_group_last = 0 Then
102         Particle_Group_Next_Open = 1
            Exit Function

        End If

104     loopc = 1

106     Do Until particle_group_list(loopc).active = False

108         If loopc = particle_group_last Then
110             Particle_Group_Next_Open = particle_group_last + 1
                Exit Function

            End If

112         loopc = loopc + 1
        Loop
114     Particle_Group_Next_Open = loopc
        Exit Function
ErrorHandler:
116     Particle_Group_Next_Open = 1

End Function

Private Function Particle_Group_Check(ByVal particle_group_index As Long) As Boolean

        On Error GoTo Particle_Group_Check_Err

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 1/04/2003
        '
        '**************************************************************
        'check index
100     If particle_group_index > 0 And particle_group_index <= particle_group_last Then
102         If particle_group_list(particle_group_index).active Then
104             Particle_Group_Check = True

            End If

        End If

        Exit Function
Particle_Group_Check_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Particle_Group_Check", Erl)

108     Resume Next

End Function

Public Function Particle_Group_Create(ByVal map_x As Integer, _
                                      ByVal map_y As Integer, _
                                      ByRef grh_index_list() As Long, _
                                      ByRef rgb_list() As Long, _
                                      Optional ByVal particle_count As Long = 20, _
                                      Optional ByVal stream_type As Long = 1, _
                                      Optional ByVal alpha_blend As Boolean, _
                                      Optional ByVal alive_counter As Long = -1, _
                                      Optional ByVal frame_speed As Single = 0.5, _
                                      Optional ByVal id As Long, _
                                      Optional ByVal X1 As Integer, _
                                      Optional ByVal Y1 As Integer, _
                                      Optional ByVal angle As Integer, _
                                      Optional ByVal vecx1 As Integer, _
                                      Optional ByVal vecx2 As Integer, _
                                      Optional ByVal vecy1 As Integer, _
                                      Optional ByVal vecy2 As Integer, _
                                      Optional ByVal life1 As Integer, _
                                      Optional ByVal life2 As Integer, _
                                      Optional ByVal fric As Integer, _
                                      Optional ByVal spin_speedL As Single, _
                                      Optional ByVal gravity As Boolean, _
                                      Optional grav_strength As Long, _
                                      Optional bounce_strength As Long, _
                                      Optional ByVal X2 As Integer, Optional ByVal Y2 As Integer, Optional ByVal XMove As Boolean, Optional ByVal move_x1 As Integer, Optional ByVal move_x2 As Integer, Optional ByVal move_y1 As Integer, Optional ByVal move_y2 As Integer, Optional ByVal YMove As Boolean, Optional ByVal spin_speedH As Single, Optional ByVal spin As Boolean, Optional grh_resize As Boolean, Optional grh_resizex As Integer, Optional grh_resizey As Integer)

        '**************************************************************
        'Author: Aaron Perkins
        'Modified by: Ryan Cain (Onezero)
        'Last Modify Date: 5/14/2003
        'Returns the particle_group_index if successful, else 0
        'Modified by Juan Martín Sotuyo Dodero
        'Modified by Augusto José Rando
        '**************************************************************
        On Error GoTo Particle_Group_Create_Err

100     If (map_x <> -1) And (map_y <> -1) Then
102         If Map_Particle_Group_Get(map_x, map_y) = 0 Then
104             Particle_Group_Create = Particle_Group_Next_Open
106             Particle_Group_Make Particle_Group_Create, map_x, map_y, particle_count, stream_type, grh_index_list(), rgb_list(), alpha_blend, alive_counter, frame_speed, id, X1, _
                        Y1, angle, vecx1, vecx2, vecy1, vecy2, life1, life2, fric, spin_speedL, gravity, grav_strength, bounce_strength, X2, Y2, XMove, move_x1, move_x2, move_y1, _
                        move_y2, YMove, spin_speedH, spin, grh_resize, grh_resizex, grh_resizey

            End If

        Else
108         Particle_Group_Create = Particle_Group_Next_Open
110         Particle_Group_Make Particle_Group_Create, map_x, map_y, particle_count, stream_type, grh_index_list(), rgb_list(), alpha_blend, alive_counter, frame_speed, id, X1, Y1, _
                    angle, vecx1, vecx2, vecy1, vecy2, life1, life2, fric, spin_speedL, gravity, grav_strength, bounce_strength, X2, Y2, XMove, move_x1, move_x2, move_y1, move_y2, _
                    YMove, spin_speedH, spin, grh_resize, grh_resizex, grh_resizey

        End If

        Exit Function
Particle_Group_Create_Err:
112     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Particle_Group_Create", Erl)

114     Resume Next

End Function

Public Function Particle_Group_Remove(ByVal particle_group_index As Long) As Boolean

        On Error GoTo Particle_Group_Remove_Err

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 1/04/2003
        '
        '*****************************************************************
        'Make sure it's a legal index
100     If Particle_Group_Check(particle_group_index) Then
102         Particle_Group_Destroy particle_group_index
104         Particle_Group_Remove = True

        End If

        Exit Function
Particle_Group_Remove_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Particle_Group_Remove", Erl)

108     Resume Next

End Function

Public Function Particle_Group_Remove_All() As Boolean

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 1/04/2003
        '
        '*****************************************************************
        On Error GoTo Particle_Group_Remove_All_Err

        Dim index As Long

100     For index = 1 To particle_group_last

            'Make sure it's a legal index
102         If Particle_Group_Check(index) Then
104             Particle_Group_Destroy index

            End If

106     Next index

108     Particle_Group_Remove_All = True
        Exit Function
Particle_Group_Remove_All_Err:
110     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Particle_Group_Remove_All", Erl)

112     Resume Next

End Function

Public Function Particle_Group_Find(ByVal id As Long) As Long

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 1/04/2003
        'Find the index related to the handle
        '*****************************************************************
        On Error GoTo ErrorHandler:

        Dim loopc As Long

100     loopc = 1

102     Do Until particle_group_list(loopc).id = id

104         If loopc = particle_group_last Then
106             Particle_Group_Find = 0
                Exit Function

            End If

108         loopc = loopc + 1
        Loop
110     Particle_Group_Find = loopc
        Exit Function
ErrorHandler:
112     Particle_Group_Find = 0

End Function

Private Sub Particle_Group_Destroy(ByVal particle_group_index As Long)

        '**************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        '
        '**************************************************************
        On Error GoTo Particle_Group_Destroy_Err

        Dim temp As particle_group

100     MapData(particle_group_list(particle_group_index).map_x, particle_group_list(particle_group_index).map_y).particle_group = 0
102     particle_group_list(particle_group_index) = temp

        'Update array size
104     If particle_group_index = particle_group_last Then

106         Do Until particle_group_list(particle_group_last).active
108             particle_group_last = particle_group_last - 1

110             If particle_group_last = 0 Then
112                 particle_group_count = 0
                    Exit Sub

                End If

            Loop
114         ReDim Preserve particle_group_list(1 To particle_group_last)

        End If

116     particle_group_count = particle_group_count - 1
        Exit Sub
Particle_Group_Destroy_Err:
118     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Particle_Group_Destroy", Erl)

120     Resume Next

End Sub

Private Sub Particle_Group_Make(ByVal particle_group_index As Long, _
                                ByVal map_x As Integer, _
                                ByVal map_y As Integer, _
                                ByVal particle_count As Long, _
                                ByVal stream_type As Long, _
                                ByRef grh_index_list() As Long, _
                                ByRef rgb_list() As Long, _
                                Optional ByVal alpha_blend As Boolean, _
                                Optional ByVal alive_counter As Long = -1, _
                                Optional ByVal frame_speed As Single = 0.5, _
                                Optional ByVal id As Long, _
                                Optional ByVal X1 As Integer, _
                                Optional ByVal Y1 As Integer, _
                                Optional ByVal angle As Integer, _
                                Optional ByVal vecx1 As Integer, _
                                Optional ByVal vecx2 As Integer, _
                                Optional ByVal vecy1 As Integer, _
                                Optional ByVal vecy2 As Integer, _
                                Optional ByVal life1 As Integer, _
                                Optional ByVal life2 As Integer, _
                                Optional ByVal fric As Integer, _
                                Optional ByVal spin_speedL As Single, _
                                Optional ByVal gravity As Boolean, _
                                Optional grav_strength As Long, _
                                Optional bounce_strength As Long, Optional ByVal X2 As Integer, Optional ByVal Y2 As Integer, Optional ByVal XMove As Boolean, Optional ByVal move_x1 As Integer, Optional ByVal move_x2 As Integer, Optional ByVal move_y1 As Integer, Optional ByVal move_y2 As Integer, Optional ByVal YMove As Boolean, Optional ByVal spin_speedH As Single, Optional ByVal spin As Boolean, Optional grh_resize As Boolean, Optional grh_resizex As Integer, Optional grh_resizey As Integer)

        On Error GoTo Particle_Group_Make_Err

        '*****************************************************************
        'Author: Aaron Perkins
        'Modified by: Ryan Cain (Onezero)
        'Last Modify Date: 5/15/2003
        'Makes a new particle effect
        'Modified by Juan Martín Sotuyo Dodero
        '*****************************************************************
        'Update array size
100     If particle_group_index > particle_group_last Then
102         particle_group_last = particle_group_index
104         ReDim Preserve particle_group_list(1 To particle_group_last)

        End If

106     particle_group_count = particle_group_count + 1
        'Make active
108     particle_group_list(particle_group_index).active = True

        'Map pos
110     If (map_x <> -1) And (map_y <> -1) Then
112         particle_group_list(particle_group_index).map_x = map_x
114         particle_group_list(particle_group_index).map_y = map_y

        End If

        'Grh list
116     ReDim particle_group_list(particle_group_index).grh_index_list(1 To UBound(grh_index_list))
118     particle_group_list(particle_group_index).grh_index_list() = grh_index_list()
120     particle_group_list(particle_group_index).grh_index_count = UBound(grh_index_list)

        'Sets alive vars
122     If alive_counter = -1 Then
124         particle_group_list(particle_group_index).alive_counter = -1
126         particle_group_list(particle_group_index).never_die = True
        Else
128         particle_group_list(particle_group_index).alive_counter = alive_counter
130         particle_group_list(particle_group_index).never_die = False

        End If

        'alpha blending
132     particle_group_list(particle_group_index).alpha_blend = alpha_blend

        'stream type
134     If stream_type < 255 Then particle_group_list(particle_group_index).stream_type = stream_type
        'speed
136     particle_group_list(particle_group_index).frame_speed = frame_speed
138     particle_group_list(particle_group_index).X1 = X1
140     particle_group_list(particle_group_index).Y1 = Y1
142     particle_group_list(particle_group_index).X2 = X2
144     particle_group_list(particle_group_index).Y2 = Y2
146     particle_group_list(particle_group_index).angle = angle
148     particle_group_list(particle_group_index).vecx1 = vecx1
150     particle_group_list(particle_group_index).vecx2 = vecx2
152     particle_group_list(particle_group_index).vecy1 = vecy1
154     particle_group_list(particle_group_index).vecy2 = vecy2
156     particle_group_list(particle_group_index).life1 = life1
158     particle_group_list(particle_group_index).life2 = life2
160     particle_group_list(particle_group_index).fric = fric
162     particle_group_list(particle_group_index).spin = spin
164     particle_group_list(particle_group_index).spin_speedL = spin_speedL
166     particle_group_list(particle_group_index).spin_speedH = spin_speedH
168     particle_group_list(particle_group_index).gravity = gravity
170     particle_group_list(particle_group_index).grav_strength = grav_strength
172     particle_group_list(particle_group_index).bounce_strength = bounce_strength
174     particle_group_list(particle_group_index).XMove = XMove
176     particle_group_list(particle_group_index).YMove = YMove
178     particle_group_list(particle_group_index).move_x1 = move_x1
180     particle_group_list(particle_group_index).move_x2 = move_x2
182     particle_group_list(particle_group_index).move_y1 = move_y1
184     particle_group_list(particle_group_index).move_y2 = move_y2
186     particle_group_list(particle_group_index).rgb_list(0) = rgb_list(0)
188     particle_group_list(particle_group_index).rgb_list(1) = rgb_list(1)
190     particle_group_list(particle_group_index).rgb_list(2) = rgb_list(2)
192     particle_group_list(particle_group_index).rgb_list(3) = rgb_list(3)
194     particle_group_list(particle_group_index).grh_resize = grh_resize
196     particle_group_list(particle_group_index).grh_resizex = grh_resizex
198     particle_group_list(particle_group_index).grh_resizey = grh_resizey
        'handle
200     particle_group_list(particle_group_index).id = id
        'create particle stream
202     particle_group_list(particle_group_index).particle_count = particle_count
204     ReDim particle_group_list(particle_group_index).particle_stream(1 To particle_count)

        'Escribo La particula en el mapdata(x,y).particle_group :P
206     If (map_x <> -1) And (map_y <> -1) Then
208         MapData(map_x, map_y).particle_group = particle_group_index

        End If

        Exit Sub
Particle_Group_Make_Err:
210     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Particle_Group_Make", Erl)

212     Resume Next

End Sub

Private Sub Particle_Group_Render(ByVal particle_group_index As Long, ByVal screen_x As Integer, ByVal screen_y As Integer)

        On Error GoTo Particle_Group_Render_Err

        '*****************************************************************
        'Author: Aaron Perkins
        'Modified by: Ryan Cain (Onezero)
        'Modified by: Juan Martín Sotuyo Dodero
        'Last Modify Date: 5/15/2003
        'Renders a particle stream at a paticular screen point
        '*****************************************************************
        Dim loopc            As Long

        Dim temp_rgb(0 To 3) As Long

        Dim no_move          As Boolean

        'Set colors
100     temp_rgb(0) = particle_group_list(particle_group_index).rgb_list(0)
102     temp_rgb(1) = particle_group_list(particle_group_index).rgb_list(1)
104     temp_rgb(2) = particle_group_list(particle_group_index).rgb_list(2)
106     temp_rgb(3) = particle_group_list(particle_group_index).rgb_list(3)

108     If particle_group_list(particle_group_index).alive_counter Then
            'See if it is time to move a particle
110         particle_group_list(particle_group_index).frame_counter = particle_group_list(particle_group_index).frame_counter + timerTicksPerFrame

112         If particle_group_list(particle_group_index).frame_counter > particle_group_list(particle_group_index).frame_speed Then
114             particle_group_list(particle_group_index).frame_counter = 0
116             no_move = False
            Else
118             no_move = True

            End If

            'If it's still alive render all the particles inside
120         For loopc = 1 To particle_group_list(particle_group_index).particle_count

                Dim i As Byte

                '  Debug.Print particle_group_list(particle_group_index).grh_index_count
                ' For i = 1 To particle_group_list(particle_group_index).grh_index_count
                'Debug.Print particle_group_list(particle_group_index).grh_index_list(i)
                '   Next i
                ' Debug.Print particle_group_list(particle_group_index).grh_index_list(RandomNumber2(1, particle_group_list(particle_group_index).grh_index_count))
122             Particle_Render particle_group_list(particle_group_index).particle_stream(loopc), screen_x, screen_y, particle_group_list(particle_group_index).grh_index_list(1), _
                        temp_rgb(), particle_group_list(particle_group_index).alpha_blend, no_move, particle_group_list(particle_group_index).X1, particle_group_list( _
                        particle_group_index).Y1, particle_group_list(particle_group_index).angle, particle_group_list(particle_group_index).vecx1, particle_group_list( _
                        particle_group_index).vecx2, particle_group_list(particle_group_index).vecy1, particle_group_list(particle_group_index).vecy2, particle_group_list( _
                        particle_group_index).life1, particle_group_list(particle_group_index).life2, particle_group_list(particle_group_index).fric, particle_group_list( _
                        particle_group_index).spin_speedL, particle_group_list(particle_group_index).gravity, particle_group_list(particle_group_index).grav_strength, _
                        particle_group_list(particle_group_index).bounce_strength, particle_group_list(particle_group_index).X2, particle_group_list(particle_group_index).Y2, _
                        particle_group_list(particle_group_index).XMove, particle_group_list(particle_group_index).move_x1, particle_group_list(particle_group_index).move_x2, _
                        particle_group_list(particle_group_index).move_y1, particle_group_list(particle_group_index).move_y2, particle_group_list(particle_group_index).YMove, _
                        particle_group_list(particle_group_index).spin_speedH, particle_group_list(particle_group_index).spin, particle_group_list(particle_group_index).grh_resize, _
                        particle_group_list(particle_group_index).grh_resizex, particle_group_list(particle_group_index).grh_resizey
124         Next loopc

126         If no_move = False Then

                'Update the group alive counter
128             If particle_group_list(particle_group_index).never_die = False Then
130                 particle_group_list(particle_group_index).alive_counter = particle_group_list(particle_group_index).alive_counter - 1

                End If

            End If

        Else
            'If it's dead destroy it
132         Particle_Group_Destroy particle_group_index

        End If

        Exit Sub
Particle_Group_Render_Err:
134     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Particle_Group_Render", Erl)

136     Resume Next

End Sub

Private Sub Particle_Render(ByRef temp_particle As Particle, _
                            ByVal screen_x As Integer, _
                            ByVal screen_y As Integer, _
                            ByVal grh_index As Long, _
                            ByRef rgb_list() As Long, _
                            Optional ByVal alpha_blend As Boolean, _
                            Optional ByVal no_move As Boolean, _
                            Optional ByVal X1 As Integer, _
                            Optional ByVal Y1 As Integer, _
                            Optional ByVal angle As Integer, _
                            Optional ByVal vecx1 As Integer, _
                            Optional ByVal vecx2 As Integer, _
                            Optional ByVal vecy1 As Integer, _
                            Optional ByVal vecy2 As Integer, _
                            Optional ByVal life1 As Integer, _
                            Optional ByVal life2 As Integer, _
                            Optional ByVal fric As Integer, _
                            Optional ByVal spin_speedL As Single, _
                            Optional ByVal gravity As Boolean, _
                            Optional grav_strength As Long, _
                            Optional ByVal bounce_strength As Long, _
                            Optional ByVal X2 As Integer, _
                            Optional ByVal Y2 As Integer, _
                            Optional ByVal XMove As Boolean, _
                            Optional ByVal move_x1 As Integer, Optional ByVal move_x2 As Integer, Optional ByVal move_y1 As Integer, Optional ByVal move_y2 As Integer, Optional ByVal YMove As Boolean, Optional ByVal spin_speedH As Single, Optional ByVal spin As Boolean, Optional grh_resize As Boolean, Optional grh_resizex As Integer, Optional grh_resizey As Integer)

        On Error GoTo Particle_Render_Err

        '**************************************************************
        'Author: Aaron Perkins
        'Modified by: Ryan Cain (Onezero)
        'Modified by: Juan Martín Sotuyo Dodero
        'Last Modify Date: 5/15/2003
        '**************************************************************
100     If no_move = False Then
102         If temp_particle.alive_counter = 0 Then
                'Start new particle
104             InitGrh temp_particle.Grh, grh_index, alpha_blend
106             temp_particle.X = RandomNumber(X1, X2) - (32 / 2)
108             temp_particle.Y = RandomNumber(Y1, Y2) - (32 / 2)
110             temp_particle.vector_x = RandomNumber(vecx1, vecx2)
112             temp_particle.vector_y = RandomNumber(vecy1, vecy2)
114             temp_particle.angle = angle
116             temp_particle.alive_counter = RandomNumber(life1, life2)
118             temp_particle.friction = fric
            Else

                'Continue old particle
                'Do gravity
120             If gravity = True Then
122                 temp_particle.vector_y = temp_particle.vector_y + grav_strength

124                 If temp_particle.Y > 0 Then
                        'bounce
126                     temp_particle.vector_y = bounce_strength

                    End If

                End If

                'Do rotation
128             If spin = True Then temp_particle.Grh.angle = temp_particle.Grh.angle + (RandomNumber(spin_speedL, spin_speedH) / 100)
130             If temp_particle.angle >= 360 Then
132                 temp_particle.angle = 0

                End If

134             If XMove = True Then temp_particle.vector_x = RandomNumber(move_x1, move_x2)
136             If YMove = True Then temp_particle.vector_y = RandomNumber(move_y1, move_y2)

            End If

            'Add in vector
138         temp_particle.X = temp_particle.X + (temp_particle.vector_x \ temp_particle.friction)
140         temp_particle.Y = temp_particle.Y + (temp_particle.vector_y \ temp_particle.friction)
            'decrement counter
142         temp_particle.alive_counter = temp_particle.alive_counter - 1

        End If

144     temp_particle.grh_resize = grh_resize
146     temp_particle.grh_resizex = grh_resizex
148     temp_particle.grh_resizey = grh_resizey

        'Draw i
150     If grh_resize = True Then
152         If temp_particle.Grh.grhindex Then
154             Grh_Render_Advance temp_particle.Grh, temp_particle.X + screen_x, temp_particle.Y + screen_y, grh_resizex, grh_resizey, rgb_list(), True, True, alpha_blend
                Exit Sub

            End If

        End If

156     If temp_particle.Grh.grhindex Then
158         Grh_Render temp_particle.Grh, temp_particle.X + screen_x, temp_particle.Y + screen_y, rgb_list(), True, True, alpha_blend

        End If

        Exit Sub
Particle_Render_Err:
160     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Particle_Render", Erl)

162     Resume Next

End Sub

Public Function Particle_Type_Get(ByVal particle_Index As Long) As Long

        On Error GoTo Particle_Type_Get_Err

        '*****************************************************************
        'Author: Juan Martín Sotuyo Dodero (juansotuyo@hotmail.com)
        'Last Modify Date: 8/27/2003
        'Returns the stream type of a particle stream
        '*****************************************************************
100     If Particle_Group_Check(particle_Index) Then
102         Particle_Type_Get = particle_group_list(particle_Index).stream_type

        End If

        Exit Function
Particle_Type_Get_Err:
104     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Particle_Type_Get", Erl)

106     Resume Next

End Function

Public Function Map_Particle_Group_Get(ByVal map_x As Integer, ByVal map_y As Integer) As Long

        On Error GoTo Map_Particle_Group_Get_Err
100     If InMapBounds(map_x, map_y) Then
102         Map_Particle_Group_Get = MapData(map_x, map_y).particle_group
        Else
104         Map_Particle_Group_Get = 0

        End If

        Exit Function
Map_Particle_Group_Get_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.Map_Particle_Group_Get", Erl)

108     Resume Next

End Function

Public Sub MapCapture(ByRef Format As Boolean, ByVal ConBordes As Boolean)
        Dim D3DWindow        As D3DPRESENT_PARAMETERS

        Dim Y                As Long     'Keeps track of where on map we are

        Dim X                As Long     'Keeps track of where on map we are

        Dim PixelOffsetXTemp As Integer 'For centering grhs

        Dim PixelOffsetYTemp As Integer 'For centering grhs

        Dim Grh              As Grh      'Temp Grh for show tile and blocked
        Dim i                As Integer
        Dim HeadingIt        As Byte

        Static srcRect       As RECT

        Static destRect      As RECT

        Dim viewport         As D3DVIEWPORT8

100     viewport.Width = 3200
102     viewport.Height = 3200
104     viewport.MinZ = 0
106     viewport.MaxZ = 1
108     D3DDevice.SetViewport viewport
110     Call D3DDevice.Clear(0, ByVal 0, D3DCLEAR_TARGET, 0, 0#, 0)
112     Call D3DDevice.BeginScene
114     DoEvents

116     For Y = 1 To 100
118         For X = 1 To 100

                'Layer 1 **********************************
120             If MapData(X, Y).Graphic(1).grhindex <> 0 Then
122                 Call Draw_Grh(MapData(X, Y).Graphic(1), (X - 1) * 32 + TilePixelWidth - 35, (Y - 1) * 32 + TilePixelHeight - 35, 0, 1, MapData(X, Y).light_value())

                End If

                '******************************************
124         Next X
126     Next Y

        'Draw floor layer 2
128     For Y = 1 To 100
130         For X = 1 To 100

                'Layer 2 **********************************
132             If (MapData(X, Y).Graphic(2).grhindex <> 0) And VerCapa2 Then
134                 Call Draw_Grh(MapData(X, Y).Graphic(2), (X - 1) * 32 + TilePixelWidth - 35, (Y - 1) * 32 + TilePixelHeight - 35, 1, 1, MapData(X, Y).light_value())

                End If

                '******************************************
136         Next X
138     Next Y

        'Draw Transparent Layers
140     For Y = 1 To 100
142         For X = 1 To 100
144             PixelOffsetXTemp = (X - 1) * 32 + TilePixelWidth
146             PixelOffsetYTemp = (Y - 1) * 32 + TilePixelHeight

148             With MapData(X, Y)

                    'Object Layer **********************************
150                 If (.ObjGrh.grhindex <> 0) And VerObjetos Then
152                     Call Draw_Grh(.ObjGrh, PixelOffsetXTemp - 35, PixelOffsetYTemp - 35, 1, 1, MapData(X, Y).light_value())

                    End If

                    '***********************************************
                    'Layer 3 *****************************************
154                 If (.Graphic(3).grhindex <> 0) And VerCapa3 Then
156                     Call Draw_Grh(.Graphic(3), PixelOffsetXTemp - 35, PixelOffsetYTemp - 35, 1, 1, MapData(X, Y).light_value())

                    End If

                    '************************************************
                End With

158         Next X
160     Next Y

        'Draw layer 4
162     For Y = 1 To 100
164         For X = 1 To 100

166             With MapData(X, Y)

                    'Layer 4 **********************************
168                 If (.Graphic(4).grhindex <> 0) And VerCapa4 Then
                        'Draw
170                     Call Draw_Grh(.Graphic(4), (X - 1) * 32 + TilePixelWidth - 35, (Y - 1) * 32 + TilePixelHeight - 35, 1, 1, MapData(X, Y).light_value())

                    End If

                    '**********************************
                End With

172         Next X
174     Next Y

        'Draw trans
176     For Y = 1 To 100
178         For X = 1 To 100

180             With MapData(X, Y)
182                 PixelOffsetXTemp = (X - 1) * 32 + TilePixelWidth
184                 PixelOffsetYTemp = (Y - 1) * 32 + TilePixelHeight
                    '**********************************
186                 Grh.FrameCounter = 1
188                 Grh.Started = 0

190                 If (.TileExit.Map <> 0) And VerTranslados Then
192                     Grh.grhindex = 3
194                     Call Draw_Grh(Grh, PixelOffsetXTemp - 35, PixelOffsetYTemp - 35, 1, 0, MapData(X, Y).light_value())

                    End If

                    '******************************************
                End With

196         Next X
198     Next Y

        If VerBlockeados Then
            For Y = 1 To 100
                For X = 1 To 100
                    PixelOffsetXTemp = (X - 1) * 32 + TilePixelWidth
                    PixelOffsetYTemp = (Y - 1) * 32 + TilePixelHeight
                    HeadingIt = 1

                    If MapData(X, Y).Blocked > 0 Then
                        For i = 1 To 4
                            If (MapData(X, Y).Blocked And HeadingIt) <> 0 Then
                                Grh.grhindex = 1150 + i
                                Grh.FrameCounter = 1
                                Grh.Started = 0
                                Call Draw_Grh(Grh, PixelOffsetXTemp - 35, PixelOffsetYTemp - 35, 1, 0, MapData(X, Y).light_value())
                            End If
                            HeadingIt = HeadingIt * 2
                        Next i
                    End If
                Next X
            Next Y
        End If

200     ToWorldMap2 = True
202     DoEvents
204     Call D3DDevice.EndScene

206     With srcRect

208         If ConBordes Then
210             .Left = 0
212             .top = 0
214             .Right = 3200
216             .Bottom = 3200
            Else
218             .Left = 13 * 32
220             .top = 10 * 32
222             .Right = (100 - 13) * 32
224             .Bottom = (100 - 10) * 32

            End If

        End With

226     With destRect
228         .Left = 0
230         .top = 0

232         If ConBordes Then
234             .Right = 3200
236             .Bottom = 3200
            Else
238             .Right = (100 - 26) * 32
240             .Bottom = (100 - 20) * 32

            End If

        End With

242     If ConBordes Then
244         FrmRender.picMap.Width = 1024
246         FrmRender.picMap.Height = 1024 - 32
        Else

248         If FrmRender.OptMapasMundo.value = True Then
250             FrmRender.picMap.Width = (100 - 26) * 8
252             FrmRender.picMap.Height = (100 - 20) * 8

            End If

254         If FrmRender.OptMinimapasWE.value = True Then
256             FrmRender.picMap.Width = (100 - 26) * 0.36
258             FrmRender.picMap.Height = (100 - 20) * 0.34

            End If

260         If FrmRender.OptMinimapas100.value = True Then
262             FrmRender.picMap.Width = (100 - 26) * 1.35
264             FrmRender.picMap.Height = (100 - 20) * 1.25

            End If

        End If

266     Call D3DDevice.Present(srcRect, ByVal 0, FrmRender.picMap.hWnd, ByVal 0)
268     viewport.Width = FrmMain.renderer.ScaleWidth
270     viewport.Height = FrmMain.renderer.ScaleHeight
272     viewport.MinZ = 0
274     viewport.MaxZ = 1
276     D3DDevice.SetViewport viewport
        '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
        '''''''''''''''''''''''''''''Guardo la imagen''''''''''''''''''''''''''''
        '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
278     Call FrmRender.Capturar_Imagen(FrmRender.picMap, FrmRender.picMap)

        'Si no existe la carpeta de MiniMapas, la hacemos.
280     If Not FileExist(App.Path & MAP_RENDER_FOLDER, vbDirectory) Then
282         Call MkDir(App.Path & MAP_RENDER_FOLDER)

        End If

284     If Not FileExist(App.Path & "\Mapas\", vbDirectory) Then
286         Call MkDir(App.Path & "\Mapas\")

        End If

288     If Not FileExist(App.Path & "\Recursos\", vbDirectory) Then
290         Call MkDir(App.Path & "\Recursos\")

        End If

292     If Not FileExist(App.Path & "\Recursos\minimapas\", vbDirectory) Then
294         Call MkDir(App.Path & "\Recursos\minimapas\")

        End If

296     If FrmRender.OptMinimapasWE.value = True Then
298         SavePicture FrmRender.picMap.Picture, App.Path & MAP_RENDER_FOLDER & FrmMain.MapPest(4).Caption & ".bmp"

        End If

300     If FrmRender.OptMapasMundo.value = True Then
302         SavePicture FrmRender.picMap.Picture, App.Path & "\Mapas\" & FrmMain.MapPest(4).Caption & ".bmp"

        End If

304     If FrmRender.OptMinimapas100.value = True Then
306         SavePicture FrmRender.picMap.Picture, App.Path & "\recursos\minimapas\" & FrmMain.MapPest(4).Caption & ".bmp"

        End If

        '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
        Exit Sub

End Sub

Public Function SaveMapMinimap(ByVal filePath As String) As Boolean
        On Error GoTo SaveMapMinimap_Err

        Dim mapViewport    As D3DVIEWPORT8
        Dim surfaceInfo    As D3DSURFACE_DESC
        Dim backSurface    As Direct3DSurface8
        Dim mapSurface     As Direct3DSurface8
        Dim minimapSurface As Direct3DSurface8
        Dim sourceRect     As RECT
        Dim minimapRect    As RECT
        Dim emptyPalette   As PALETTEENTRY
        Dim tileX          As Long
        Dim tileY          As Long
        Dim sceneStarted   As Boolean

100     mapViewport.Width = MAP_SURFACE_SIZE
102     mapViewport.Height = MAP_SURFACE_SIZE
104     mapViewport.MinZ = 0
106     mapViewport.MaxZ = 1
108     Call D3DDevice.SetViewport(mapViewport)
110     Call D3DDevice.Clear(0, ByVal 0, D3DCLEAR_TARGET, 0, 1#, 0)
112     Call D3DDevice.BeginScene
114     sceneStarted = True

116     Call DrawMinimapLayer(1, 0)
118     Call DrawMinimapLayer(2, 1)
120     Call DrawMinimapLayer(3, 1)

        'Objetos y capa 4 por fila, para respetar la profundidad
122     For tileY = YMinMapSize To YMaxMapSize
124         For tileX = XMinMapSize To XMaxMapSize
126             If MapData(tileX, tileY).objInfo.ObjIndex <> 0 Then Call DrawMinimapGrh(MapData(tileX, tileY).objGrh.grhIndex, tileX, tileY, 1)
128             Call DrawMinimapGrh(MapData(tileX, tileY).Graphic(4).grhIndex, tileX, tileY, 1)
130         Next tileX
132     Next tileY

134     Call DrawMinimapLayer(5, 1)
135     Call DrawMinimapTeleports

136     sceneStarted = False
138     Call D3DDevice.EndScene

        'Se copia a memoria y se reduce, sin depender de ninguna ventana
140     Set backSurface = D3DDevice.GetBackBuffer(0, D3DBACKBUFFER_TYPE_MONO)
142     Call backSurface.GetDesc(surfaceInfo)
144     Set mapSurface = D3DDevice.CreateImageSurface(MAP_SURFACE_SIZE, MAP_SURFACE_SIZE, surfaceInfo.Format)
146     Call D3DDevice.CopyRects(backSurface, ByVal 0&, 0, mapSurface, ByVal 0&)
148     Set minimapSurface = D3DDevice.CreateImageSurface(MINIMAP_SIZE, MINIMAP_SIZE, D3DFMT_X8R8G8B8)

150     sourceRect.Left = MINIMAP_BORDER_X * TilePixelWidth
152     sourceRect.top = MINIMAP_BORDER_Y * TilePixelHeight
154     sourceRect.Right = (XMaxMapSize - MINIMAP_BORDER_X) * TilePixelWidth
156     sourceRect.Bottom = (YMaxMapSize - MINIMAP_BORDER_Y) * TilePixelHeight
157     minimapRect.Right = MINIMAP_SIZE
        minimapRect.Bottom = MINIMAP_SIZE
158     Call D3DX.LoadSurfaceFromSurface(minimapSurface, ByVal 0&, minimapRect, mapSurface, ByVal 0&, sourceRect, D3DX_FILTER_TRIANGLE, 0)
160     Call D3DX.SaveSurfaceToFile(filePath, D3DXIFF_BMP, minimapSurface, emptyPalette, minimapRect)

162     Call RestoreRendererViewport
164     SaveMapMinimap = True

        Exit Function
SaveMapMinimap_Err:
166     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.SaveMapMinimap", Erl)
168     If sceneStarted Then Call D3DDevice.EndScene
170     Call RestoreRendererViewport
End Function

Private Sub RestoreRendererViewport()
        On Error GoTo RestoreRendererViewport_Err

        Dim rendererViewport As D3DVIEWPORT8

100     rendererViewport.Width = FrmMain.renderer.ScaleWidth
102     rendererViewport.Height = FrmMain.renderer.ScaleHeight
104     rendererViewport.MinZ = 0
106     rendererViewport.MaxZ = 1
108     Call D3DDevice.SetViewport(rendererViewport)

        Exit Sub
RestoreRendererViewport_Err:
110     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.RestoreRendererViewport", Erl)
End Sub

Private Sub DrawMinimapLayer(ByVal layerIndex As Long, ByVal center As Byte)
        On Error GoTo DrawMinimapLayer_Err

        Dim tileX As Long
        Dim tileY As Long

100     For tileY = YMinMapSize To YMaxMapSize
102         For tileX = XMinMapSize To XMaxMapSize
104             Call DrawMinimapGrh(MapData(tileX, tileY).Graphic(layerIndex).grhIndex, tileX, tileY, center)
106         Next tileX
108     Next tileY

        Exit Sub
DrawMinimapLayer_Err:
110     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.DrawMinimapLayer", Erl)
End Sub

'No usa Draw_Grh porque esa rutina puede borrar graficos rotos del mapa
Private Sub DrawMinimapGrh(ByVal grhIndex As Long, ByVal tileX As Long, ByVal tileY As Long, ByVal center As Byte)
        On Error GoTo DrawMinimapGrh_Err

        Dim frameGrh As Long
        Dim pixelX   As Long
        Dim pixelY   As Long

100     If grhIndex < 1 Or grhIndex > MaxGrhs Then Exit Sub
102     If GrhData(grhIndex).NumFrames < 1 Then Exit Sub

104     frameGrh = GrhData(grhIndex).Frames(1)
106     If frameGrh < 1 Or frameGrh > MaxGrhs Then Exit Sub

108     pixelX = (tileX - 1) * TilePixelWidth
110     pixelY = (tileY - 1) * TilePixelHeight

112     If center <> 0 Then
114         pixelX = pixelX - Int(GrhData(frameGrh).TileWidth * (TilePixelWidth \ 2)) + TilePixelWidth \ 2
116         pixelY = pixelY - Int(GrhData(frameGrh).TileHeight * TilePixelHeight) + TilePixelHeight
        End If

118     Call Device_Box_Textured_Render(frameGrh, pixelX, pixelY, GrhData(frameGrh).pixelWidth, GrhData(frameGrh).pixelHeight, COLOR_WHITE, GrhData(frameGrh).sX, GrhData(frameGrh).sY, False, 0)

        Exit Sub
DrawMinimapGrh_Err:
120     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.DrawMinimapGrh", Erl)
End Sub

Private Sub DrawMinimapTeleports()
        On Error GoTo DrawMinimapTeleports_Err

        Dim tileX As Long
        Dim tileY As Long

100     For tileY = YMinMapSize To YMaxMapSize
102         For tileX = XMinMapSize To XMaxMapSize
104             If MapData(tileX, tileY).particle_Index = TELEPORT_PARTICLE_INDEX Then Call DrawMinimapCircle(tileX, tileY)
106         Next tileX
108     Next tileY

        Exit Sub
DrawMinimapTeleports_Err:
110     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.DrawMinimapTeleports", Erl)
End Sub

Private Sub DrawMinimapCircle(ByVal tileX As Long, ByVal tileY As Long)
        On Error GoTo DrawMinimapCircle_Err

        Dim centerX     As Long
        Dim centerY     As Long
        Dim radius      As Long
        Dim stripOffset As Long
        Dim stripMiddle As Long
        Dim halfWidth   As Long

100     radius = (TELEPORT_MARK_TILES * TilePixelWidth) \ 2
102     centerX = (tileX - 1) * TilePixelWidth + TilePixelWidth \ 2
104     centerY = (tileY - 1) * TilePixelHeight + TilePixelHeight \ 2

106     For stripOffset = -radius To radius - TELEPORT_MARK_STRIP Step TELEPORT_MARK_STRIP
108         stripMiddle = stripOffset + TELEPORT_MARK_STRIP \ 2
110         halfWidth = CLng(Sqr(radius * radius - stripMiddle * stripMiddle))
112         Call Engine_Draw_Box(CInt(centerX - halfWidth), CInt(centerY + stripOffset), CInt(halfWidth * 2), CInt(TELEPORT_MARK_STRIP), TELEPORT_MARK_COLOR)
114     Next stripOffset

        Exit Sub
DrawMinimapCircle_Err:
116     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.DrawMinimapCircle", Erl)
End Sub

Private Sub RenderTileMark(ByVal markText As String, ByVal markColor As Long, ByVal tilePixelX As Long, ByVal tilePixelY As Long, ByRef slotIndex As Long)
    On Error GoTo RenderTileMark_Err

    Dim textWidth   As Long
    Dim slotColumn  As Long
    Dim slotRow     As Long
    Dim centerShift As Long

100     textWidth = Len(markText) * MARK_CHAR_WIDTH
102     slotColumn = slotIndex Mod MARK_COLUMNS
104     slotRow = slotIndex \ MARK_COLUMNS
106     centerShift = (MARK_SLOT_WIDTH - textWidth) \ 2

108     If centerShift < 0 Then centerShift = 0

110     Call Text_Render(font_list(1), markText, tilePixelY + MARK_BASE_OFFSET_Y - slotRow * MARK_ROW_HEIGHT, tilePixelX + slotColumn * MARK_SLOT_WIDTH + centerShift, textWidth + MARK_CLIP_PADDING, TILE_MARK_HEIGHT, markColor, DT_TOP Or DT_LEFT, True)
112     slotIndex = slotIndex + 1

        Exit Sub

RenderTileMark_Err:
114     Call RegistrarError(Err.Number, Err.Description, "clsDX8Engine.RenderTileMark", Erl)
        Resume Next

End Sub
