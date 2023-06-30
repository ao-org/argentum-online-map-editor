Attribute VB_Name = "modDirectDraw"

'**************************************************************
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'GNU General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'**************************************************************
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

Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

Public BodyData()     As BodyData

Public HeadData()     As HeadData

Public COLOR_WHITE(3) As Long

''
' modDirectDraw
'
' @remarks Funciones de DirectDraw y Visualizacion
' @author unkwown
' @version 0.0.20
' @date 20061015

Sub ConvertCPtoTP(ByVal viewPortX As Integer, _
                  ByVal viewPortY As Integer, _
                  ByRef tX As Byte, _
                  ByRef tY As Byte)

        '******************************************
        'Converts where the mouse is in the main window to a tile position. MUST be called eveytime the mouse moves.
        '******************************************
        On Error Resume Next

        '    If UserPos.X = 0 Then Exit Sub
        '    If UserPos.y = 0 Then Exit Sub
100     tX = UserPos.X + viewPortX \ 32 - FrmMain.renderer.ScaleWidth \ 64
102     tY = UserPos.y + viewPortY \ 32 - FrmMain.renderer.ScaleHeight \ 64
104     tX = tX - 1
        '    Debug.Print "X=" & tX
        '    Debug.Print "Y=" & tY

End Sub

Sub ConvertCPtoTPa(StartPixelLeft As Integer, _
                   StartPixelTop As Integer, _
                   ByVal cx As Single, _
                   ByVal cy As Single, _
                   tX As Integer, _
                   tY As Integer)
        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
    
        On Error GoTo ConvertCPtoTPa_Err
    
        Dim HWindowX As Integer

        Dim HWindowY As Integer

100     cx = cx - StartPixelLeft
102     cy = cy - StartPixelTop

104     HWindowX = (WindowTileWidth \ 2)
106     HWindowY = (WindowTileHeight \ 2)

        'Figure out X and Y tiles
108     cx = (cx \ TilePixelWidth)
110     cy = (cy \ TilePixelHeight)

112     If cx > HWindowX Then
114         cx = (cx - HWindowX)

        Else

116         If cx < HWindowX Then
118             cx = (0 - (HWindowX - cx))
            Else
120             cx = 0

            End If

        End If

122     If cy > HWindowY Then
124         cy = (0 - (HWindowY - cy))
        Else

126         If cy < HWindowY Then
128             cy = (cy - HWindowY)
            Else
130             cy = 0

            End If

        End If

132     tX = UserPos.X + cx
134     tY = UserPos.y + cy
    
        Exit Sub

ConvertCPtoTPa_Err:
136     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.ConvertCPtoTPa", Erl)

138     Resume Next
    
End Sub

Sub MakeChar(ByVal CharIndex As Integer, _
             ByVal Body As Integer, _
             ByVal Head As Integer, _
             ByVal Heading As Byte, _
             ByVal X As Integer, _
             ByVal y As Integer)

        On Error Resume Next

        'Apuntamos al ultimo Char
100     If CharIndex > LastChar Then LastChar = CharIndex
    
102     With CharList(CharIndex)

            'If the char wasn't allready active (we are rewritting it) don't increase char count
104         If .active = 0 Then NumChars = NumChars + 1
        
            '.iHead = Head
            '.iBody = Body
        
106         .Head = HeadData(Head)
108         .Body = BodyData(Body)
110         .Heading = Heading
        
            'Reset moving stats
112         .Moving = 0
114         .MoveOffsetX = 0
116         .MoveOffsetY = 0
        
            'Update position
118         .Pos.X = X
120         .Pos.y = y
        
            'Make active
122         .active = 1
      
        End With
    
        'Plot on map
124     MapData(X, y).CharIndex = CharIndex
126     bRefreshRadar = True ' GS
 
End Sub

Sub EraseChar(CharIndex As Integer)
    
        On Error GoTo EraseChar_Err

100     CharList(CharIndex).active = 0
    
        'Update lastchar
102     If CharIndex = LastChar Then

104         Do Until CharList(LastChar).active = 1
106             LastChar = LastChar - 1

108             If LastChar = 0 Then Exit Do
            Loop

        End If
    
110     MapData(CharList(CharIndex).Pos.X, CharList(CharIndex).Pos.y).CharIndex = 0
    
        'Remove char's dialog
    
112     Call ResetCharInfo(CharIndex)
    
        'Update NumChars
114     NumChars = NumChars - 1

116     bRefreshRadar = True
    
        Exit Sub

EraseChar_Err:
118     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.EraseChar", Erl)

120     Resume Next
    
End Sub

Sub ResetCharInfo(ByVal CharIndex As Integer)

        On Error Resume Next

100     If CharIndex = 0 Then Exit Sub

102     With CharList(CharIndex)
104         .active = 0
106         .Criminal = 0
108         .FxIndex = 0
110         .invisible = False

112         .Moving = 0
114         .muerto = False
116         .Nombre = ""
118         .pie = False
120         .Pos.X = 0
122         .Pos.y = 0

        End With

End Sub

Public Sub InitGrh(ByRef Grh As Grh, _
                   ByVal grhindex As Long, _
                   Optional ByVal Started As Byte = 2)

        '*****************************************************************
        'Sets up a grh. MUST be done before rendering
        '*****************************************************************
        On Error Resume Next

100     Grh.grhindex = grhindex

102     If Grh.grhindex = 0 Then Exit Sub
    
104     If Started = 2 Then
106         If GrhData(Grh.grhindex).NumFrames > 1 Then
108             Grh.Started = 1
            Else
110             Grh.Started = 0

            End If

        Else

            'Make sure the graphic can be started
112         If GrhData(Grh.grhindex).NumFrames = 1 Then Started = 0
114         Grh.Started = Started

        End If
    
116     If Grh.Started Then
118         Grh.Loops = INFINITE_LOOPS
        Else
120         Grh.Loops = 0

        End If
    
122     Grh.FrameCounter = 1
124     Grh.speed = GrhData(Grh.grhindex).speed

End Sub

Sub MoveCharbyHead(CharIndex As Integer, nHeading As Byte)
        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
    
        On Error GoTo MoveCharbyHead_Err
    
        Dim addx As Integer

        Dim addy As Integer

        Dim X    As Integer

        Dim y    As Integer

        Dim nX   As Integer

        Dim nY   As Integer

100     X = CharList(CharIndex).Pos.X
102     y = CharList(CharIndex).Pos.y

        'Figure out which way to move
104     Select Case nHeading

            Case NORTH
106             addy = -1

108         Case EAST
110             addx = 1

112         Case SOUTH
114             addy = 1
    
116         Case WEST
118             addx = -1
        
        End Select

120     nX = X + addx
122     nY = y + addy

124     MapData(nX, nY).CharIndex = CharIndex
126     CharList(CharIndex).Pos.X = nX
128     CharList(CharIndex).Pos.y = nY
130     MapData(X, y).CharIndex = 0

132     CharList(CharIndex).Moving = 1
134     CharList(CharIndex).Heading = nHeading
    
        Exit Sub

MoveCharbyHead_Err:
136     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.MoveCharbyHead", Erl)

138     Resume Next
    
End Sub

Sub MoveCharbyPos(ByVal CharIndex As Integer, ByVal nX As Integer, ByVal nY As Integer)

        On Error Resume Next

        Dim X        As Integer

        Dim y        As Integer

        Dim addx     As Integer

        Dim addy     As Integer

        Dim nHeading As E_Heading
    
100     With CharList(CharIndex)
102         X = .Pos.X
104         y = .Pos.y
               
106         addx = nX - X
108         addy = nY - y
        
110         If Sgn(addx) = 1 Then
112             nHeading = E_Heading.EAST

            End If
        
114         If Sgn(addx) = -1 Then
116             nHeading = E_Heading.WEST

            End If
        
118         If Sgn(addy) = -1 Then
120             nHeading = E_Heading.NORTH

            End If
        
122         If Sgn(addy) = 1 Then
124             nHeading = E_Heading.SOUTH

            End If
        
126         MapData(nX, nY).CharIndex = CharIndex
128         .Pos.X = nX
130         .Pos.y = nY
132         MapData(X, y).CharIndex = 0

134         .Moving = 1
136         .Heading = nHeading
        
138         .scrollDirectionX = Sgn(addx)
140         .scrollDirectionY = Sgn(addy)

142         bRefreshRadar = True ' GS

        End With
    
End Sub

Function NextOpenChar() As Integer
        '*****************************************************************
        'Finds next open char slot in CharList
        '*****************************************************************
    
        On Error GoTo NextOpenChar_Err
    
        Dim loopc As Integer

100     loopc = 1

102     Do While CharList(loopc).active
104         loopc = loopc + 1
        Loop

106     NextOpenChar = loopc
    
        Exit Function

NextOpenChar_Err:
108     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.NextOpenChar", Erl)

110     Resume Next
    
End Function

Function LegalPos(X As Integer, y As Integer) As Boolean
        '*************************************************
        'Author: Unkwown
        'Last modified: 28/05/06 - GS
        '*************************************************
    
        On Error GoTo LegalPos_Err
    
100     LegalPos = True
    
        'Check to see if its out of bounds
102     If X - 12 < YMinMapSize Or X - 12 > XMaxMapSize Or y - 9 < YMinMapSize Or y - 9 > YMaxMapSize Then
104         LegalPos = False
            Exit Function

        End If
    
        'Check to see if its blocked
106     If X > XMaxMapSize Or X < XMinMapSize Then Exit Function
108     If y > YMaxMapSize Or y < YMinMapSize Then Exit Function
    
        'Check for character
110     If MapData(X, y).CharIndex > 0 Then
112         LegalPos = False
            Exit Function

        End If
    
        'Tile Bloqueado? (todo bloqueado)
114     If MapData(X, y).Blocked > 0 Then
116         LegalPos = False
            Exit Function

        End If
    
        Exit Function

LegalPos_Err:
118     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.LegalPos", Erl)

120     Resume Next
    
End Function

Function InMapLegalBounds(X As Integer, y As Integer) As Boolean
        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
    
        On Error GoTo InMapLegalBounds_Err

100     If X < MinXBorder Or X > MaxXBorder Or y < MinYBorder Or y > MaxYBorder Then
102         InMapLegalBounds = False
            Exit Function

        End If

104     InMapLegalBounds = True
    
        Exit Function

InMapLegalBounds_Err:
106     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.InMapLegalBounds", Erl)

108     Resume Next
    
End Function

Function InMapBounds(X As Integer, y As Integer) As Boolean
        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
    
        On Error GoTo InMapBounds_Err

100     If X < XMinMapSize Or X > XMaxMapSize Or y < YMinMapSize Or y > YMaxMapSize Then
102         InMapBounds = False
            Exit Function

        End If

104     InMapBounds = True
    
        Exit Function

InMapBounds_Err:
106     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.InMapBounds", Erl)

108     Resume Next
    
End Function

Public Sub Grh_Render_To_Hdcok(ByRef pic As PictureBox, _
                               ByVal grhindex As Long, _
                               ByVal screen_x As Integer, _
                               ByVal screen_y As Integer, _
                               Optional ByVal Alpha As Integer = False)
    
        On Error GoTo Grh_Render_To_Hdcok_Err

100     If grhindex = 0 Then Exit Sub

        'Public Sub Draw_Grh_Picture(ByVal grh As Long, ByVal pic As PictureBox, _
         ByVal X As Integer, ByVal Y As Integer, _
         ByVal alpha As Boolean, ByVal angle As Single, _
         Optional ByVal ModSizeX2 As Byte = 0, Optional ByVal color As Long = -1)

        Static Piture As RECT

102     With Piture
104         .Left = 0
106         .Top = 0

108         .Bottom = pic.ScaleHeight
110         .Right = pic.ScaleWidth

        End With

        Dim s(3) As Long

112     s(0) = -1
114     s(1) = -1
116     s(2) = -1
118     s(3) = -1

120     D3DDevice.Clear 0, ByVal 0, D3DCLEAR_TARGET, 0, 0, 0
122     D3DDevice.BeginScene
124     engine.Device_Box_Textured_Render grhindex, screen_x, screen_y, GrhData(grhindex).pixelWidth, GrhData(grhindex).pixelHeight, s, GrhData(grhindex).sX, GrhData(grhindex).sY, Alpha, 0
                           
126     D3DDevice.EndScene
128     D3DDevice.Present Piture, ByVal 0, pic.hWnd, ByVal 0
    
        Exit Sub

Grh_Render_To_Hdcok_Err:
130     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.Grh_Render_To_Hdcok", Erl)

132     Resume Next
    
End Sub

Public Sub Grh_Render_To_HdcPNG(ByRef pic As PictureBox, _
                                ByVal grhindex As Long, _
                                ByVal screen_x As Integer, _
                                ByVal screen_y As Integer, _
                                Optional ByVal Alpha As Integer = False)
    
        On Error GoTo Grh_Render_To_HdcPNG_Err

100     If grhindex = 0 Then Exit Sub

        'Public Sub Draw_Grh_Picture(ByVal grh As Long, ByVal pic As PictureBox, _
         ByVal X As Integer, ByVal Y As Integer, _
         ByVal alpha As Boolean, ByVal angle As Single, _
         Optional ByVal ModSizeX2 As Byte = 0, Optional ByVal color As Long = -1)

        Static Piture As RECT

102     With Piture
104         .Left = 0
106         .Top = 0

108         .Bottom = pic.ScaleHeight
110         .Right = pic.ScaleWidth

        End With

        Dim s(3) As Long

112     s(0) = -1
114     s(1) = -1
116     s(2) = -1
118     s(3) = -1

        ' D3DDevice.Clear 0, ByVal 0, D3DCLEAR_TARGET, 0, 0, 0
120     D3DDevice.BeginScene
122     engine.Device_Box_Textured_Render grhindex, screen_x, screen_y, GrhData(grhindex).pixelWidth, GrhData(grhindex).pixelHeight, s, GrhData(grhindex).sX, GrhData(grhindex).sY, Alpha, 0
                           
124     D3DDevice.EndScene
126     D3DDevice.Present Piture, ByVal 0, pic.hWnd, ByVal 0
    
        Exit Sub

Grh_Render_To_HdcPNG_Err:
128     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.Grh_Render_To_HdcPNG", Erl)

130     Resume Next
    
End Sub

Public Sub Grh_Render_To_Hdc(ByRef pic As PictureBox, _
                             ByVal grhindex As Long, _
                             ByVal screen_x As Integer, _
                             ByVal screen_y As Integer, _
                             Optional ByVal Alpha As Integer = False, _
                             Optional ByVal ClearColor As Long = &O0)
    
        On Error GoTo Grh_Render_To_Hdc_Err

100     If grhindex = 0 Then Exit Sub

        Static Picture As RECT

102     With Picture
104         .Left = 0
106         .Top = 0

108         .Bottom = pic.ScaleHeight
110         .Right = pic.ScaleWidth

        End With
    
112     If GrhData(grhindex).NumFrames > 1 Then
114         grhindex = GrhData(grhindex).Frames(1)

        End If

116     Call D3DDevice.BeginScene
118     Call D3DDevice.Clear(0, ByVal 0, D3DCLEAR_TARGET, ClearColor, 1#, 0)
    
120     engine.Device_Box_Textured_Render grhindex, screen_x, screen_y, GrhData(grhindex).pixelWidth, GrhData(grhindex).pixelHeight, COLOR_WHITE, GrhData(grhindex).sX, GrhData(grhindex).sY, Alpha, 0

122     Call D3DDevice.EndScene
124     Call D3DDevice.Present(Picture, ByVal 0, pic.hWnd, ByVal 0)
    
        Exit Sub

Grh_Render_To_Hdc_Err:
126     Call RegistrarError(Err.Number, Err.Description, "Grh_Render_To_Hdc", Erl)

128     Resume Next

End Sub

Public Sub Grh_Render_To_HdcSinBorrar(ByRef pic As PictureBox, _
                                      ByVal grhindex As Long, _
                                      ByVal screen_x As Integer, _
                                      ByVal screen_y As Integer, _
                                      Optional ByVal Alpha As Integer = False)
    
        On Error GoTo Grh_Render_To_HdcSinBorrar_Err

100     If grhindex = 0 Then Exit Sub

        Static Picture As RECT

102     With Picture
104         .Left = 0
106         .Top = 0

108         .Bottom = pic.ScaleHeight
110         .Right = pic.ScaleWidth

        End With

112     Call D3DDevice.BeginScene
    
114     engine.Device_Box_Textured_Render grhindex, screen_x, screen_y, GrhData(grhindex).pixelWidth, GrhData(grhindex).pixelHeight, COLOR_WHITE, GrhData(grhindex).sX, GrhData(grhindex).sY, Alpha, 0

116     Call D3DDevice.EndScene
118     Call D3DDevice.Present(Picture, ByVal 0, pic.hWnd, ByVal 0)
    
        Exit Sub

Grh_Render_To_HdcSinBorrar_Err:
120     Call RegistrarError(Err.Number, Err.Description, "TileEngine.Grh_Render_To_HdcSinBorrar", Erl)

122     Resume Next
    
End Sub

' [Loopzer]
Public Sub DePegar()
        '*************************************************
        'Author: Loopzer
        'Last modified: 21/11/07
        '*************************************************
    
        On Error GoTo DePegar_Err
    
        Dim X As Integer

        Dim y As Integer

100     For X = 0 To DeSeleccionAncho - 1
102         For y = 0 To DeSeleccionAlto - 1
104             MapData(X + DeSeleccionOX, y + DeSeleccionOY) = DeSeleccionMap(X, y)
            Next
        Next
    
        Exit Sub

DePegar_Err:
106     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.DePegar", Erl)

108     Resume Next
    
End Sub

Public Sub PegarSeleccion() '(mx As Integer, my As Integer)
        '*************************************************
        'Author: Loopzer
        'Last modified: 21/11/07
        '*************************************************
        'podria usar copy mem , pero por las dudas no XD
    
        On Error GoTo PegarSeleccion_Err
    
        Static UltimoX As Integer

        Static UltimoY As Integer

        'If UltimoX = SobreX And UltimoY = SobreY Then Exit Sub
100     UltimoX = SobreX
102     UltimoY = SobreY

        Dim X As Integer

        Dim y As Integer

104     DeSeleccionAncho = SeleccionAncho
106     DeSeleccionAlto = SeleccionAlto
108     DeSeleccionOX = SobreX
110     DeSeleccionOY = SobreY
    
        'Debug.Print SobreX
        'Debug.Print SobreY
    
112     ReDim DeSeleccionMap(DeSeleccionAncho, DeSeleccionAlto) As MapBlock
    
114     For X = 0 To DeSeleccionAncho - 1
116         For y = 0 To DeSeleccionAlto - 1

118             If y + SobreY > 100 Then Exit For
120             If X + SobreX > 100 Then Exit For
                'NO copia tile exit - LADDER
  
122             DeSeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
124             DeSeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
126             DeSeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y
128             DeSeleccionMap(X, y) = MapData(X + SobreX, y + SobreY)

130             MapData(X + SobreX, y + SobreY).NPCIndex = 0 'NO copia NPC
            Next
        Next

132     For X = 0 To SeleccionAncho - 1
134         For y = 0 To SeleccionAlto - 1

136             If y + SobreY > 100 Then Exit For
138             If X + SobreX > 100 Then Exit For
                'NO copia tile exit - LADDER
140             SeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
142             SeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
144             SeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y
        
146             MapData(X + SobreX, y + SobreY) = SeleccionMap(X, y)
148             MapData(X + SobreX, y + SobreY).NPCIndex = 0 'NO copia NPC

            Next
        Next
150     Seleccionando = False
152     Call DibujarMiniMapa
154     MapInfo.Changed = 1
        Exit Sub

PegarSeleccion_Err:
156     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.PegarSeleccion", Erl)

158     Resume Next
    
End Sub

Public Sub PegarSeleccionCapa1()

        On Error GoTo PegarSeleccionCapa1_Err
    
100     Call modEdicion.Deshacer_Add("Pegar Selección")
    
        Static UltimoX As Integer

        Static UltimoY As Integer

102     UltimoX = SobreX
104     UltimoY = SobreY

        Dim X As Integer

        Dim y As Integer

106     DeSeleccionAncho = SeleccionAncho
108     DeSeleccionAlto = SeleccionAlto
110     DeSeleccionOX = SobreX
112     DeSeleccionOY = SobreY
    
114     ReDim DeSeleccionMap(DeSeleccionAncho, DeSeleccionAlto) As MapBlock
    
116     For X = 0 To DeSeleccionAncho - 1
118         For y = 0 To DeSeleccionAlto - 1

120             If y + SobreY > 100 Then Exit For
122             If X + SobreX > 100 Then Exit For
124             DeSeleccionMap(X, y).OBJInfo.objindex = MapData(X + SobreX, y + SobreY).OBJInfo.objindex
126             DeSeleccionMap(X, y).OBJInfo.Amount = MapData(X + SobreX, y + SobreY).OBJInfo.Amount
128             DeSeleccionMap(X, y).ObjGrh.grhindex = MapData(X + SobreX, y + SobreY).ObjGrh.grhindex
            
130             DeSeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
132             DeSeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
134             DeSeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y
136             DeSeleccionMap(X, y) = MapData(X + SobreX, y + SobreY)

138             MapData(X + SobreX, y + SobreY).NPCIndex = 0 'NO copia NPC
            Next
        Next

140     For X = 0 To SeleccionAncho - 1
142         For y = 0 To SeleccionAlto - 1

144             If y + SobreY > 100 Then Exit For
146             If X + SobreX > 100 Then Exit For
148             SeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
150             SeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
152             SeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y
154             SeleccionMap(X, y).OBJInfo.objindex = MapData(X + SobreX, y + SobreY).OBJInfo.objindex
156             SeleccionMap(X, y).OBJInfo.Amount = MapData(X + SobreX, y + SobreY).OBJInfo.Amount
158             SeleccionMap(X, y).ObjGrh.grhindex = MapData(X + SobreX, y + SobreY).ObjGrh.grhindex
        
160             MapData(X + SobreX, y + SobreY).Graphic(1).grhindex = SeleccionMap(X, y).Graphic(1).grhindex
162             MapData(X + SobreX, y + SobreY).NPCIndex = 0
            Next
        Next
164     MapInfo.Changed = 1
        'Seleccionando = False
   
        Exit Sub

PegarSeleccionCapa1_Err:
166     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.PegarSeleccionCapa1", Erl)

168     Resume Next
    
End Sub

Public Sub PegarSeleccionCapa2()
    
        On Error GoTo PegarSeleccionCapa2_Err

100     Call modEdicion.Deshacer_Add("Pegar Selección")

        Static UltimoX As Integer

        Static UltimoY As Integer

102     UltimoX = SobreX
104     UltimoY = SobreY

        Dim X As Integer

        Dim y As Integer

106     DeSeleccionAncho = SeleccionAncho
108     DeSeleccionAlto = SeleccionAlto
110     DeSeleccionOX = SobreX
112     DeSeleccionOY = SobreY

114     ReDim DeSeleccionMap(DeSeleccionAncho, DeSeleccionAlto) As MapBlock

116     For X = 0 To DeSeleccionAncho - 1
118         For y = 0 To DeSeleccionAlto - 1

120             If y + SobreY > 100 Then Exit For
122             If X + SobreX > 100 Then Exit For
124             DeSeleccionMap(X, y).OBJInfo.objindex = MapData(X + SobreX, y + SobreY).OBJInfo.objindex
126             DeSeleccionMap(X, y).OBJInfo.Amount = MapData(X + SobreX, y + SobreY).OBJInfo.Amount
128             DeSeleccionMap(X, y).ObjGrh.grhindex = MapData(X + SobreX, y + SobreY).ObjGrh.grhindex

130             DeSeleccionMap(X, y).Graphic(1).grhindex = MapData(X + SobreX, y + SobreY).Graphic(1).grhindex
                '            DeSeleccionMap(X, y).Graphic(3).grhindex = MapData(X + SobreX, y + SobreY).Graphic(3).grhindex
                'DeSeleccionMap(X, Y).Graphic(4).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(4).grhindex

132             DeSeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
134             DeSeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
136             DeSeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y
138             DeSeleccionMap(X, y) = MapData(X + SobreX, y + SobreY)

140             MapData(X + SobreX, y + SobreY).NPCIndex = 0
142             MapData(X + SobreX, y + SobreY).Blocked = 0
            Next
        Next

144     For X = 0 To SeleccionAncho - 1
146         For y = 0 To SeleccionAlto - 1

148             If y + SobreY > 100 Then Exit For
150             If X + SobreX > 100 Then Exit For

152             SeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
154             SeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
156             SeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y

158             SeleccionMap(X, y).OBJInfo.objindex = MapData(X + SobreX, y + SobreY).OBJInfo.objindex
160             SeleccionMap(X, y).OBJInfo.Amount = MapData(X + SobreX, y + SobreY).OBJInfo.Amount
162             SeleccionMap(X, y).ObjGrh.grhindex = MapData(X + SobreX, y + SobreY).ObjGrh.grhindex
            
164             SeleccionMap(X, y).Graphic(1).grhindex = MapData(X + SobreX, y + SobreY).Graphic(1).grhindex
                '            SeleccionMap(X, y).Graphic(3).grhindex = MapData(X + SobreX, y + SobreY).Graphic(3).grhindex
                ' SeleccionMap(X, Y).Graphic(4).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(4).grhindex
            
166             MapData(X + SobreX, y + SobreY) = SeleccionMap(X, y)
168             MapData(X + SobreX, y + SobreY).NPCIndex = 0
170             MapData(X + SobreX, y + SobreY).Blocked = 0

172         Next y
174     Next X

176     MapInfo.Changed = 1
        'Seleccionando = False
        Exit Sub

PegarSeleccionCapa2_Err:
178     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.PegarSeleccionCapa2", Erl)

180     Resume Next
    
End Sub

Public Sub PegarSeleccionCapa3()
    
        On Error GoTo PegarSeleccionCapa3_Err

100     Call modEdicion.Deshacer_Add("Pegar Selección")

        Static UltimoX As Integer

        Static UltimoY As Integer

102     UltimoX = SobreX
104     UltimoY = SobreY

        Dim X As Integer

        Dim y As Integer

106     DeSeleccionAncho = SeleccionAncho
108     DeSeleccionAlto = SeleccionAlto
110     DeSeleccionOX = SobreX
112     DeSeleccionOY = SobreY

114     ReDim DeSeleccionMap(DeSeleccionAncho, DeSeleccionAlto) As MapBlock

116     For X = 0 To DeSeleccionAncho - 1
118         For y = 0 To DeSeleccionAlto - 1

120             If y + SobreY > 100 Then Exit For
122             If X + SobreX > 100 Then Exit For
124             DeSeleccionMap(X, y).OBJInfo.objindex = MapData(X + SobreX, y + SobreY).OBJInfo.objindex
126             DeSeleccionMap(X, y).OBJInfo.Amount = MapData(X + SobreX, y + SobreY).OBJInfo.Amount
128             DeSeleccionMap(X, y).ObjGrh.grhindex = MapData(X + SobreX, y + SobreY).ObjGrh.grhindex

130             DeSeleccionMap(X, y).Graphic(1).grhindex = MapData(X + SobreX, y + SobreY).Graphic(1).grhindex
                '            DeSeleccionMap(X, y).Graphic(2).grhindex = MapData(X + SobreX, y + SobreY).Graphic(2).grhindex
                'DeSeleccionMap(X, Y).Graphic(4).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(4).grhindex

132             DeSeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
134             DeSeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
136             DeSeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y
138             DeSeleccionMap(X, y) = MapData(X + SobreX, y + SobreY)

140             MapData(X + SobreX, y + SobreY).NPCIndex = 0
142             MapData(X + SobreX, y + SobreY).Blocked = 0
            Next
        Next

144     For X = 0 To SeleccionAncho - 1
146         For y = 0 To SeleccionAlto - 1

148             If y + SobreY > 100 Then Exit For
150             If X + SobreX > 100 Then Exit For

152             SeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
154             SeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
156             SeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y

158             SeleccionMap(X, y).OBJInfo.objindex = MapData(X + SobreX, y + SobreY).OBJInfo.objindex
160             SeleccionMap(X, y).OBJInfo.Amount = MapData(X + SobreX, y + SobreY).OBJInfo.Amount
162             SeleccionMap(X, y).ObjGrh.grhindex = MapData(X + SobreX, y + SobreY).ObjGrh.grhindex
            
164             SeleccionMap(X, y).Graphic(1).grhindex = MapData(X + SobreX, y + SobreY).Graphic(1).grhindex
                '            SeleccionMap(X, y).Graphic(2).grhindex = MapData(X + SobreX, y + SobreY).Graphic(2).grhindex
                'SeleccionMap(X, Y).Graphic(4).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(4).grhindex
            
166             MapData(X + SobreX, y + SobreY) = SeleccionMap(X, y)
168             MapData(X + SobreX, y + SobreY).NPCIndex = 0
170             MapData(X + SobreX, y + SobreY).Blocked = 0

172         Next y
174     Next X

176     MapInfo.Changed = 1
        'Seleccionando = False
        Exit Sub

PegarSeleccionCapa3_Err:
178     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.PegarSeleccionCapa3", Erl)

180     Resume Next
    
End Sub

Public Sub PegarSeleccionCapa4()
    
    '    On Error GoTo PegarSeleccionCapa4_Err
    '
    '    Call modEdicion.Deshacer_Add("Pegar Selección")
    '
    '    Static UltimoX As Integer
    '    Static UltimoY As Integer
    '    UltimoX = SobreX
    '    UltimoY = SobreY
    '    Dim X As Integer
    '    Dim Y As Integer
    '    DeSeleccionAncho = SeleccionAncho
    '    DeSeleccionAlto = SeleccionAlto
    '    DeSeleccionOX = SobreX
    '    DeSeleccionOY = SobreY
    '
    '    ReDim DeSeleccionMap(DeSeleccionAncho, DeSeleccionAlto) As MapBlock
    '
    '    For X = 0 To DeSeleccionAncho - 1
    '        For Y = 0 To DeSeleccionAlto - 1
    '
    '            If Y + SobreY > 100 Then Exit For
    '            If X + SobreX > 100 Then Exit For
    '            DeSeleccionMap(X, Y).OBJInfo.objindex = MapData(X + SobreX, Y + SobreY).OBJInfo.objindex
    '            DeSeleccionMap(X, Y).OBJInfo.Amount = MapData(X + SobreX, Y + SobreY).OBJInfo.Amount
    '            DeSeleccionMap(X, Y).ObjGrh.grhindex = MapData(X + SobreX, Y + SobreY).ObjGrh.grhindex
    '
    '            DeSeleccionMap(X, Y).Graphic(1).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(1).grhindex
    '            DeSeleccionMap(X, Y).Graphic(2).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(2).grhindex
    '            DeSeleccionMap(X, Y).Graphic(3).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(3).grhindex
    '
    '            DeSeleccionMap(X, Y).TileExit.Map = MapData(X + SobreX, Y + SobreY).TileExit.Map
    '            DeSeleccionMap(X, Y).TileExit.X = MapData(X + SobreX, Y + SobreY).TileExit.X
    '            DeSeleccionMap(X, Y).TileExit.Y = MapData(X + SobreX, Y + SobreY).TileExit.Y
    '            DeSeleccionMap(X, Y) = MapData(X + SobreX, Y + SobreY)
    '
    '            MapData(X + SobreX, Y + SobreY).NPCIndex = 0
    '            MapData(X + SobreX, Y + SobreY).Blocked = 0
    '        Next
    '    Next
    '
    '    For X = 0 To SeleccionAncho - 1
    '        For Y = 0 To SeleccionAlto - 1
    '
    '            If Y + SobreY > 100 Then Exit For
    '            If X + SobreX > 100 Then Exit For
    '
    '            SeleccionMap(X, Y).TileExit.Map = MapData(X + SobreX, Y + SobreY).TileExit.Map
    '            SeleccionMap(X, Y).TileExit.X = MapData(X + SobreX, Y + SobreY).TileExit.X
    '            SeleccionMap(X, Y).TileExit.Y = MapData(X + SobreX, Y + SobreY).TileExit.Y
    '
    '            SeleccionMap(X, Y).OBJInfo.objindex = MapData(X + SobreX, Y + SobreY).OBJInfo.objindex
    '            SeleccionMap(X, Y).OBJInfo.Amount = MapData(X + SobreX, Y + SobreY).OBJInfo.Amount
    '            SeleccionMap(X, Y).ObjGrh.grhindex = MapData(X + SobreX, Y + SobreY).ObjGrh.grhindex
    '
    '            SeleccionMap(X, Y).Graphic(1).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(1).grhindex
    '            SeleccionMap(X, Y).Graphic(2).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(2).grhindex
    '            SeleccionMap(X, Y).Graphic(3).grhindex = MapData(X + SobreX, Y + SobreY).Graphic(3).grhindex
    '
    '            MapData(X + SobreX, Y + SobreY) = SeleccionMap(X, Y)
    '            MapData(X + SobreX, Y + SobreY).NPCIndex = 0
    '            MapData(X + SobreX, Y + SobreY).Blocked = 0
    '
    '        Next Y
    '    Next X
    '    MapInfo.Changed = 1
    '    'Seleccionando = False
    '  Exit Sub
    '
    'PegarSeleccionCapa4_Err:
    '    Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.PegarSeleccionCapa4", Erl)
    '    Resume Next
    
End Sub

Public Sub PegarSeleccionCasa() '(mx As Integer, my As Integer)
        '*************************************************
        'Author: Loopzer
        'Last modified: 21/11/07
        '*************************************************
        'podria usar copy mem , pero por las dudas no XD
    
        On Error GoTo PegarSeleccionCasa_Err
    
        Static UltimoX As Integer

        Static UltimoY As Integer

        'If UltimoX = SobreX And UltimoY = SobreY Then Exit Sub
100     UltimoX = SobreX
102     UltimoY = SobreY

        Dim X As Integer

        Dim y As Integer

104     DeSeleccionAncho = SeleccionAncho
106     DeSeleccionAlto = SeleccionAlto
108     DeSeleccionOX = SobreX
110     DeSeleccionOY = SobreY
    
        'Debug.Print SobreX
        'Debug.Print SobreY
    
112     ReDim DeSeleccionMap(DeSeleccionAncho, DeSeleccionAlto) As MapBlock
    
114     For X = 0 To DeSeleccionAncho - 1
116         For y = 0 To DeSeleccionAlto - 1

118             If y + SobreY > 100 Then Exit For
120             If X + SobreX > 100 Then Exit For
                'NO copia tile exit - LADDER
  
122             DeSeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
124             DeSeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
126             DeSeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y
128             DeSeleccionMap(X, y) = MapData(X + SobreX, y + SobreY)

130             MapData(X + SobreX, y + SobreY).NPCIndex = 0 'NO copia NPC

            Next
        Next

132     For X = 0 To SeleccionAncho - 1
134         For y = 0 To SeleccionAlto - 1

136             If y + SobreY > 100 Then Exit For
138             If X + SobreX > 100 Then Exit For
                'NO copia tile exit - LADDER
140             SeleccionMap(X, y).TileExit.Map = MapData(X + SobreX, y + SobreY).TileExit.Map
142             SeleccionMap(X, y).TileExit.X = MapData(X + SobreX, y + SobreY).TileExit.X
144             SeleccionMap(X, y).TileExit.y = MapData(X + SobreX, y + SobreY).TileExit.y
        
146             MapData(X + SobreX, y + SobreY) = SeleccionMap(X, y)
148             MapData(X + SobreX, y + SobreY).NPCIndex = 0 'NO copia NPC

            Next
        Next
150     Seleccionando = False
152     Call DibujarMiniMapa
154     MapInfo.Changed = 1
    
        Exit Sub

PegarSeleccionCasa_Err:
156     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.PegarSeleccionCasa", Erl)

158     Resume Next
    
End Sub

Public Sub AccionSeleccion()

100     Working = True

        '*************************************************
        'Author: Loopzera
        'Last modified: 21/11/07
        '*************************************************
        On Error Resume Next

        Dim X As Integer

        Dim y As Integer

102     SeleccionAncho = Abs(SeleccionIX - SeleccionFX) + 1
104     SeleccionAlto = Abs(SeleccionIY - SeleccionFY) + 1
106     DeSeleccionAncho = SeleccionAncho
108     DeSeleccionAlto = SeleccionAlto
110     DeSeleccionOX = SeleccionIX
112     DeSeleccionOY = SeleccionIY
114     ReDim DeSeleccionMap(DeSeleccionAncho, DeSeleccionAlto) As MapBlock
    
116     For X = 0 To SeleccionAncho - 1
118         For y = 0 To SeleccionAlto - 1
120             DeSeleccionMap(X, y) = MapData(X + SeleccionIX, y + SeleccionIY)
            Next
        Next

122     For X = 0 To SeleccionAncho - 1
124         For y = 0 To SeleccionAlto - 1
126             ClickEdit vbLeftButton, SeleccionIX + X, SeleccionIY + y, False
            Next
        Next
128     Seleccionando = False
130     Call AddtoRichTextBox(FrmMain.RichTextBox1, "Tarea finalizada.", 255, 0, 0, False, True, False)
132     Working = False
134     Call DibujarMiniMapa

End Sub

Public Sub BlockearSeleccion()
        '*************************************************
        'Author: Loopzer
        'Last modified: 21/11/07
        '*************************************************
    
        On Error GoTo BlockearSeleccion_Err
    
        Dim X     As Integer

        Dim y     As Integer

        Dim vacio As MapBlock

100     SeleccionAncho = Abs(SeleccionIX - SeleccionFX) + 1
102     SeleccionAlto = Abs(SeleccionIY - SeleccionFY) + 1
104     DeSeleccionAncho = SeleccionAncho
106     DeSeleccionAlto = SeleccionAlto
108     DeSeleccionOX = SeleccionIX
110     DeSeleccionOY = SeleccionIY
112     ReDim DeSeleccionMap(DeSeleccionAncho, DeSeleccionAlto) As MapBlock
    
114     For X = 0 To SeleccionAncho - 1
116         For y = 0 To SeleccionAlto - 1
118             DeSeleccionMap(X, y) = MapData(X + SeleccionIX, y + SeleccionIY)
            Next
        Next

120     For X = 0 To SeleccionAncho - 1
122         For y = 0 To SeleccionAlto - 1

124             If MapData(X + SeleccionIX, y + SeleccionIY).Blocked > 0 Then
126                 MapData(X + SeleccionIX, y + SeleccionIY).Blocked = 0
                Else
128                 MapData(X + SeleccionIX, y + SeleccionIY).Blocked = &HF

                End If

            Next
        Next
130     Seleccionando = False
    
        Exit Sub

BlockearSeleccion_Err:
132     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.BlockearSeleccion", Erl)

134     Resume Next
    
End Sub

Public Sub CortarSeleccion()
        '*************************************************
        'Author: Loopzer
        'Last modified: 21/11/07
        '*************************************************
    
        On Error GoTo CortarSeleccion_Err
    
100     CopiarSeleccion

        Dim X     As Integer

        Dim y     As Integer

        Dim vacio As MapBlock

102     DeSeleccionAncho = SeleccionAncho
104     DeSeleccionAlto = SeleccionAlto
106     DeSeleccionOX = SeleccionIX
108     DeSeleccionOY = SeleccionIY
110     ReDim DeSeleccionMap(DeSeleccionAncho, DeSeleccionAlto) As MapBlock
    
112     For X = 0 To SeleccionAncho - 1
114         For y = 0 To SeleccionAlto - 1
116             DeSeleccionMap(X, y) = MapData(X + SeleccionIX, y + SeleccionIY)
            Next
        Next

118     For X = 0 To SeleccionAncho - 1
120         For y = 0 To SeleccionAlto - 1
122             MapData(X + SeleccionIX, y + SeleccionIY) = vacio
            Next
        Next
124     Seleccionando = False
126     Call DibujarMiniMapa
    
        Exit Sub

CortarSeleccion_Err:
128     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.CortarSeleccion", Erl)

130     Resume Next
    
End Sub

Public Sub CopiarSeleccionCasa()
        '*************************************************
        'Author: Loopzer
        'Last modified: 21/11/07
        '*************************************************
        'podria usar copy mem , pero por las dudas no XD
    
        On Error GoTo CopiarSeleccionCasa_Err
    
100     SeleccionIX = 65
102     SeleccionFX = 74
    
104     SeleccionIY = 23
106     SeleccionFY = 30
    
        Dim X As Integer

        Dim y As Integer

        'Debug.Print
108     Seleccionando = False
110     SeleccionAncho = Abs(SeleccionIX - SeleccionFX) + 1
112     SeleccionAlto = Abs(SeleccionIY - SeleccionFY) + 1
    
        '    Debug.Print SeleccionIX
        '    Debug.Print SeleccionFX
        '
        '    Debug.Print SeleccionIY
        '    Debug.Print SeleccionFY
    
114     ReDim SeleccionMap(SeleccionAncho, SeleccionAlto) As MapBlock

116     For X = 0 To SeleccionAncho - 1
118         For y = 0 To SeleccionAlto - 1
120             SeleccionMap(X, y) = MapData(X + SeleccionIX, y + SeleccionIY)
            Next
        Next
        'MapInfo.Changed = 1
    
        Exit Sub

CopiarSeleccionCasa_Err:
122     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.CopiarSeleccionCasa", Erl)

124     Resume Next
    
End Sub

Public Sub CopiarSeleccion()

        '*************************************************
        'Author: Loopzer
        'Last modified: 21/11/07
        '*************************************************
        'podria usar copy mem , pero por las dudas no XD
        '<EhHeader>
        On Error GoTo CopiarSeleccion_Err

        '</EhHeader>

        Dim X As Integer

        Dim y As Integer

100     Seleccionando = False
102     SeleccionAncho = Abs(SeleccionIX - SeleccionFX) + 1
104     SeleccionAlto = Abs(SeleccionIY - SeleccionFY) + 1
    
106     Debug.Print SeleccionIX
108     Debug.Print SeleccionFX
    
110     Debug.Print SeleccionIY
112     Debug.Print SeleccionFY

114     If SeleccionFY = 0 And SeleccionIY = 0 And SeleccionFX = 0 And SeleccionIX = 0 Then Exit Sub
    
116     ReDim SeleccionMap(SeleccionAncho, SeleccionAlto) As MapBlock

118     For X = 0 To SeleccionAncho - 1
120         For y = 0 To SeleccionAlto - 1
122             SeleccionMap(X, y) = MapData(X + SeleccionIX, y + SeleccionIY)
            Next
        Next
124     MapInfo.Changed = 1
    
        Exit Sub
    
        '<EhFooter>
        Exit Sub

CopiarSeleccion_Err:
        MsgBox Err.Description & vbCrLf & "in WorldEditor.modDirectDraw.CopiarSeleccion " & "at line " & Erl, vbExclamation + vbOKOnly, "Application Error"

        Resume Next

        '</EhFooter>
End Sub

Public Sub GenerarVista()
        '*************************************************
        'Author: Loopzer
        'Last modified: 21/11/07
        '*************************************************
        ' hacer una llamada a un seter o geter , es mas lento q una variable
        ' con esto hacemos q no este preguntando a el objeto cadavez
        ' q dibuja , Render mas rapido ;)
    
        On Error GoTo GenerarVista_Err
    
100     VerBlockeados = FrmMain.cVerBloqueos.Value
102     VerTriggers = FrmMain.cVerTriggers.Value
104     VerCapa1 = FrmMain.mnuVerCapa1.Checked
106     VerCapa2 = FrmMain.mnuVerCapa2.Checked
108     VerCapa3 = FrmMain.mnuVerCapa3.Checked
110     VerCapa4 = FrmMain.mnuVerCapa4.Checked
112     VerTranslados = FrmMain.mnuVerTranslados.Checked
114     VerObjetos = FrmMain.mnuVerObjetos.Checked
116     VerNpcs = FrmMain.mnuVerNPCs.Checked
118     VerParticulas = FrmMain.mnuVerParticulas.Checked
120     VerLuces = FrmMain.mnuVerParticulas.Checked
    
        Exit Sub

GenerarVista_Err:
122     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.GenerarVista", Erl)

124     Resume Next
    
End Sub

Function HayUserAbajo(X As Integer, y As Integer, grhindex) As Boolean
        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
    
        On Error GoTo HayUserAbajo_Err
    
100     HayUserAbajo = CharList(UserCharIndex).Pos.X >= X - (GrhData(grhindex).TileWidth \ 2) And CharList(UserCharIndex).Pos.X <= X + (GrhData(grhindex).TileWidth \ 2) And CharList(UserCharIndex).Pos.y >= y - (GrhData(grhindex).TileHeight - 1) And CharList(UserCharIndex).Pos.y <= y
    
        Exit Function

HayUserAbajo_Err:
102     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.HayUserAbajo", Erl)

104     Resume Next
    
End Function

Function PixelPos(X As Integer) As Integer
        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
    
        On Error GoTo PixelPos_Err

100     PixelPos = (TilePixelWidth * X) - TilePixelWidth
    
        Exit Function

PixelPos_Err:
102     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.PixelPos", Erl)

104     Resume Next
    
End Function

Function InitTileEngine(ByRef setDisplayFormhWnd As Long, _
                        setMainViewTop As Integer, _
                        setMainViewLeft As Integer, _
                        setTilePixelHeight As Integer, _
                        setTilePixelWidth As Integer, _
                        setWindowTileHeight As Integer, _
                        setWindowTileWidth As Integer, _
                        setTileBufferSize As Integer) As Boolean
        '*************************************************
        'Author: Unkwown
        'Last modified: 15/10/06 by GS
        '*************************************************
    
        On Error GoTo InitTileEngine_Err

        'Fill startup variables
100     DisplayFormhWnd = setDisplayFormhWnd
102     MainViewTop = setMainViewTop
104     MainViewLeft = setMainViewLeft
106     TilePixelWidth = setTilePixelWidth
108     TilePixelHeight = setTilePixelHeight
110     WindowTileHeight = setWindowTileHeight
112     WindowTileWidth = setWindowTileWidth
114     TileBufferSize = setTileBufferSize

        '[GS] 02/10/2006
116     MinXBorder = XMinMapSize + (ClienteWidth \ 2)
118     MaxXBorder = XMaxMapSize - (ClienteWidth \ 2)
120     MinYBorder = YMinMapSize + (ClienteHeight \ 2)
122     MaxYBorder = YMaxMapSize - (ClienteHeight \ 2)

124     MainViewWidth = (TilePixelWidth * WindowTileWidth)
126     MainViewHeight = (TilePixelHeight * WindowTileHeight)

        'Resize mapdata array
128     ReDim MapData(XMinMapSize To XMaxMapSize, YMinMapSize To YMaxMapSize) As MapBlock

        '****** INIT DirectDraw ******
        ' Create the root DirectDraw object

130     frmCargando.X.Caption = "Iniciando Control de Superficies..."
        '    DoEvents

132     InitTileEngine = True
    
        Exit Function

InitTileEngine_Err:
134     Call RegistrarError(Err.Number, Err.Description, "modDirectDraw.InitTileEngine", Erl)

136     Resume Next
    
End Function
