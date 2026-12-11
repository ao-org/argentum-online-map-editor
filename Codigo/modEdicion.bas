Attribute VB_Name = "modEdicion"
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
'MOTOR DX8 POR LADDER
''
' modEdicion
'
' @remarks Funciones de Edicion
' @author gshaxor@gmail.com
' @version 0.1.38
' @date 20061016
Option Explicit

Public MovingNpcIndex   As Integer
Public MovingNpcOriginX As Byte
Public MovingNpcOriginY As Byte

Public MovingObjIndex   As Integer
Public MovingObjAmount  As Long
Public MovingObjOriginX As Byte
Public MovingObjOriginY As Byte

Private Const MOVE_OBJ_TYPE_TREE        As Long = 4
Private Const MOVE_OBJ_TYPE_SIGN        As Long = 8
Private Const MOVE_OBJ_TYPE_FORUM       As Long = 10
Private Const MOVE_OBJ_TYPE_DEPOSIT     As Long = 22
Private Const MOVE_OBJ_TREE_MIN_Y       As Byte = 21
Private Const MOVE_OBJ_TREE_MAX_Y       As Byte = 26
Private Const MOVE_OBJ_FULL_BLOCK       As Byte = &HF

Public InfoTileX As Integer
Public InfoTileY As Integer

Private Const TRIGGER_LIST_INDEX As Integer = 4

Public PRect       As RECT

Public CopyRect    As RECT

Public ZonaR       As RECT

Public AreaR       As RECT

Public offx        As Integer

Public offy        As Integer

Public mCopyX      As Integer

Public mCopyY      As Integer

Public CopyState   As Byte

Public AgregarZona As Byte

Public AgregarArea As Byte

Public SelArea     As Integer

Public AddMY       As Integer

Public AddMX       As Integer

Public LastX       As Integer

Public LastY       As Integer

Public MapCopy()   As MapBlock

Public maskBloqueo As Byte

Private Const BLOCK_SIDE_COUNT As Integer = 4
Private Const BLOCK_ALL_MASK As Long = &HF
' Largo de "Obj: #" y el espacio siguiente, para alinear el guion de CreaLuz con el de la linea del objeto
Private Const OBJ_INFO_PREFIX_LENGTH As Long = 7
Private Const LIGHT_COLOR_RED_MASK As Long = &HFF0000
Private Const LIGHT_COLOR_GREEN_MASK As Long = &HFF00&
Private Const LIGHT_COLOR_BLUE_MASK As Long = &HFF&
Private Const LIGHT_COLOR_RED_DIVISOR As Long = &H10000
Private Const LIGHT_COLOR_GREEN_DIVISOR As Long = &H100&

Public Sub General_Var_Write(ByVal file As String, ByVal Main As String, ByVal var As String, ByVal value As String)

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        'Writes a var to a text file
        '*****************************************************************
        On Error GoTo General_Var_Write_Err

100     writeprivateprofilestring Main, var, value, file
        Exit Sub
General_Var_Write_Err:
102     Call RegistrarError(Err.Number, Err.Description, "modEdicion.General_Var_Write", Erl)

104     Resume Next

End Sub

Public Function General_Var_Get(ByVal file As String, ByVal Main As String, ByVal var As String) As String

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        'Get a var to from a text file
        '*****************************************************************
        On Error GoTo General_Var_Get_Err

        Dim L        As Long

        Dim char     As String

        Dim sSpaces  As String 'Input that the program will retrieve

        Dim szReturn As String 'Default value if the string is not found

100     szReturn = ""
102     sSpaces = Space$(5000)
104     GetPrivateProfileString Main, var, szReturn, sSpaces, Len(sSpaces), file
106     General_Var_Get = RTrim$(sSpaces)
108     General_Var_Get = Left$(General_Var_Get, Len(General_Var_Get) - 1)
        Exit Function
General_Var_Get_Err:
110     Call RegistrarError(Err.Number, Err.Description, "modEdicion.General_Var_Get", Erl)

112     Resume Next

End Function

''
' Vacia el Deshacer
'
Public Sub Deshacer_Clear()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 15/10/06
        '*************************************************
        On Error GoTo Deshacer_Clear_Err

        Dim i As Integer

        ' Vacio todos los campos afectados
100     For i = 1 To maxDeshacer
102         MapData_Deshacer_Info(i).Libre = True
        Next
        ' no ahi que deshacer
104     FrmMain.mnuDeshacer.Enabled = False
        Exit Sub
Deshacer_Clear_Err:
106     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Deshacer_Clear", Erl)

108     Resume Next

End Sub

''
' Agrega un Deshacer
'
Public Sub Deshacer_Add(ByVal Desc As String)

        On Error GoTo Deshacer_Add_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 16/10/06
        '*************************************************
100     If FrmMain.mnuUtilizarDeshacer.Checked = False Then Exit Sub

        Dim i As Integer

        Dim f As Integer

        Dim j As Integer

        ' Desplazo todos los deshacer uno hacia atras
102     For i = maxDeshacer To 2 Step -1
104         For f = XMinMapSize To XMaxMapSize
106             For j = YMinMapSize To YMaxMapSize
108                 MapData_Deshacer(i, f, j) = MapData_Deshacer(i - 1, f, j)
                Next
            Next
110         MapData_Deshacer_Info(i) = MapData_Deshacer_Info(i - 1)
        Next

        ' Guardo los valores
112     For f = XMinMapSize To XMaxMapSize
114         For j = YMinMapSize To YMaxMapSize
116             MapData_Deshacer(1, f, j) = MapData(f, j)
            Next
        Next
118     MapData_Deshacer_Info(1).Desc = Desc
120     MapData_Deshacer_Info(1).Libre = False
122     FrmMain.mnuDeshacer.Caption = "&Deshacer (Ultimo: " & MapData_Deshacer_Info(1).Desc & ")"
124     FrmMain.mnuDeshacer.Enabled = True
        Exit Sub
Deshacer_Add_Err:
126     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Deshacer_Add", Erl)

128     Resume Next

End Sub

''
' Deshacer un paso del Deshacer
'
Public Sub Deshacer_Recover()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 15/10/06
        '*************************************************
        On Error GoTo Deshacer_Recover_Err

        Dim i       As Integer

        Dim f       As Integer

        Dim j       As Integer

        Dim Body    As Integer

        Dim Head    As Integer

        Dim Heading As Byte

100     If MapData_Deshacer_Info(1).Libre = False Then

            ' Aplico deshacer
102         For f = XMinMapSize To XMaxMapSize
104             For j = YMinMapSize To YMaxMapSize

106                 If (MapData(f, j).npcIndex <> 0 And MapData(f, j).npcIndex <> MapData_Deshacer(1, f, j).npcIndex) Or (MapData(f, j).npcIndex <> 0 And MapData_Deshacer(1, f, _
                            j).npcIndex = 0) Then
                        ' Si ahi un NPC, y en el deshacer es otro lo borramos
                        ' (o) Si aun no NPC y en el deshacer no esta
108                     MapData(f, j).npcIndex = 0
110                     Call EraseChar(MapData(f, j).CharIndex)

                    End If

112                 If MapData_Deshacer(1, f, j).npcIndex <> 0 And MapData(f, j).npcIndex = 0 Then
                        ' Si ahi un NPC en el deshacer y en el no esta lo hacemos
114                     Body = ObtenerBodyNpcVisual(MapData_Deshacer(1, f, j).npcIndex)
116                     Head = NpcData(MapData_Deshacer(1, f, j).npcIndex).Head
118                     Heading = NpcData(MapData_Deshacer(1, f, j).npcIndex).Heading
120                     Call MakeChar(NextOpenChar(), Body, Head, Heading, f, j)
                    Else
122                     MapData(f, j) = MapData_Deshacer(1, f, j)

                    End If

                Next
            Next
124         MapData_Deshacer_Info(1).Libre = True

            ' Desplazo todos los deshacer uno hacia adelante
126         For i = 1 To maxDeshacer - 1
128             For f = XMinMapSize To XMaxMapSize
130                 For j = YMinMapSize To YMaxMapSize
132                     MapData_Deshacer(i, f, j) = MapData_Deshacer(i + 1, f, j)
                    Next
                Next
134             MapData_Deshacer_Info(i) = MapData_Deshacer_Info(i + 1)
            Next
            ' borro el ultimo
136         MapData_Deshacer_Info(maxDeshacer).Libre = True

            ' ahi para deshacer?
138         If MapData_Deshacer_Info(1).Libre = True Then
140             FrmMain.mnuDeshacer.Caption = "&Deshacer (no ahi nada que deshacer)"
142             FrmMain.mnuDeshacer.Enabled = False
            Else
144             FrmMain.mnuDeshacer.Caption = "&Deshacer (Ultimo: " & MapData_Deshacer_Info(1).Desc & ")"
146             FrmMain.mnuDeshacer.Enabled = True

            End If

        Else
148         MsgBox "No ahi acciones para deshacer", vbInformation

        End If

150     Call DibujarMiniMapa
        Exit Sub
Deshacer_Recover_Err:
152     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Deshacer_Recover", Erl)

154     Resume Next

End Sub

''
' Manda una advertencia de Edicion Critica
'
' @return   Nos devuelve si acepta o no el cambio
Private Function EditWarning() As Boolean

        On Error GoTo EditWarning_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
100     If MsgBox(MSGDang, vbExclamation + vbYesNo) = vbNo Then
102         EditWarning = True
        Else
104         EditWarning = False

        End If

        Exit Function
EditWarning_Err:
106     Call RegistrarError(Err.Number, Err.Description, "modEdicion.EditWarning", Erl)

108     Resume Next

End Function

''
' Bloquea los Bordes del Mapa
'
Public Sub Bloquear_Bordes()
        On Error GoTo Bloquear_Bordes_Err

        Dim Y As Integer

        Dim X As Integer

100     If Not MapaCargado Then
            Exit Sub

        End If

102     modEdicion.Deshacer_Add "Bloquear los bordes" ' Hago deshacer

104     For Y = 1 To 100
106         For X = 1 To 100

108             If X < 13 Or X > 88 Or Y < 10 Or Y > 91 Then
110                 MapData(X, Y).Blocked = &HF
114                 MapInfo.Changed = 1

                End If

116             Call ModificarMapa(X, Y)
118         Next X
120     Next Y

        ' Bloqueo las 4 esquinitas ReyarB
122     If MapData(13, 10).TileExit.Map = 0 Then
124         MapData(13, 10).Blocked = &HF
126         MapInfo.Changed = 1

        End If

128     If MapData(13, 91).TileExit.Map = 0 Then
130         MapData(13, 91).Blocked = &HF
132         MapInfo.Changed = 1

        End If

134     If MapData(88, 10).TileExit.Map = 0 Then
136         MapData(88, 10).Blocked = &HF
138         MapInfo.Changed = 1

        End If

140     If MapData(88, 91).TileExit.Map = 0 Then
142         MapData(88, 91).Blocked = &HF
144         MapInfo.Changed = 1

        End If

        '    MapData(13, 10).TileExit.Map = 0
        '    MapData(13, 10).TileExit.X = 0
        '    MapData(13, 10).TileExit.y = 0
        '
        '    MapData(13, 91).TileExit.Map = 0
        '    MapData(13, 91).TileExit.X = 0
        '    MapData(13, 91).TileExit.y = 0
        '
        '    MapData(88, 10).TileExit.Map = 0
        '    MapData(88, 10).TileExit.X = 0
        '    MapData(8, 10).TileExit.y = 0
        '
        '    MapData(88, 91).TileExit.Map = 0
        '    MapData(88, 91).TileExit.X = 0
        '    MapData(88, 91).TileExit.y = 0
146     Call DibujarMiniMapa
        'Set changed flag
        Exit Sub
Bloquear_Bordes_Err:
148     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Bloquear_Bordes", Erl)

150     Resume Next

End Sub

Sub ModificarMapa(X As Integer, Y As Integer)

100     If X < 2 Or X > 96 Or Y < 2 Or Y > 96 Then Exit Sub

102     Select Case MapData(X, Y).Graphic(2).grhindex

            Case 7278

104             If MapData(X, Y).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y - _
                        1).Graphic(1).grhindex <> 7704 Or MapData(X, Y).Trigger <> 18 Then
106                 MapData(X, Y).Graphic(1).grhindex = 1505
108                 MapData(X - 1, Y).Graphic(1).grhindex = 1505
110                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1505
112                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
114                 MapData(X, Y).Trigger = 18
116                 MapInfo.Changed = 1

                End If

118         Case 7265

120             If MapData(X - 2, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X, Y - 1).Graphic(1).grhindex <> 7704 Or MapData( _
                        X + 1, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X - 2, Y).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X, Y).Trigger <> 18 Then
122                 MapData(X - 2, Y - 1).Graphic(1).grhindex = 7704
124                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 7704
126                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
128                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 7704
130                 MapData(X - 2, Y).Graphic(1).grhindex = 1505
132                 MapData(X - 1, Y).Graphic(1).grhindex = 1505
134                 MapData(X, Y).Graphic(1).grhindex = 1505
136                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
138                 MapData(X, Y).Trigger = 18
140                 MapInfo.Changed = 1

                End If

142         Case 7275

144             If MapData(X - 1, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X - 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 7704 Then
146                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 7704
148                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
150                 MapData(X - 1, Y).Graphic(1).grhindex = 1505
152                 MapData(X, Y).Graphic(1).grhindex = 7704
154                 MapInfo.Changed = 1

                End If

156         Case 7277

158             If MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 7704 Then
160                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1505
162                 MapData(X, Y - 1).Graphic(1).grhindex = 1505
164                 MapData(X - 1, Y).Graphic(1).grhindex = 1505
166                 MapData(X, Y).Graphic(1).grhindex = 7704
168                 MapInfo.Changed = 1

                End If

170         Case 7276

172             If MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X - 1, Y).Graphic(1).grhindex <> 7704 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 7704 Then
174                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1505
176                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
178                 MapData(X - 1, Y).Graphic(1).grhindex = 7704
180                 MapData(X, Y).Graphic(1).grhindex = 7704
182                 MapInfo.Changed = 1

                End If

184         Case 7251

186             If MapData(X - 1, Y - 3).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y - 2).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1505 Or _
                        MapData(X - 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X, Y - 3).Graphic(1).grhindex <> 7704 Or MapData(X, Y - 2).Graphic(1).grhindex <> 7704 Or MapData(X, _
                        Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X, Y).Graphic(1).grhindex <> 7704 Then
188                 MapData(X - 1, Y - 3).Graphic(1).grhindex = 1505
190                 MapData(X - 1, Y - 2).Graphic(1).grhindex = 1505
192                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1505
194                 MapData(X - 1, Y).Graphic(1).grhindex = 1505
196                 MapData(X, Y - 3).Graphic(1).grhindex = 7704
198                 MapData(X, Y - 2).Graphic(1).grhindex = 7704
200                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
202                 MapData(X, Y).Graphic(1).grhindex = 7704
204                 MapInfo.Changed = 1

                End If

206         Case 7272

208             If MapData(X - 2, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y - 1).Graphic(1).grhindex <> 1505 Or MapData( _
                        X + 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X - 2, Y).Graphic(1).grhindex <> 7704 Or MapData(X - 1, Y).Graphic(1).grhindex <> 7704 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 7704 Or MapData(X + 1, Y).Graphic(1).grhindex <> 7704 Then
210                 MapData(X - 2, Y - 1).Graphic(1).grhindex = 1505
212                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1505
214                 MapData(X, Y - 1).Graphic(1).grhindex = 1505
216                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
218                 MapData(X - 2, Y).Graphic(1).grhindex = 7704
220                 MapData(X - 1, Y).Graphic(1).grhindex = 7704
222                 MapData(X, Y).Graphic(1).grhindex = 7704
224                 MapData(X + 1, Y).Graphic(1).grhindex = 7704
226                 MapInfo.Changed = 1

                End If

228         Case 85483

230             If MapData(X - 2, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y - 1).Graphic(1).grhindex <> 1505 Or MapData( _
                        X + 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X - 2, Y).Graphic(1).grhindex <> 7704 Or MapData(X - 1, Y).Graphic(1).grhindex <> 7704 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 7704 Or MapData(X + 1, Y).Graphic(1).grhindex <> 7704 Then
232                 MapData(X - 2, Y - 1).Graphic(1).grhindex = 1505
234                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1505
236                 MapData(X, Y - 1).Graphic(1).grhindex = 1505
238                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
240                 MapData(X - 2, Y).Graphic(1).grhindex = 7704
242                 MapData(X - 1, Y).Graphic(1).grhindex = 7704
244                 MapData(X, Y).Graphic(1).grhindex = 7704
246                 MapData(X + 1, Y).Graphic(1).grhindex = 7704
248                 MapInfo.Changed = 1

                End If

250         Case 7274

252             If MapData(X, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X + 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y).Graphic(1).grhindex <> 7704 Or MapData(X + 1, _
                        Y).Graphic(1).grhindex <> 7704 Then
254                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
256                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
258                 MapData(X, Y).Graphic(1).grhindex = 7704
260                 MapData(X + 1, Y).Graphic(1).grhindex = 7704
262                 MapInfo.Changed = 1

                End If

264         Case 7279

266             If MapData(X, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y).Graphic(1).grhindex <> 7704 Or MapData(X + 1, _
                        Y).Graphic(1).grhindex <> 1505 Then
268                 MapData(X, Y - 1).Graphic(1).grhindex = 1505
270                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
272                 MapData(X, Y).Graphic(1).grhindex = 7704
274                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
276                 MapInfo.Changed = 1

                End If

278         Case 7280

280             If MapData(X, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X + 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y).Graphic(1).grhindex <> 1505 Or MapData(X + 1, _
                        Y).Graphic(1).grhindex <> 1505 Or MapData(X, Y).Trigger <> 18 Then
282                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
284                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
286                 MapData(X, Y).Graphic(1).grhindex = 1505
288                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
290                 MapData(X, Y).Trigger = 18
292                 MapInfo.Changed = 1

                End If

294         Case 7273

296             If MapData(X, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X + 1, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X, Y).Graphic(1).grhindex <> 7704 Or MapData(X + 1, _
                        Y).Graphic(1).grhindex <> 1505 Then
298                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
300                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 7704
302                 MapData(X, Y).Graphic(1).grhindex = 7704
304                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
306                 MapInfo.Changed = 1

                End If

308         Case 7258

310             If MapData(X, Y - 3).Graphic(1).grhindex <> 7704 Or MapData(X, Y - 2).Graphic(1).grhindex <> 7704 Or MapData(X, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 7704 Or MapData(X + 1, Y - 3).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y - 2).Graphic(1).grhindex <> 1517 Or MapData(X + 1, Y _
                        - 1).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y).Graphic(1).grhindex <> 1505 Then
312                 MapData(X, Y - 3).Graphic(1).grhindex = 7704
314                 MapData(X, Y - 2).Graphic(1).grhindex = 7704
316                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
318                 MapData(X, Y).Graphic(1).grhindex = 7704
320                 MapData(X + 1, Y - 3).Graphic(1).grhindex = 1505
322                 MapData(X + 1, Y - 2).Graphic(1).grhindex = 1517
324                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
326                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
328                 MapInfo.Changed = 1

                End If

330         Case 85480

332             If MapData(X - 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1517 Or MapData(X, Y).Graphic(1).grhindex <> 7704 Or MapData(X, Y - _
                        1).Graphic(1).grhindex <> 7704 Then
334                 MapData(X - 1, Y).Graphic(1).grhindex = 1505
336                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1517
338                 MapData(X, Y).Graphic(1).grhindex = 7704
340                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
342                 MapInfo.Changed = 1

                End If

344         Case 85482

346             If MapData(X, Y).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y).Graphic(1).grhindex <> 1517 Or MapData(X, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X - 1, Y - _
                        1).Graphic(1).grhindex <> 7704 Or MapData(X, Y).Trigger <> 18 Then
348                 MapData(X, Y).Graphic(1).grhindex = 1505
350                 MapData(X - 1, Y).Graphic(1).grhindex = 1517
352                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
354                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 7704
356                 MapData(X, Y).Trigger = 18
358                 MapInfo.Changed = 1

                End If

360         Case 85481

362             If MapData(X, Y).Graphic(1).grhindex <> 7704 Or MapData(X, Y - 1).Graphic(1).grhindex <> 7704 Or MapData(X + 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y - _
                        1).Graphic(1).grhindex <> 1517 Then
364                 MapData(X, Y).Graphic(1).grhindex = 7704
366                 MapData(X, Y - 1).Graphic(1).grhindex = 7704
368                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
370                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1517
372                 MapInfo.Changed = 1

                End If

374         Case 26161

376             If MapData(X, Y).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1517 Or MapData(X, Y - _
                        1).Graphic(1).grhindex <> 21346 Or MapData(X, Y).Trigger <> 18 Then
378                 MapData(X, Y).Graphic(1).grhindex = 1505
380                 MapData(X - 1, Y).Graphic(1).grhindex = 1505
382                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1517
384                 MapData(X, Y - 1).Graphic(1).grhindex = 21346
386                 MapData(X, Y).Trigger = 18
388                 MapInfo.Changed = 1

                End If

390         Case 22329

392             If MapData(X - 2, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X, Y - 1).Graphic(1).grhindex <> 21346 Or _
                        MapData(X + 1, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X - 2, Y).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y).Graphic(1).grhindex <> 1517 Or _
                        MapData(X, Y).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y).Graphic(1).grhindex <> 1517 Or MapData(X, Y).Trigger <> 18 Then
394                 MapData(X - 2, Y - 1).Graphic(1).grhindex = 21346
396                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 21346
398                 MapData(X, Y - 1).Graphic(1).grhindex = 21346
400                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 21346
402                 MapData(X - 2, Y).Graphic(1).grhindex = 1505
404                 MapData(X - 1, Y).Graphic(1).grhindex = 1517
406                 MapData(X, Y).Graphic(1).grhindex = 1505
408                 MapData(X + 1, Y).Graphic(1).grhindex = 1517
410                 MapData(X, Y).Trigger = 18
412                 MapInfo.Changed = 1

                End If

414         Case 22277

416             If MapData(X - 1, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X - 1, Y).Graphic(1).grhindex <> 1505 Or MapData( _
                        X, Y).Graphic(1).grhindex <> 21346 Then
418                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 21346
420                 MapData(X, Y - 1).Graphic(1).grhindex = 21346
422                 MapData(X - 1, Y).Graphic(1).grhindex = 1505
424                 MapData(X, Y).Graphic(1).grhindex = 21346
426                 MapInfo.Changed = 1

                End If

428         Case 22278

430             If MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y - 1).Graphic(1).grhindex <> 1517 Or MapData(X - 1, Y).Graphic(1).grhindex <> 1505 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 21346 Then
432                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1505
434                 MapData(X, Y - 1).Graphic(1).grhindex = 1517
436                 MapData(X - 1, Y).Graphic(1).grhindex = 1505
438                 MapData(X, Y).Graphic(1).grhindex = 21346
440                 MapInfo.Changed = 1

                End If

442         Case 26150

444             If MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X - 1, Y).Graphic(1).grhindex <> 21346 Then
446                 MapData(X, Y).Graphic(1).grhindex = 26150
448                 MapData(X, Y - 1).Graphic(1).grhindex = 21346
450                 MapData(X - 1, Y).Graphic(1).grhindex = 21346
452                 MapData(X, Y).Graphic(1).grhindex = 21346
454                 MapInfo.Changed = 1

                End If

456         Case 22274

458             If MapData(X - 1, Y - 3).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y - 2).Graphic(1).grhindex <> 1517 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1505 Or _
                        MapData(X - 1, Y).Graphic(1).grhindex <> 1517 Or MapData(X, Y - 3).Graphic(1).grhindex <> 21346 Or MapData(X, Y - 2).Graphic(1).grhindex <> 21346 Or MapData( _
                        X, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X, Y).Graphic(1).grhindex <> 21346 Then
460                 MapData(X - 1, Y - 3).Graphic(1).grhindex = 1505
462                 MapData(X - 1, Y - 2).Graphic(1).grhindex = 1517
464                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1505
466                 MapData(X - 1, Y).Graphic(1).grhindex = 1517
468                 MapData(X, Y - 3).Graphic(1).grhindex = 21346
470                 MapData(X, Y - 2).Graphic(1).grhindex = 21346
472                 MapData(X, Y - 1).Graphic(1).grhindex = 21346
474                 MapData(X, Y).Graphic(1).grhindex = 21346
476                 MapInfo.Changed = 1

                End If

478         Case 22330

480             If MapData(X - 2, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X - 1, Y - 1).Graphic(1).grhindex <> 1517 Or MapData(X, Y - 1).Graphic(1).grhindex <> 1505 Or MapData( _
                        X + 1, Y - 1).Graphic(1).grhindex <> 1517 Or MapData(X - 2, Y).Graphic(1).grhindex <> 21346 Or MapData(X - 1, Y).Graphic(1).grhindex <> 21346 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 21346 Or MapData(X + 1, Y).Graphic(1).grhindex <> 21346 Then
482                 MapData(X - 2, Y - 1).Graphic(1).grhindex = 1505
484                 MapData(X - 1, Y - 1).Graphic(1).grhindex = 1517
486                 MapData(X, Y - 1).Graphic(1).grhindex = 1505
488                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1517
490                 MapData(X - 2, Y).Graphic(1).grhindex = 21346
492                 MapData(X - 1, Y).Graphic(1).grhindex = 21346
494                 MapData(X, Y).Graphic(1).grhindex = 21346
496                 MapData(X + 1, Y).Graphic(1).grhindex = 21346
498                 MapInfo.Changed = 1

                End If

500         Case 22619

502             If MapData(X, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X + 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y).Graphic(1).grhindex <> 21346 Or MapData(X + _
                        1, Y).Graphic(1).grhindex <> 21346 Then
504                 MapData(X, Y - 1).Graphic(1).grhindex = 21346
506                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
508                 MapData(X, Y).Graphic(1).grhindex = 21346
510                 MapData(X + 1, Y).Graphic(1).grhindex = 21346
512                 MapInfo.Changed = 1

                End If

514         Case 22279

516             If MapData(X, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y).Graphic(1).grhindex <> 21346 Or MapData(X + 1, _
                        Y).Graphic(1).grhindex <> 1505 Then
518                 MapData(X, Y - 1).Graphic(1).grhindex = 1505
520                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
522                 MapData(X, Y).Graphic(1).grhindex = 21346
524                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
526                 MapInfo.Changed = 1

                End If

528         Case 26180

530             If MapData(X, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X + 1, Y - 1).Graphic(1).grhindex <> 1505 Or MapData(X, Y).Graphic(1).grhindex <> 1505 Or MapData(X + 1, _
                        Y).Graphic(1).grhindex <> 1505 Then
532                 MapData(X, Y - 1).Graphic(1).grhindex = 21346
534                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
536                 MapData(X, Y).Graphic(1).grhindex = 1505
538                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
540                 MapData(X, Y).Trigger = 18
542                 MapInfo.Changed = 1

                End If

544         Case 22276

546             If MapData(X, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X + 1, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X, Y).Graphic(1).grhindex <> 21346 Or MapData(X + _
                        1, Y).Graphic(1).grhindex <> 1505 Then
548                 MapData(X, Y - 1).Graphic(1).grhindex = 21346
550                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 21346
552                 MapData(X, Y).Graphic(1).grhindex = 21346
554                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
556                 MapInfo.Changed = 1

                End If

558         Case 22275

560             If MapData(X, Y - 3).Graphic(1).grhindex <> 21346 Or MapData(X, Y - 2).Graphic(1).grhindex <> 21346 Or MapData(X, Y - 1).Graphic(1).grhindex <> 21346 Or MapData(X, _
                        Y).Graphic(1).grhindex <> 21346 Or MapData(X + 1, Y - 3).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y - 2).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y _
                        - 1).Graphic(1).grhindex <> 1505 Or MapData(X + 1, Y).Graphic(1).grhindex <> 1505 Then
562                 MapData(X, Y - 3).Graphic(1).grhindex = 21346
564                 MapData(X, Y - 2).Graphic(1).grhindex = 21346
566                 MapData(X, Y - 1).Graphic(1).grhindex = 21346
568                 MapData(X, Y).Graphic(1).grhindex = 21346
570                 MapData(X + 1, Y - 3).Graphic(1).grhindex = 1505
572                 MapData(X + 1, Y - 2).Graphic(1).grhindex = 1505
574                 MapData(X + 1, Y - 1).Graphic(1).grhindex = 1505
576                 MapData(X + 1, Y).Graphic(1).grhindex = 1505
578                 MapInfo.Changed = 1

                End If

                ' Modificaciones para otros valores de grhindex
                ' Agrega aquÃ­ las modificaciones correspondientes para cada valor de grhindex
580         Case Else

                ' No se realizan modificaciones para otros valores de grhindex
        End Select

End Sub

''
' Coloca la superficie seleccionada al azar en el mapa
'
Public Sub Superficie_Azar()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error Resume Next

        Dim Y       As Integer

        Dim X       As Integer

        Dim Cuantos As Integer

        Dim k       As Integer

100     If Not MapaCargado Then
            Exit Sub

        End If

102     Cuantos = InputBox("Cuantos Grh se deben poner en este mapa?", "Poner Grh Al Azar", 0)

104     If Cuantos > 0 Then
106         modEdicion.Deshacer_Add "Insertar Superficie al Azar" ' Hago deshacer

108         For k = 1 To Cuantos
110             X = RandomNumber(10, 90)
112             Y = RandomNumber(10, 90)

114             If frmConfigSup.MOSAICO.value = vbChecked Then

                    Dim aux As Long

                    Dim dy  As Integer

                    Dim dX  As Integer

116                 If frmConfigSup.DespMosaic.value = vbChecked Then
118                     dy = Val(frmConfigSup.DMLargo)
120                     dX = Val(frmConfigSup.DMAncho.Text)
                    Else
122                     dy = 0
124                     dX = 0

                    End If

126                 If FrmMain.mnuAutoCompletarSuperficies.Checked = False Then
128                     aux = Val(FrmMain.cGrh.Text) + (((Y + dy) Mod frmConfigSup.mLargo.Text) * frmConfigSup.mAncho.Text) + ((X + dX) Mod frmConfigSup.mAncho.Text)

130                     If FrmMain.cInsertarBloqueo.value = True Then
132                         MapData(X, Y).Blocked = &HF
                        Else
134                         MapData(X, Y).Blocked = 0

                        End If

136                     MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)).grhindex = aux
138                     InitGrh MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)), aux
                    Else

                        Dim tXX As Integer, tYY As Integer, i As Integer, j As Integer, desptile As Integer

140                     tXX = X
142                     tYY = Y
144                     desptile = 0

146                     For i = 1 To frmConfigSup.mLargo.Text
148                         For j = 1 To frmConfigSup.mAncho.Text
150                             aux = Val(FrmMain.cGrh.Text) + desptile

152                             If FrmMain.cInsertarBloqueo.value = True Then
154                                 MapData(tXX, tYY).Blocked = &HF
                                Else
156                                 MapData(tXX, tYY).Blocked = 0

                                End If

158                             MapData(tXX, tYY).Graphic(Val(FrmMain.cCapas.Text)).grhindex = aux
160                             InitGrh MapData(tXX, tYY).Graphic(Val(FrmMain.cCapas.Text)), aux
162                             tXX = tXX + 1
164                             desptile = desptile + 1
                            Next
166                         tXX = X
168                         tYY = tYY + 1
                        Next
170                     tYY = Y

                    End If

                End If

            Next

        End If

        'Set changed flag
172     MapInfo.Changed = 1

End Sub

''
' Coloca la superficie seleccionada en todos los bordes
'
Public Sub Superficie_Bordes()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Superficie_Bordes_Err

        Dim Y As Integer

        Dim X As Integer

100     If Not MapaCargado Then
            Exit Sub

        End If

102     modEdicion.Deshacer_Add "Insertar Superficie en todos los bordes" ' Hago deshacer

104     For Y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize

108             If X < MinXBorder Or X > MaxXBorder Or Y < MinYBorder Or Y > MaxYBorder Then
110                 If frmConfigSup.MOSAICO.value = vbChecked Then

                        Dim aux As Long

112                     aux = Val(FrmMain.cGrh.Text) + ((Y Mod frmConfigSup.mLargo) * frmConfigSup.mAncho) + (X Mod frmConfigSup.mAncho)

114                     If FrmMain.cInsertarBloqueo.value = True Then
116                         MapData(X, Y).Blocked = &HF
                        Else
118                         MapData(X, Y).Blocked = 0

                        End If

120                     MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)).grhindex = aux
                        'Setup GRH
122                     InitGrh MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)), aux
                    Else

                        'Else Place graphic
124                     If FrmMain.cInsertarBloqueo.value = True Then
126                         MapData(X, Y).Blocked = &HF
                        Else
128                         MapData(X, Y).Blocked = 0

                        End If

130                     MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)).grhindex = Val(FrmMain.cGrh.Text)
                        'Setup GRH
132                     InitGrh MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)), Val(FrmMain.cGrh.Text)

                    End If

                    'Erase NPCs
134                 If MapData(X, Y).npcIndex > 0 Then
136                     EraseChar MapData(X, Y).CharIndex
138                     MapData(X, Y).npcIndex = 0

                    End If

                    'Erase Objs
140                 MapData(X, Y).OBJInfo.objindex = 0
142                 MapData(X, Y).OBJInfo.Amount = 0
144                 MapData(X, Y).ObjGrh.grhindex = 0
                    'Clear exits
146                 MapData(X, Y).TileExit.Map = 0
148                 MapData(X, Y).TileExit.X = 0
150                 MapData(X, Y).TileExit.Y = 0

                End If

152         Next X
154     Next Y

        'Set changed flag
156     MapInfo.Changed = 1
        Exit Sub
Superficie_Bordes_Err:
158     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Superficie_Bordes", Erl)

160     Resume Next

End Sub

''
' Coloca la misma superficie seleccionada en todo el mapa
'
Public Sub Superficie_Todo()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Superficie_Todo_Err

        Dim Y As Integer

        Dim X As Integer

100     If Not MapaCargado Then
            Exit Sub

        End If

102     modEdicion.Deshacer_Add "Insertar Superficie en todo el mapa" ' Hago deshacer

104     For Y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize

108             If frmConfigSup.MOSAICO.value = vbChecked Then

                    Dim aux As Long

110                 aux = Val(FrmMain.cGrh.Text) + ((Y Mod frmConfigSup.mLargo) * frmConfigSup.mAncho) + (X Mod frmConfigSup.mAncho)
112                 MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)).grhindex = aux
                    'Setup GRH
114                 InitGrh MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)), aux
                Else
                    'Else Place graphic
116                 MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)).grhindex = Val(FrmMain.cGrh.Text)
                    'Setup GRH
118                 InitGrh MapData(X, Y).Graphic(Val(FrmMain.cCapas.Text)), Val(FrmMain.cGrh.Text)

                End If

120         Next X
122     Next Y

        'Set changed flag
124     MapInfo.Changed = 1
        Exit Sub
Superficie_Todo_Err:
126     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Superficie_Todo", Erl)

128     Resume Next

End Sub

''
' Modifica los bloqueos de todo mapa
'
' @param Valor Especifica el estado de Bloqueo que se asignara
Public Sub Bloqueo_Todo(ByVal Valor As Byte)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Bloqueo_Todo_Err

        Dim Y As Integer

        Dim X As Integer

100     If Not MapaCargado Then
            Exit Sub

        End If

102     modEdicion.Deshacer_Add "Bloquear todo el mapa" ' Hago deshacer

104     For Y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize
108             MapData(X, Y).Blocked = Valor
110         Next X
112     Next Y

        'Set changed flag
114     MapInfo.Changed = 1
        Exit Sub
Bloqueo_Todo_Err:
116     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Bloqueo_Todo", Erl)

118     Resume Next

End Sub

''
' Borra todo el Mapa menos los Triggers
'
Public Sub Borrar_Mapa()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Borrar_Mapa_Err

100     If EditWarning Then Exit Sub

        Dim Y As Integer

        Dim X As Integer

102     If Not MapaCargado Then
            Exit Sub

        End If

104     modEdicion.Deshacer_Add "Borrar todo el mapa" ' Hago deshacer
106     Call engine.Light_Remove_All
108     LightA.Delete_All_LigthRound
110     engine.Particle_Group_Remove_All

112     For Y = YMinMapSize To YMaxMapSize
114         For X = XMinMapSize To XMaxMapSize
116             MapData(X, Y).Graphic(1).grhindex = 1
                'Change blockes status
118             MapData(X, Y).Blocked = 0
                'Erase layer 2 and 3
120             MapData(X, Y).Graphic(2).grhindex = 0
122             MapData(X, Y).Graphic(3).grhindex = 0
124             MapData(X, Y).Graphic(4).grhindex = 0
125             MapData(X, y).Graphic(MAP_LAYER_ROOFS).grhindex = 0

                'Erase NPCs
126             If MapData(X, Y).npcIndex > 0 Then
128                 EraseChar MapData(X, Y).CharIndex
130                 MapData(X, Y).npcIndex = 0

                End If

                'Erase Objs
132             MapData(X, Y).OBJInfo.objindex = 0
134             MapData(X, Y).OBJInfo.Amount = 0
136             MapData(X, Y).ObjGrh.grhindex = 0

                'Clear exits
                Dim BordeX As Integer, BordeY As Integer

138             BordeX = 12
140             BordeY = 9

142             If (Y > YMinMapSize + BordeY And Y < YMaxMapSize - BordeY) And (X > XMinMapSize + BordeX And X < XMaxMapSize - BordeX) Then
144                 MapData(X, Y).TileExit.Map = 0
146                 MapData(X, Y).TileExit.X = 0
148                 MapData(X, Y).TileExit.Y = 0
150                 InitGrh MapData(X, Y).Graphic(1), 1

                End If

152             MapData(X, Y).luz.Rango = 0
154             MapData(X, Y).particle_Index = 0
156             MapData(X, Y).particle_group = 0
158             MapData(X, Y).Trigger = 0
160         Next X
162     Next Y

        'Set changed flag
164     MapInfo.Changed = 1
        Exit Sub
Borrar_Mapa_Err:
166     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Borrar_Mapa", Erl)

168     Resume Next

End Sub

''
' Elimita los NPCs del mapa
'
' @param Hostiles Indica si elimita solo hostiles o solo npcs no hostiles
Public Sub Quitar_NPCs(ByVal Hostiles As Boolean)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Quitar_NPCs_Err

100     modEdicion.Deshacer_Add "Quitar todos los NPCs" & IIf(Hostiles = True, " Hostiles", "") ' Hago deshacer

        Dim Y As Integer

        Dim X As Integer

102     For Y = YMinMapSize To YMaxMapSize
104         For X = XMinMapSize To XMaxMapSize

106             If MapData(X, Y).npcIndex > 0 Then
108                 Call EraseChar(MapData(X, Y).CharIndex)
110                 MapData(X, Y).npcIndex = 0

                End If

112         Next X
114     Next Y

116     bRefreshRadar = True ' Radar
        'Set changed flag
118     MapInfo.Changed = 1
        Exit Sub
Quitar_NPCs_Err:
120     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Quitar_NPCs", Erl)

122     Resume Next

End Sub

''
' Elimita todos los Objetos del mapa
'
Public Sub Quitar_Objetos()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Quitar_Objetos_Err

100     If EditWarning Then Exit Sub
102     modEdicion.Deshacer_Add "Quitar todos los Objetos" ' Hago deshacer

        Dim Y As Integer

        Dim X As Integer

104     For Y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize

108             If MapData(X, Y).OBJInfo.objindex > 0 Then
110                 If MapData(X, y).Graphic(MAP_LAYER_OBJECTS).grhindex = MapData(X, y).objGrh.grhindex Then MapData(X, y).Graphic(MAP_LAYER_OBJECTS).grhindex = 0
112                 MapData(X, Y).OBJInfo.objindex = 0
114                 MapData(X, Y).OBJInfo.Amount = 0

                End If

116         Next X
118     Next Y

        'Set changed flag
120     MapInfo.Changed = 1
        Exit Sub
Quitar_Objetos_Err:
122     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Quitar_Objetos", Erl)

124     Resume Next

End Sub

''
' Elimina todos los Triggers del mapa
'
Public Sub Quitar_Triggers()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Quitar_Triggers_Err

100     If EditWarning Then Exit Sub
102     modEdicion.Deshacer_Add "Quitar todos los Triggers" ' Hago deshacer

        Dim Y As Integer

        Dim X As Integer

104     For Y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize

108             If MapData(X, Y).Trigger > 0 Then
110                 MapData(X, Y).Trigger = 0

                End If

112         Next X
114     Next Y

        'Set changed flag
116     MapInfo.Changed = 1
        Exit Sub
Quitar_Triggers_Err:
118     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Quitar_Triggers", Erl)

120     Resume Next

End Sub

''
' Elimita todos los translados del mapa
'
Public Sub Quitar_Translados()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 16/10/06
        '*************************************************
        On Error GoTo Quitar_Translados_Err

100     If EditWarning Then Exit Sub
102     modEdicion.Deshacer_Add "Quitar todos los Translados" ' Hago deshacer

        Dim Y As Integer

        Dim X As Integer

104     For Y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize

108             If MapData(X, Y).TileExit.Map <> 0 Then
110                 MapData(X, Y).TileExit.Map = 0
112                 MapData(X, Y).TileExit.X = 0
114                 MapData(X, Y).TileExit.Y = 0

                End If

116         Next X
118     Next Y

        'Set changed flag
120     MapInfo.Changed = 1
        Exit Sub
Quitar_Translados_Err:
122     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Quitar_Translados", Erl)

124     Resume Next

End Sub

''
' Elimita todo lo que se encuentre en los bordes del mapa
'
Public Sub Quitar_Bordes()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Quitar_Bordes_Err

100     If EditWarning Then Exit Sub

        '*****************************************************************
        'Clears a border in a room with current GRH
        '*****************************************************************
        Dim Y As Integer

        Dim X As Integer

102     If Not MapaCargado Then
            Exit Sub

        End If

104     modEdicion.Deshacer_Add "Quitar todos los Bordes" ' Hago deshacer

106     For Y = YMinMapSize To YMaxMapSize
108         For X = XMinMapSize To XMaxMapSize

110             If X < MinXBorder Or X > MaxXBorder Or Y < MinYBorder Or Y > MaxYBorder Then
112                 MapData(X, Y).Graphic(1).grhindex = 1
114                 InitGrh MapData(X, Y).Graphic(1), 1
116                 MapData(X, Y).Blocked = 0

                    'Erase NPCs
118                 If MapData(X, Y).npcIndex > 0 Then
120                     EraseChar MapData(X, Y).CharIndex
122                     MapData(X, Y).npcIndex = 0

                    End If

                    'Erase Objs
124                 MapData(X, Y).OBJInfo.objindex = 0
126                 MapData(X, Y).OBJInfo.Amount = 0
128                 MapData(X, Y).ObjGrh.grhindex = 0
                    'Clear exits
130                 MapData(X, Y).TileExit.Map = 0
132                 MapData(X, Y).TileExit.X = 0
134                 MapData(X, Y).TileExit.Y = 0
                    ' Triggers
136                 MapData(X, Y).Trigger = 0

                End If

138         Next X
140     Next Y

        'Set changed flag
142     MapInfo.Changed = 1
        Exit Sub
Quitar_Bordes_Err:
144     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Quitar_Bordes", Erl)

146     Resume Next

End Sub

''
' Elimita una capa completa del mapa
'
' @param Capa Especifica la capa
Public Sub Quitar_Capa(ByVal Capa As Byte)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Quitar_Capa_Err

100     If EditWarning Then Exit Sub

        '*****************************************************************
        'Clears one layer
        '*****************************************************************
        Dim Y As Integer

        Dim X As Integer

102     If Not MapaCargado Then
            Exit Sub

        End If

104     modEdicion.Deshacer_Add "Quitar Capa " & Capa ' Hago deshacer

106     For Y = YMinMapSize To YMaxMapSize
108         For X = XMinMapSize To XMaxMapSize

110             If Capa = 1 Then
112                 MapData(X, Y).Graphic(Capa).grhindex = 1
                Else
114                 MapData(X, Y).Graphic(Capa).grhindex = 0

                End If

116         Next X
118     Next Y

        'Set changed flag
120     MapInfo.Changed = 1
        Exit Sub
Quitar_Capa_Err:
122     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Quitar_Capa", Erl)

124     Resume Next

End Sub

''
' Acciona la operacion al hacer doble click en una posicion del mapa
'
' @param tX Especifica la posicion X en el mapa
' @param tY Espeficica la posicion Y en el mapa
Sub DobleClick(tX As Integer, tY As Integer)
        ' Selecciones
        On Error GoTo DobleClick_Err

100     Seleccionando = False ' GS
102     SeleccionIX = 0
104     SeleccionIY = 0
106     SeleccionFX = 0
108     SeleccionFY = 0

        ' Translados
        Dim tTrans As WorldPos

110     tTrans = MapData(tX, tY).TileExit

112     If tTrans.Map > 0 Then
114         If Not ConfirmSaveCurrentMap(PATH_Save & FrmMain.MapPest(4).Caption) Then Exit Sub

120         If LenB(FrmMain.Dialog.filename) <> 0 Then
122             If FileExist(PATH_Save & NameMap_Save & tTrans.Map & ".csm", vbArchive) = True Then
124                 Call modMapIO.NuevoMapa
126                 FrmMain.Dialog.filename = PATH_Save & NameMap_Save & tTrans.Map & ".csm"
128                 modMapIO.AbrirMapa FrmMain.Dialog.filename
130                 UserPos.X = tTrans.X
132                 UserPos.Y = tTrans.Y

134                 If WalkMode = True Then
136                     MoveCharbyPos UserCharIndex, UserPos.X, UserPos.Y - 7
138                     CharList(UserCharIndex).Heading = SOUTH

                    End If

140                 FrmMain.mnuReAbrirMapa.Enabled = True

                End If

            End If

        Else

            'Para Harthaos
            Dim i As Integer

142         For i = 1 To NumZonas

144             If Zonas(i).Mapa = MapaActual Then
146                 If (Zonas(i).X1 <= tX And Zonas(i).X2 >= tX) And (Zonas(i).Y1 <= tY And Zonas(i).Y2 >= tY) Then
148                     frmMapInfo.Show
150                     frmMapInfo.txtIrZona = i
152                     frmMapInfo.tZX1.Text = Zonas(i).X1
154                     frmMapInfo.tZY1.Text = Zonas(i).Y1
156                     frmMapInfo.tZX2.Text = Zonas(i).X2
158                     frmMapInfo.tZY2.Text = Zonas(i).Y2
160                     frmMapInfo.txtMapNombre.Text = Zonas(i).Nombre
162                     frmMapInfo.txtMapMusica.Text = Zonas(i).Musica
164                     frmMapInfo.txtMapTerreno.Text = Zonas(i).Terreno
166                     frmMapInfo.chkMapMagiaSinEfecto.value = Zonas(i).MagiaSinEfecto
168                     frmMapInfo.chkMapInviSinEfecto.value = Zonas(i).InviSinEfecto
170                     frmMapInfo.chkMapResuSinEfecto.value = Zonas(i).ResuSinEfecto

                    End If

                End If

172         Next i

        End If

        Exit Sub
DobleClick_Err:
174     Call RegistrarError(Err.Number, Err.Description, "modEdicion.DobleClick", Erl)

176     Resume Next

End Sub


Sub ClickEdit(Button As Integer, tX As Byte, tY As Byte, Optional ByVal Deshacer As Boolean = True)
        If Working Then Exit Sub
        On Error GoTo ClickEdit_Err
        Dim loopc    As Integer
        Dim npcIndex As Integer
        Dim objindex As Integer
        Dim Head     As Integer
        Dim Body     As Integer
        Dim Heading  As Byte
        Dim GHRVisor As Long
        Dim blockMask      As Long
        Dim blockSideIndex As Integer

100     If tY < 1 Or tY > 100 Then Exit Sub
102     If tX < 1 Or tX > 100 Then Exit Sub
104     If Button = 0 Then
            ' Pasando sobre :P
106         SobreY = tY
108         SobreX = tX
            Exit Sub

        End If

9630    If PasteModeActive Then Exit Sub

        'Right
110     If Button = vbRightButton Then
9600        InfoTileX = tX
9602        InfoTileY = tY

            Dim infoText    As String

            ' Posicion y bloqueo
112         infoText = "Posicion: " & tX & ", " & tY
114         If MapData(tX, tY).Blocked > 0 Then
                infoText = infoText & "  (BLOQ)"

                ' Bloqueo del tile: fuera del modo insertar, se copia a los checks y a la mascara
                If FrmMain.cInsertarBloqueo.value = False Then
                    blockMask = MapData(tX, tY).Blocked And BLOCK_ALL_MASK

                    For blockSideIndex = 0 To BLOCK_SIDE_COUNT - 1
                        If (blockMask And CLng(2 ^ blockSideIndex)) <> 0 Then
                            FrmMain.chkBloqueo(blockSideIndex).value = vbChecked
                        Else
                            FrmMain.chkBloqueo(blockSideIndex).value = vbUnchecked
                        End If
                    Next blockSideIndex

                    ' Se asigna al final: chkBloqueo_Click ya hizo Xor sobre la mascara
                    maskBloqueo = CByte(blockMask)
                End If
            End If

            ' Luz del tile: se muestra y, fuera del modo insertar, se copia a los controles
            If MapData(tX, tY).luz.Rango > 0 Then
                infoText = infoText & ENDL & "Luz: Rango " & MapData(tX, tY).luz.Rango & " - Color " & MapData(tX, tY).luz.color & " " & FormatLightColor(MapData(tX, tY).luz.color)
                If FrmMain.insertarLuz.Value = False Then
                    FrmMain.RangoLuz.Text = CStr(MapData(tX, tY).luz.Rango)
                    FrmMain.ColorLuz.Text = CStr(MapData(tX, tY).luz.color)
                    Call UpdateLightColorPreview(MapData(tX, tY).luz.color)
                End If
            End If

            ' Particula del tile: se muestra y, fuera del modo insertar, se selecciona en la lista
            If MapData(tX, tY).particle_index > 0 Then
                infoText = infoText & ENDL & "Particula: " & MapData(tX, tY).particle_index
                If FrmMain.insertarParticula.Value = False Then
                    FrmMain.numerodeparticula.Text = CStr(MapData(tX, tY).particle_index)
                    If SelectParticleInList(MapData(tX, tY).particle_index) = False Then
                        infoText = infoText & " (no visible en la lista: limpia el filtro)"
                    End If
                End If
            End If

            ' NPCs
128         If MapData(tX, tY).npcIndex > 0 Then
134             infoText = infoText & ENDL & "NPC - " & MapData(tX, tY).npcIndex & " - " & NpcData(MapData(tX, tY).npcIndex).Name
                If MostrarNpcDesc = True Then
                    Call GuardarOffsetsPendientesBodyNPC
                End If

                MostrarNpcDesc = True
                MostrarNpcDescTitulo = Split(NpcData(MapData(tX, tY).npcIndex).name, " <")(0)
                MostrarNpcDescTexto = Trim$(NpcData(MapData(tX, tY).npcIndex).Desc)
                MostrarNpcDescTieneTexto = LenB(MostrarNpcDescTexto) <> 0
                MostrarNpcDescTieneHead = NpcTieneHeadRender(MapData(tX, tY).npcIndex)
                If LenB(MostrarNpcDescTexto) = 0 Then MostrarNpcDescTexto = "200"
                MostrarNpcDescX = tX
                MostrarNpcDescY = tY
                MostrarNpcDescBody = ObtenerBodyNpcVisual(MapData(tX, tY).npcIndex)
                Select Case True
                    Case MostrarNpcDescTieneTexto = True And MostrarNpcDescTieneHead = True
                        MostrarNpcDescCombo = 1
                    Case MostrarNpcDescTieneTexto = True And MostrarNpcDescTieneHead = False
                        MostrarNpcDescCombo = 2
                    Case MostrarNpcDescTieneTexto = False And MostrarNpcDescTieneHead = True
                        MostrarNpcDescCombo = 3
                    Case Else
                        MostrarNpcDescCombo = 4
                End Select

                MostrarNpcDescBaseOffsetX = 0
                MostrarNpcDescBaseOffsetY = 0

                If MostrarNpcDescCombo = 1 Or MostrarNpcDescCombo = 2 Then
                    Dim BodyOffsetSource As Integer
                    BodyOffsetSource = NpcData(MapData(tX, tY).npcIndex).Body
                    If BodyOffsetSource > 0 And BodyOffsetSource <= UBound(BodyData) Then
                        MostrarNpcDescBaseOffsetX = BodyData(BodyOffsetSource).HeadOffset.X
                        MostrarNpcDescBaseOffsetY = BodyData(BodyOffsetSource).HeadOffset.Y
                    End If
                ElseIf MostrarNpcDescBody > 0 And MostrarNpcDescBody <= UBound(BodyData) Then
                    MostrarNpcDescBaseOffsetX = BodyData(MostrarNpcDescBody).HeadOffset.X
                    MostrarNpcDescBaseOffsetY = BodyData(MostrarNpcDescBody).HeadOffset.Y
                End If
            Else
                Call GuardarOffsetsPendientesBodyNPC
                MostrarNpcDesc = False
                MostrarNpcDescTitulo = ""
                MostrarNpcDescTexto = ""
                MostrarNpcDescBody = 0
                MostrarNpcDescTieneHead = False
                MostrarNpcDescTieneTexto = False
                MostrarNpcDescCombo = 0
                MostrarNpcDescBaseOffsetX = 0
                MostrarNpcDescBaseOffsetY = 0
            End If

            ' OBJs
136         If MapData(tX, tY).OBJInfo.objindex > 0 Then
138             infoText = infoText & ENDL & "Obj: #" & MapData(tX, tY).objInfo.objindex & " - " & ObjData(MapData(tX, tY).objInfo.objindex).Name & "  (Cant. " & MapData(tX, tY).objInfo.amount & ")"
                If LenB(ObjData(MapData(tX, tY).objInfo.ObjIndex).CreaLuz) > 0 Then
                    infoText = infoText & ENDL & Space$(OBJ_INFO_PREFIX_LENGTH + 4 + Len(CStr(MapData(tX, tY).objInfo.ObjIndex))) & "- CreaLuz: " & ObjData(MapData(tX, tY).objInfo.ObjIndex).CreaLuz
                End If
            End If

            ' Traslados
116         If MapData(tX, tY).TileExit.Map <> 0 Then
118             If FrmMain.mnuAutoCapturarTranslados.Checked = True Then
120                 FrmMain.tTMapa.Text = MapData(tX, tY).TileExit.Map
122                 FrmMain.tTX.Text = MapData(tX, tY).TileExit.X
124                 FrmMain.tTY = MapData(tX, tY).TileExit.y
                End If

126             infoText = infoText & ENDL & "Traslado hacia: Mapa " & MapData(tX, tY).TileExit.Map & " - X " & MapData(tX, tY).TileExit.X & " - Y " & MapData(tX, tY).TileExit.Y
            End If

            ' Trigger
9620        If MapData(tX, tY).trigger > 0 Then
9622            infoText = infoText & ENDL & "Trigger - " & MapData(tX, tY).trigger
9624            If MapData(tX, tY).trigger < FrmMain.lListado(TRIGGER_LIST_INDEX).ListCount Then infoText = infoText & " - " & FrmMain.lListado(TRIGGER_LIST_INDEX).List(MapData(tX, tY).trigger)
            End If

            ' Capas
            Dim layerIndex As Integer

140         infoText = infoText & ENDL
141         For layerIndex = 1 To MAP_LAYER_COUNT
143             infoText = infoText & ENDL & "Capa " & layerIndex & ": " & MapData(tX, tY).Graphic(layerIndex).grhindex
149         Next layerIndex

            ' Vista previa del NPC u objeto del tile
139         Call ShowTilePreview(tX, tY)

142         If FrmMain.mnuAutoCapturarSuperficie.Checked = True And FrmMain.cSeleccionarSuperficie.value = False Then
144             If MapData(tX, tY).Graphic(5).grhindex <> 0 Then
145                 FrmMain.cCapas.Text = 5
147                 FrmMain.cGrh.Text = MapData(tX, tY).Graphic(5).grhindex
                ElseIf MapData(tX, tY).Graphic(4).grhindex <> 0 Then
146                 FrmMain.cCapas.Text = 4
148                 FrmMain.cGrh.Text = MapData(tX, tY).Graphic(4).grhindex
150             ElseIf MapData(tX, tY).Graphic(3).grhindex <> 0 Then
152                 FrmMain.cCapas.Text = 3
154                 FrmMain.cGrh.Text = MapData(tX, tY).Graphic(3).grhindex
156             ElseIf MapData(tX, tY).Graphic(2).grhindex <> 0 Then
158                 FrmMain.cCapas.Text = 2
160                 FrmMain.cGrh.Text = MapData(tX, tY).Graphic(2).grhindex
162             ElseIf MapData(tX, tY).Graphic(1).grhindex <> 0 Then
164                 FrmMain.cCapas.Text = 1
166                 FrmMain.cGrh.Text = MapData(tX, tY).Graphic(1).grhindex
                End If

168             frmRemplazo.GrhReplaceFrom.Text = FrmMain.cGrh.Text
170             frmRemplazo.txtGrh.Text = FrmMain.cGrh.Text
            End If

            ' Mostrar solo la info de este tile
172         FrmMain.StatTxt.Text = infoText
176         FrmMain.StatTxt.SelStart = 0
            Exit Sub

        End If

178     If Button = 4 Then ' ReyarB copy paste
180         'FrmMain.cCapas.Text = "3"
182         frmConfigSup.MOSAICO.value = vbUnchecked
184         frmConfigSup.mAncho.Text = "0"
186         frmConfigSup.mLargo.Text = "0"
188         FrmMain.cGrh.Text = Clipboard.GetText()

190         If IsNumeric(FrmMain.cGrh.Text) Then
192             Call fPreviewGrh(FrmMain.cGrh.Text)

            End If

194         Call VistaPreviaDeSup

        End If

        'Left click
196     If Button = vbLeftButton Then

            'Erase 2-3
198         If FrmMain.cQuitarEnTodasLasCapas.value = True Then
200             If Deshacer Then modEdicion.Deshacer_Add "Quitar Todas las Capas (2/3)" ' Hago deshacer
202             MapInfo.Changed = 1 'Set changed flag

204             For loopc = 2 To 3
206                 MapData(tX, tY).Graphic(loopc).grhindex = 0
208             Next loopc

210             Call DibujarMiniMapa
                Exit Sub

            End If

            'Borrar "esta" Capa
212         If FrmMain.cQuitarEnEstaCapa.value = True Then
214             If Val(FrmMain.cCapas.Text) = 1 Then
216                 If MapData(tX, tY).Graphic(1).grhindex <> 1 Then
218                     If Deshacer Then modEdicion.Deshacer_Add "Quitar Capa 1" ' Hago deshacer
220                     MapInfo.Changed = 1 'Set changed flag
222                     MapData(tX, tY).Graphic(1).grhindex = 1
                        Exit Sub

                    End If

224             ElseIf MapData(tX, tY).Graphic(Val(FrmMain.cCapas.Text)).grhindex <> 0 Then

226                 If Deshacer Then modEdicion.Deshacer_Add "Quitar Capa " & FrmMain.cCapas.Text  ' Hago deshacer
228                 MapInfo.Changed = 1 'Set changed flag
230                 MapData(tX, tY).Graphic(Val(FrmMain.cCapas.Text)).grhindex = 0
232                 Call DibujarMiniMapa
                    Exit Sub

                End If

            End If

            '************** Place grh
234         If FrmMain.cSeleccionarSuperficie.value = True Then
236             If frmConfigSup.MOSAICO.value = vbChecked Then

                    Dim aux As Long

                    Dim dy  As Integer

                    Dim dX  As Integer

238                 If frmConfigSup.DespMosaic.value = vbChecked Then
240                     dy = Val(frmConfigSup.DMLargo)
242                     dX = Val(frmConfigSup.DMAncho.Text)
                    Else
244                     dy = 0
246                     dX = 0

                    End If

248                 If FrmMain.mnuAutoCompletarSuperficies.Checked = False Then
250                     If Deshacer Then modEdicion.Deshacer_Add "Insertar Superficie' Hago deshacer"
252                     MapInfo.Changed = 1 'Set changed flag
254                     aux = Val(FrmMain.cGrh.Text) + (((tY + dy) Mod frmConfigSup.mLargo.Text) * frmConfigSup.mAncho.Text) + ((tX + dX) Mod frmConfigSup.mAncho.Text)

256                     If MapData(tX, tY).Graphic(Val(FrmMain.cCapas.Text)).grhindex <> aux Or MapData(tX, tY).Blocked <> FrmMain.SelectPanel(2).value Then
258                         MapData(tX, tY).Graphic(Val(FrmMain.cCapas.Text)).grhindex = aux
260                         InitGrh MapData(tX, tY).Graphic(Val(FrmMain.cCapas.Text)), aux

                        End If

                    Else

262                     If Deshacer Then modEdicion.Deshacer_Add "Insertar Auto-Completar Superficie' Hago deshacer"
264                     MapInfo.Changed = 1 'Set changed flag

                        Dim tXX As Integer, tYY As Integer, i As Integer, j As Integer, desptile As Integer

266                     tXX = tX
268                     tYY = tY
270                     desptile = 0

272                     For i = 1 To frmConfigSup.mLargo.Text
274                         For j = 1 To frmConfigSup.mAncho.Text
276                             aux = Val(FrmMain.cGrh.Text) + desptile

278                             If tYY > 100 Then Exit Sub
280                             If tXX > 100 Then Exit Sub
282                             MapData(tXX, tYY).Graphic(Val(FrmMain.cCapas.Text)).grhindex = aux
284                             InitGrh MapData(tXX, tYY).Graphic(Val(FrmMain.cCapas.Text)), aux
286                             tXX = tXX + 1
288                             desptile = desptile + 1
                            Next
290                         tXX = tX
292                         tYY = tYY + 1
                        Next
294                     tYY = tY

                    End If

                Else

                    'Else Place graphic
296                 If MapData(tX, tY).Blocked <> FrmMain.SelectPanel(2).value Or MapData(tX, tY).Graphic(Val(FrmMain.cCapas.Text)).grhindex <> Val(FrmMain.cGrh.Text) Then
298                     If Deshacer Then modEdicion.Deshacer_Add "Quitar Superficie en Capa " & FrmMain.cCapas.Text ' Hago deshacer
300                     MapInfo.Changed = 1 'Set changed flag
302                     MapData(tX, tY).Graphic(Val(FrmMain.cCapas.Text)).grhindex = Val(FrmMain.cGrh.Text)
                        'Setup GRH
304                     InitGrh MapData(tX, tY).Graphic(Val(FrmMain.cCapas.Text)), Val(FrmMain.cGrh.Text)

                    End If

                End If

306             Call DibujarMiniMapa

            End If

            '************** Place blocked tile
308         If FrmMain.cInsertarBloqueo.value = True Then
310             If MapData(tX, tY).Blocked <> maskBloqueo Then
312                 If Deshacer Then modEdicion.Deshacer_Add "Insertar Bloqueo" ' Hago deshacer
314                 MapInfo.Changed = 1 'Set changed flag
316                 MapData(tX, tY).Blocked = maskBloqueo

                End If

318         ElseIf FrmMain.cQuitarBloqueo.value = True Then

320             If MapData(tX, tY).Blocked <> 0 Then
322                 If Deshacer Then modEdicion.Deshacer_Add "Quitar Bloqueo" ' Hago deshacer
324                 MapInfo.Changed = 1 'Set changed flag
326                 MapData(tX, tY).Blocked = 0

                End If

            End If

            '************** Place exit
328         If FrmMain.cInsertarTrans.value = True Then
330             If Cfg_TrOBJ > 0 And Cfg_TrOBJ <= NumOBJs And FrmMain.cInsertarTransOBJ.value = True Then
332                 If ObjData(Cfg_TrOBJ).ObjType = 19 Then
334                     If Deshacer Then modEdicion.Deshacer_Add "Insertar Objeto de Translado" ' Hago deshacer
336                     MapInfo.Changed = 1 'Set changed flag
338                     InitGrh MapData(tX, tY).ObjGrh, ObjData(Cfg_TrOBJ).grhindex
340                     MapData(tX, tY).OBJInfo.objindex = Cfg_TrOBJ
342                     MapData(tX, tY).OBJInfo.Amount = 1
                        Call RebuildFloorLights

                    End If

                End If

344             If Val(FrmMain.tTMapa.Text) < -1 Or Val(FrmMain.tTMapa.Text) > 9000 Then
346                 MsgBox "Valor de Mapa invalido", vbCritical + vbOKOnly
                    Exit Sub
348             ElseIf Val(FrmMain.tTX.Text) < 0 Or Val(FrmMain.tTX.Text) > 100 Then
350                 MsgBox "Valor de X invalido", vbCritical + vbOKOnly
                    Exit Sub
352             ElseIf Val(FrmMain.tTY.Text) < 0 Or Val(FrmMain.tTY.Text) > 100 Then
354                 MsgBox "Valor de Y invalido", vbCritical + vbOKOnly
                    Exit Sub

                End If

356             If FrmMain.cUnionManual.value = True Then
358                 If Deshacer Then modEdicion.Deshacer_Add "Insertar Translado de Union Manual' Hago deshacer"
360                 MapInfo.Changed = 1 'Set changed flag
362                 MapData(tX, tY).TileExit.Map = Val(FrmMain.tTMapa.Text)

364                 If tX >= 90 Then ' 21 ' derecha
366                     MapData(tX, tY).TileExit.X = 12
368                     MapData(tX, tY).TileExit.Y = tY
370                 ElseIf tX <= 11 Then ' 9 ' izquierda
372                     MapData(tX, tY).TileExit.X = 91
374                     MapData(tX, tY).TileExit.Y = tY

                    End If

376                 If tY >= 91 Then ' 94 '''' hacia abajo
378                     MapData(tX, tY).TileExit.Y = 11
380                     MapData(tX, tY).TileExit.X = tX
382                 ElseIf tY <= 10 Then ''' hacia arriba
384                     MapData(tX, tY).TileExit.Y = 90
386                     MapData(tX, tY).TileExit.X = tX

                    End If

                Else

388                 If Deshacer Then modEdicion.Deshacer_Add "Insertar Translado" ' Hago deshacer
390                 MapInfo.Changed = 1 'Set changed flag
392                 MapData(tX, tY).TileExit.Map = Val(FrmMain.tTMapa.Text)
394                 MapData(tX, tY).TileExit.X = Val(FrmMain.tTX.Text)
396                 MapData(tX, tY).TileExit.Y = Val(FrmMain.tTY.Text)

                End If

398         ElseIf FrmMain.cQuitarTrans.value = True Then

400             If Deshacer Then modEdicion.Deshacer_Add "Quitar Translado" ' Hago deshacer
402             MapInfo.Changed = 1 'Set changed flag
404             MapData(tX, tY).TileExit.Map = 0
406             MapData(tX, tY).TileExit.X = 0
408             MapData(tX, tY).TileExit.Y = 0

            End If

            '************** Place NPC
409         If FrmMain.cMoverNpc.Value = True Then
9400            Call HandleNpcMoveClick(tX, tY, Deshacer)
410         ElseIf FrmMain.cInsertarFunc(0).Value = True Then
412             If FrmMain.cNumFunc(0).Text > 0 Then
414                 npcIndex = FrmMain.cNumFunc(0).Text

416                 If npcIndex <> MapData(tX, tY).npcIndex Then
418                     If Deshacer Then modEdicion.Deshacer_Add "Insertar NPC" ' Hago deshacer
420                     MapInfo.Changed = 1 'Set changed flag
422                     Body = ObtenerBodyNpcVisual(npcIndex)
424                     Head = NpcData(npcIndex).Head
426                     Heading = NpcData(npcIndex).Heading
428                     Call MakeChar(NextOpenChar(), Body, Head, Heading, tX, tY)
430                     MapData(tX, tY).npcIndex = npcIndex

                    End If

                End If

432         ElseIf FrmMain.cInsertarFunc(1).value = True Then

434             If FrmMain.cNumFunc(1).Text > 0 Then
436                 npcIndex = FrmMain.cNumFunc(1).Text

438                 If npcIndex <> (MapData(tX, tY).npcIndex) Then
440                     If Deshacer Then modEdicion.Deshacer_Add "Insertar NPC Hostil' Hago deshacer"
442                     MapInfo.Changed = 1 'Set changed flag
444                     Body = ObtenerBodyNpcVisual(npcIndex)
446                     Head = NpcData(npcIndex).Head
448                     Heading = NpcData(npcIndex).Heading
450                     Call MakeChar(NextOpenChar(), Body, Head, Heading, tX, tY)
452                     MapData(tX, tY).npcIndex = npcIndex

                    End If

                End If

454         ElseIf FrmMain.cQuitarFunc(0).value = True Or FrmMain.cQuitarFunc(1).value = True Then

456             If MapData(tX, tY).npcIndex > 0 Then
458                 If Deshacer Then modEdicion.Deshacer_Add "Quitar NPC" ' Hago deshacer
460                 MapInfo.Changed = 1 'Set changed flag
462                 MapData(tX, tY).npcIndex = 0
464                 Call EraseChar(MapData(tX, tY).CharIndex)

                    '466                 Debug.Print "QUITAR NPC"
                    ' Call EraseChar(MapData(X, Y).CharIndex)
                    '  MapData(X, Y).NPCIndex = 0
                End If

            End If

            ' ***************** Control de Funcion de Objetos *****************
465         If FrmMain.cMoverObj.value = True Then
9410            Call HandleObjMoveClick(tX, tY, Deshacer)
466         ElseIf FrmMain.cInsertarFunc(2).value = True Then ' Insertar Objeto
468             If FrmMain.cNumFunc(2).Text > 0 Then
470                 objindex = FrmMain.cNumFunc(2).Text
                    If ObjData(objindex).ObjType = 4 And tY >= 21 And tY <= 26 Then
                        FrmMain.StatTxt.Text = "No se coloca arbol en Y=21..26 para evitar moverlo o borrarlo al reparar."
                        Exit Sub

                    End If

472                 If MapData(tX, tY).OBJInfo.objindex <> objindex Or MapData(tX, tY).OBJInfo.Amount <> Val(FrmMain.cCantFunc(2).Text) Then
474                     If Deshacer Then modEdicion.Deshacer_Add "Insertar Objeto" ' Hago deshacer
476                     MapInfo.Changed = 1 'Set changed flag
478                     InitGrh MapData(tX, tY).ObjGrh, ObjData(objindex).grhindex
480                     MapData(tX, tY).OBJInfo.objindex = objindex
482                     MapData(tX, tY).OBJInfo.Amount = Val(FrmMain.cCantFunc(2).Text)
                        Call RebuildFloorLights

484                     Select Case ObjData(objindex).ObjType

                            Case 4, 8, 10, 22 ' Arboles, Carteles, Foros, Yacimientos
486                             MapData(tX, tY).Graphic(MAP_LAYER_OBJECTS) = MapData(tX, tY).objGrh
488                             MapData(tX, tY).Blocked = &HF

                        End Select

                    End If

                End If

490         ElseIf FrmMain.cQuitarFunc(2).value = True Then ' Quitar Objeto

492             If MapData(tX, tY).OBJInfo.objindex <> 0 Or MapData(tX, tY).OBJInfo.Amount <> 0 Then
494                 If Deshacer Then modEdicion.Deshacer_Add "Quitar Objeto" ' Hago deshacer
496                 MapInfo.Changed = 1 'Set changed flag

498                 If MapData(tX, tY).Graphic(MAP_LAYER_OBJECTS).grhindex = MapData(tX, tY).objGrh.grhindex Then MapData(tX, tY).Graphic(MAP_LAYER_OBJECTS).grhindex = 0
500                 MapData(tX, tY).ObjGrh.grhindex = 0
502                 MapData(tX, tY).OBJInfo.objindex = 0
504                 MapData(tX, tY).OBJInfo.Amount = 0
506                 MapData(tX, tY).Blocked = 0
                    Call RebuildFloorLights

                End If

            End If

            ' ***************** Control de Funcion de Triggers *****************
508         If FrmMain.cInsertarTrigger.value = True Then ' Insertar Trigger
510             If TriggerBox < 10 Then
512                 TriggerBox = FrmMain.lListado(4).ListIndex

                End If

514             If MapData(tX, tY).Trigger <> TriggerBox Then
516                 If Deshacer Then modEdicion.Deshacer_Add "Insertar Trigger" ' Hago deshacer
518                 MapInfo.Changed = 1 'Set changed flag
520                 MapData(tX, tY).Trigger = TriggerBox

                End If

522         ElseIf FrmMain.cQuitarTrigger.value = True Then ' Quitar Trigger

524             If MapData(tX, tY).Trigger <> 0 Then
526                 If Deshacer Then modEdicion.Deshacer_Add "Quitar Trigger" ' Hago deshacer
528                 MapInfo.Changed = 1 'Set changed flag
530                 MapData(tX, tY).Trigger = 0

                End If

            End If

532         If FrmMain.insertarParticula.value = True Then

                Dim particulaindex As Integer

534             particulaindex = ReadField(2, FrmMain.ListaParticulas.List(FrmMain.ListaParticulas.ListIndex), Asc("#"))
536             FrmMain.numerodeparticula.Text = ReadField(2, FrmMain.ListaParticulas.List(FrmMain.ListaParticulas.ListIndex), Asc("#"))
537             Call engine.RemoveParticleGhost
538             General_Particle_Create CLng(particulaindex), tX, tY
540             MapData(tX, tY).particle_Index = CLng(particulaindex)
542             MapInfo.Changed = 1

            End If

544         If FrmMain.quitarparticula.value = True Then
546             MapData(tX, tY).particle_group = 0
548             MapData(tX, tY).particle_Index = 0
550             MapInfo.Changed = 1

            End If

552         If FrmMain.insertarLuz.value = True Then
554             MapData(tX, tY).luz.Rango = Val(FrmMain.RangoLuz.Text)
556             MapData(tX, tY).luz.color = CLng(Val(FrmMain.ColorLuz.Text))
558             Call RebuildFloorLights
574             MapInfo.Changed = 1
            End If

576         If FrmMain.QuitarLuz.value = True Then
580             MapData(tX, tY).luz.Rango = 0
582             MapData(tX, tY).luz.color = 0
584             Call RebuildFloorLights
596             MapInfo.Changed = 1
            End If
        End If

        Rem 'Call DibujarMiniMapa
        Exit Sub
ClickEdit_Err:
598     Call RegistrarError(Err.Number, Err.Description, "modEdicion.ClickEdit", Erl)

600     Resume Next

End Sub

Private Sub HandleNpcMoveClick(ByVal tileX As Byte, ByVal tileY As Byte, ByVal saveUndo As Boolean)

        On Error GoTo HandleNpcMoveClick_Err

100     If MovingNpcIndex = 0 Then
            ' Levantar: solo si hay un NPC en el tile
102         If MapData(tileX, tileY).npcIndex <= 0 Then Exit Sub

104         If saveUndo Then modEdicion.Deshacer_Add "Mover NPC" ' Hago deshacer
106         MovingNpcIndex = MapData(tileX, tileY).npcIndex
108         MovingNpcOriginX = tileX
110         MovingNpcOriginY = tileY
112         MapData(tileX, tileY).npcIndex = 0
114         Call EraseChar(MapData(tileX, tileY).CharIndex)
116         MapInfo.Changed = 1
118         FrmMain.StatTxt.Text = "NPC " & MovingNpcIndex & " levantado. Hace clic en un tile libre para soltarlo."
        Else
            ' Soltar: solo en un tile sin NPC
120         If MapData(tileX, tileY).npcIndex > 0 Then Exit Sub

122         Call PlaceNpcAt(MovingNpcIndex, tileX, tileY)
124         FrmMain.StatTxt.Text = "NPC " & MovingNpcIndex & " movido a " & tileX & "," & tileY
126         MovingNpcIndex = 0
        End If

        Exit Sub
HandleNpcMoveClick_Err:
128     Call RegistrarError(Err.Number, Err.Description, "modEdicion.HandleNpcMoveClick", Erl)

130     Resume Next

End Sub

Public Sub CancelNpcMove()
        On Error GoTo CancelNpcMove_Err

100     If MovingNpcIndex = 0 Then Exit Sub

102     Call PlaceNpcAt(MovingNpcIndex, MovingNpcOriginX, MovingNpcOriginY)
104     MovingNpcIndex = 0

        Exit Sub
CancelNpcMove_Err:
106     MovingNpcIndex = 0
108     Call RegistrarError(Err.Number, Err.Description, "modEdicion.CancelNpcMove", Erl)

End Sub

Private Sub PlaceNpcAt(ByVal npcIndex As Integer, ByVal tileX As Byte, ByVal tileY As Byte)
        On Error GoTo PlaceNpcAt_Err

        Dim bodyIndex  As Integer
        Dim headIndex  As Integer
        Dim npcHeading As Byte

100     bodyIndex = ObtenerBodyNpcVisual(npcIndex)
102     headIndex = NpcData(npcIndex).head
104     npcHeading = NpcData(npcIndex).heading
106     Call MakeChar(NextOpenChar(), bodyIndex, headIndex, npcHeading, tileX, tileY)
108     MapData(tileX, tileY).npcIndex = npcIndex
110     MapInfo.Changed = 1

        Exit Sub
PlaceNpcAt_Err:
112     Call RegistrarError(Err.Number, Err.Description, "modEdicion.PlaceNpcAt", Erl)

114     Resume Next

End Sub

Private Sub HandleObjMoveClick(ByVal tileX As Byte, ByVal tileY As Byte, ByVal saveUndo As Boolean)

        On Error GoTo HandleObjMoveClick_Err

100     If MovingObjIndex = 0 Then
            ' Levantar: solo si hay un objeto en el tile
102         If MapData(tileX, tileY).objInfo.ObjIndex <= 0 Then Exit Sub

104         If saveUndo Then modEdicion.Deshacer_Add "Mover Objeto" ' Hago deshacer
106         MovingObjIndex = MapData(tileX, tileY).objInfo.ObjIndex
108         MovingObjAmount = MapData(tileX, tileY).objInfo.Amount
110         MovingObjOriginX = tileX
112         MovingObjOriginY = tileY
114         Call RemoveObjectAt(tileX, tileY)
116         MapInfo.Changed = 1
118         FrmMain.StatTxt.Text = "Objeto " & MovingObjIndex & " levantado. Hace clic en un tile libre para soltarlo."
        Else
            ' Soltar: solo en un tile sin objeto
120         If MapData(tileX, tileY).objInfo.ObjIndex > 0 Then Exit Sub

122         If ObjData(MovingObjIndex).objType = MOVE_OBJ_TYPE_TREE And tileY >= MOVE_OBJ_TREE_MIN_Y And tileY <= MOVE_OBJ_TREE_MAX_Y Then
124             FrmMain.StatTxt.Text = "No se coloca arbol en Y=" & MOVE_OBJ_TREE_MIN_Y & ".." & MOVE_OBJ_TREE_MAX_Y & " para evitar moverlo o borrarlo al reparar."
                Exit Sub
            End If

126         Call PlaceObjectAt(MovingObjIndex, MovingObjAmount, tileX, tileY)
128         FrmMain.StatTxt.Text = "Objeto " & MovingObjIndex & " movido a " & tileX & "," & tileY
130         MovingObjIndex = 0
        End If

        Exit Sub
HandleObjMoveClick_Err:
132     Call RegistrarError(Err.Number, Err.Description, "modEdicion.HandleObjMoveClick", Erl)

134     Resume Next

End Sub

Public Sub CancelObjMove()
        On Error GoTo CancelObjMove_Err

100     If MovingObjIndex = 0 Then Exit Sub

102     Call PlaceObjectAt(MovingObjIndex, MovingObjAmount, MovingObjOriginX, MovingObjOriginY)
104     MovingObjIndex = 0

        Exit Sub
CancelObjMove_Err:
106     MovingObjIndex = 0
108     Call RegistrarError(Err.Number, Err.Description, "modEdicion.CancelObjMove", Erl)

End Sub

Private Sub RemoveObjectAt(ByVal tileX As Byte, ByVal tileY As Byte)
        On Error GoTo RemoveObjectAt_Err

        Dim objectType As Long

100     objectType = ObjData(MapData(tileX, tileY).objInfo.ObjIndex).objType

102     If MapData(tileX, tileY).Graphic(MAP_LAYER_OBJECTS).grhIndex = MapData(tileX, tileY).objGrh.grhIndex Then MapData(tileX, tileY).Graphic(MAP_LAYER_OBJECTS).grhIndex = 0
104     MapData(tileX, tileY).objGrh.grhIndex = 0
106     MapData(tileX, tileY).objInfo.ObjIndex = 0
108     MapData(tileX, tileY).objInfo.Amount = 0

110     Select Case objectType
            Case MOVE_OBJ_TYPE_TREE, MOVE_OBJ_TYPE_SIGN, MOVE_OBJ_TYPE_FORUM, MOVE_OBJ_TYPE_DEPOSIT
112             MapData(tileX, tileY).Blocked = 0
        End Select

114     Call RebuildFloorLights

        Exit Sub
RemoveObjectAt_Err:
116     Call RegistrarError(Err.Number, Err.Description, "modEdicion.RemoveObjectAt", Erl)

118     Resume Next

End Sub

Private Sub PlaceObjectAt(ByVal objectIndex As Integer, ByVal objectAmount As Long, ByVal tileX As Byte, ByVal tileY As Byte)
        On Error GoTo PlaceObjectAt_Err

100     Call InitGrh(MapData(tileX, tileY).objGrh, ObjData(objectIndex).grhIndex)
102     MapData(tileX, tileY).objInfo.ObjIndex = objectIndex
104     MapData(tileX, tileY).objInfo.Amount = objectAmount

106     Select Case ObjData(objectIndex).objType
            Case MOVE_OBJ_TYPE_TREE, MOVE_OBJ_TYPE_SIGN, MOVE_OBJ_TYPE_FORUM, MOVE_OBJ_TYPE_DEPOSIT
108             MapData(tileX, tileY).Graphic(MAP_LAYER_OBJECTS) = MapData(tileX, tileY).objGrh
110             MapData(tileX, tileY).Blocked = MOVE_OBJ_FULL_BLOCK
        End Select

112     Call RebuildFloorLights
114     MapInfo.Changed = 1

        Exit Sub
PlaceObjectAt_Err:
116     Call RegistrarError(Err.Number, Err.Description, "modEdicion.PlaceObjectAt", Erl)

118     Resume Next

End Sub

Private Sub ShowTilePreview(ByVal tileX As Integer, ByVal tileY As Integer)
        On Error GoTo ShowTilePreview_Err

        Dim npcIndex   As Long
        Dim objIndex   As Long
        Dim previewGrh As Long

100     npcIndex = MapData(tileX, tileY).npcIndex
102     objIndex = MapData(tileX, tileY).objInfo.objIndex

104     If npcIndex > 0 Then previewGrh = GetNpcBodyPreviewGrh(npcIndex)

106     If previewGrh = 0 And objIndex > 0 And objIndex <= NumOBJs Then
108         previewGrh = ObjData(objIndex).grhindex
        End If

110     If previewGrh > 0 Then Call GrhRenderToHdcFit(FrmMain.picture1, previewGrh)

        Exit Sub
ShowTilePreview_Err:
112     Call RegistrarError(Err.Number, Err.Description, "modEdicion.ShowTilePreview", Erl)

114     Resume Next
End Sub

Private Function GetNpcBodyPreviewGrh(ByVal npcIndex As Long) As Long
        On Error GoTo GetNpcBodyPreviewGrh_Err

        Dim bodyIndex As Long
        Dim heading   As Long

100     If npcIndex > UBound(NpcData) Then Exit Function

102     bodyIndex = ObtenerBodyNpcVisual(npcIndex)
104     If bodyIndex < 1 Or bodyIndex > UBound(BodyData) Then Exit Function

106     heading = NpcData(npcIndex).heading
108     If heading < LBound(BodyData(bodyIndex).Walk) Or heading > UBound(BodyData(bodyIndex).Walk) Then
110         heading = LBound(BodyData(bodyIndex).Walk)
        End If

112     GetNpcBodyPreviewGrh = BodyData(bodyIndex).Walk(heading).grhindex

        Exit Function
GetNpcBodyPreviewGrh_Err:
114     GetNpcBodyPreviewGrh = 0
116     Call RegistrarError(Err.Number, Err.Description, "modEdicion.GetNpcBodyPreviewGrh", Erl)
End Function

Private Function NpcTieneHeadRender(ByVal npcIdx As Integer) As Boolean

        On Error GoTo NpcTieneHeadRender_Err

        Dim headIdx  As Integer
        Dim heading  As Integer
        Dim h        As Integer

        If npcIdx <= 0 Or npcIdx > UBound(NpcData) Then Exit Function

        headIdx = NpcData(npcIdx).Head
        If headIdx <= 0 Or headIdx > UBound(HeadData) Then Exit Function

        heading = NpcData(npcIdx).Heading
        If heading >= E_Heading.NORTH And heading <= E_Heading.WEST Then
            NpcTieneHeadRender = (HeadData(headIdx).Head(heading).grhindex > 0)
            If NpcTieneHeadRender Then Exit Function
        End If

        For h = E_Heading.NORTH To E_Heading.WEST
            If HeadData(headIdx).Head(h).grhindex > 0 Then
                NpcTieneHeadRender = True
                Exit Function
            End If
        Next h

        Exit Function
NpcTieneHeadRender_Err:
        NpcTieneHeadRender = False

End Function

Public Function Selected_Color(ByVal initialColor As Long)

        On Error GoTo Selected_Color_Err

        Dim c              As Long
        Dim r              As Integer
        Dim g              As Integer
        Dim b              As Integer
        Dim Out            As String
        Dim dialogAccepted As Boolean

        ' El diálogo arranca en el color actual (&HRRGGBB) y no en blanco
100     r = (initialColor And LIGHT_COLOR_RED_MASK) \ LIGHT_COLOR_RED_DIVISOR
102     g = (initialColor And LIGHT_COLOR_GREEN_MASK) \ LIGHT_COLOR_GREEN_DIVISOR
104     b = initialColor And LIGHT_COLOR_BLUE_MASK

106     With FrmMain.CommonDialog1
108         .CancelError = True
110         .flags = cdlCCFullOpen + cdlCCRGBInit
112         .color = RGB(r, g, b)
            On Error Resume Next
114         .ShowColor
116         dialogAccepted = (Err.Number = 0)
            On Error GoTo Selected_Color_Err

118         If dialogAccepted Then c = .color

        End With

        ' Si se cancela, r, g y b conservan el color inicial
120     If dialogAccepted Then
122         r = c And LIGHT_COLOR_BLUE_MASK
124         g = (c \ LIGHT_COLOR_GREEN_DIVISOR) And LIGHT_COLOR_BLUE_MASK
126         b = (c \ LIGHT_COLOR_RED_DIVISOR) And LIGHT_COLOR_BLUE_MASK
        End If

128     Out = "&H" & Right$("0" & Hex$(r), 2) & Right$("0" & Hex$(g), 2) & Right$("0" & Hex$(b), 2)
130     Selected_Color = Out
        Exit Function
Selected_Color_Err:
132     Call RegistrarError(Err.Number, Err.Description, "modEdicion.Selected_Color", Erl)

134     Resume Next

End Function

Private Function FormatLightColor(ByVal color_value As Long) As String
    On Error GoTo FormatLightColor_Err
    Dim red_value   As Long
    Dim green_value As Long
    Dim blue_value  As Long
    ' El editor guarda el color como RGB() de VB: rojo en el byte bajo, azul en el alto
    red_value = color_value And &HFF&
    green_value = (color_value \ &H100&) And &HFF&
    blue_value = (color_value \ &H10000) And &HFF&
    FormatLightColor = "(R " & red_value & ", G " & green_value & ", B " & blue_value & ")"
    Exit Function
FormatLightColor_Err:
    Call RegistrarError(Err.Number, Err.Description, "modEdicion.FormatLightColor", Erl)
    Resume Next
End Function

Private Function SelectParticleInList(ByVal particle_index As Long) As Boolean
    On Error GoTo SelectParticleInList_Err
    Dim list_index As Long
    For list_index = 0 To FrmMain.ListaParticulas.ListCount - 1
        If Val(ReadField(2, FrmMain.ListaParticulas.List(list_index), Asc("#"))) = particle_index Then
            FrmMain.ListaParticulas.ListIndex = list_index
            SelectParticleInList = True
            Exit Function
        End If
    Next list_index
    Exit Function
SelectParticleInList_Err:
    Call RegistrarError(Err.Number, Err.Description, "modEdicion.SelectParticleInList", Erl)
    Resume Next
End Function

Public Sub UpdateLightColorPreview(ByVal lightColor As Long)
        On Error GoTo UpdateLightColorPreview_Err

100     FrmMain.LuzColor.BackColor = RGB((lightColor And LIGHT_COLOR_RED_MASK) \ LIGHT_COLOR_RED_DIVISOR, (lightColor And LIGHT_COLOR_GREEN_MASK) \ LIGHT_COLOR_GREEN_DIVISOR, lightColor And LIGHT_COLOR_BLUE_MASK)
101     FrmMain.LuzColor.Refresh
        Exit Sub
UpdateLightColorPreview_Err:
102     Call RegistrarError(Err.Number, Err.Description, "modEdicion.UpdateLightColorPreview", Erl)

104     Resume Next
End Sub
