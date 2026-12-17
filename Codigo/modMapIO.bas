Attribute VB_Name = "modMapIO"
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
' modMapIO
'
' @remarks Funciones Especificas al trabajo con Archivos de Mapas
' @author gshaxor@gmail.com
' @version 0.1.16
' @date 20060602

Option Explicit

Private MapTitulo As String     ' GS > Almacena el titulo del mapa para el .dat

Private Const MAP_FILE_EXTENSION As String = ".csm"
Private Const MAP_CHANGED_FLAG   As Long = 1

Public Function FileSize(ByVal FileName As String) As Long
        On Error GoTo FalloFile

        Dim nFileNum  As Integer

        Dim lFileSize As Long

100     nFileNum = FreeFile
102     Open filename For Input As nFileNum
104     lFileSize = LOF(nFileNum)
106     Close nFileNum
108     FileSize = lFileSize
        Exit Function
FalloFile:
110     FileSize = -1

End Function

''
' Nos dice si existe el archivo/directorio
'
' @param file Especifica el path
' @param FileType Especifica el tipo de archivo/directorio
' @return   Nos devuelve verdadero o falso
Public Function FileExist(ByVal file As String, ByVal filetype As VbFileAttribute) As Boolean

        On Error GoTo FileExist_Err

        '*************************************************
        'Author: Unkwown
        'Last modified: 26/05/06
        '*************************************************
100     If LenB(Dir(file, filetype)) = 0 Then
102         FileExist = False
        Else
104         FileExist = True

        End If

        Exit Function
FileExist_Err:
106     Call RegistrarError(Err.Number, Err.Description, "modMapIO.FileExist", Erl)

108     Resume Next

End Function

''
' Abre un Mapa
'
' @param Path Especifica el path del mapa
Public Sub AbrirMapa(ByVal Path As String)

        On Error GoTo AbrirMapa_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 01/11/08
        '*************************************************
100     If FormatoIAO = True Then
102         Call MapaV2_Cargar(Path)
        Else
104         Call MapaV3_Cargar(Path)

        End If

        Exit Sub
AbrirMapa_Err:
106     Call RegistrarError(Err.Number, Err.Description, "modMapIO.AbrirMapa", Erl)

108     Resume Next

End Sub

''
' Guarda el Mapa
'
' @param Path Especifica el path del mapa
Public Function GuardarMapa(Optional Path As String) As String
        '*************************************************
        'Author: ^[GS]^
        'Last modified: 01/11/08
        '*************************************************
100     FrmMain.Dialog.CancelError = True

        On Error GoTo ErrHandler

102     If LenB(Path) = 0 Then
104         FrmMain.ObtenerNombreArchivo True
106         Path = FrmMain.Dialog.filename

108         If LenB(Path) = 0 Then Exit Function

        End If

110     Call MapaV2_Guardar(Path)
112     If MapInfo.Changed <> 1 Then GuardarMapa = Path
ErrHandler:

End Function

''
' Nos pregunta donde guardar el mapa en caso de modificarlo
'
' @param Path Especifica si existiera un path donde guardar el mapa
Public Function DeseaGuardarMapa(Optional Path As String) As Boolean

100     DeseaGuardarMapa = ConfirmSaveCurrentMap(Path)

End Function

Public Function ConfirmSaveCurrentMap(ByVal savePath As String) As Boolean
    On Error GoTo ConfirmSaveCurrentMap_Err

    Dim answer As VbMsgBoxResult

100     ConfirmSaveCurrentMap = True
102     If MapInfo.Changed <> 1 Then Exit Function

104     answer = MsgBox("El mapa " & FrmMain.MapPest(4).Caption & " fue modificado." & vbCrLf & _
                    "¿Deseas guardar los cambios?", vbExclamation + vbYesNoCancel, "Cambios sin guardar")

106     Select Case answer
        Case vbYes
108             Call GuardarMapa(savePath)
110             MapInfo.Changed = 0
        Case vbNo
112             MapInfo.Changed = 0
        Case Else
114             ConfirmSaveCurrentMap = False
    End Select

    Exit Function
ConfirmSaveCurrentMap_Err:
116     Call RegistrarError(Err.Number, Err.Description, "modMapIO.ConfirmSaveCurrentMap", Erl)
118     ConfirmSaveCurrentMap = False

End Function

''
' Limpia todo el mapa a uno nuevo
'
Public Sub NuevoMapa()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 21/05/06
        '*************************************************
        On Error Resume Next

        Dim loopc As Integer

        Dim Y     As Integer

        Dim X     As Integer

100     bAutoGuardarMapaCount = 0
        'frmMain.mnuUtirialNuevoFormato.Checked = True
102     FrmMain.mnuReAbrirMapa.Enabled = False
104     FrmMain.TimAutoGuardarMapa.Enabled = False
106     MapaCargado = False
        MostrarNpcDesc = False
        MostrarNpcDescTitulo = ""
        MostrarNpcDescTexto = ""
        MostrarNpcDescX = 0
        MostrarNpcDescY = 0
        MostrarNpcDescBody = 0
        MostrarNpcDescTieneHead = False
        MostrarNpcDescTieneTexto = False
        MostrarNpcDescCombo = 0
        MostrarNpcDescBaseOffsetX = 0
        MostrarNpcDescBaseOffsetY = 0

108     For loopc = 0 To FrmMain.MapPest.Count - 1
110         FrmMain.MapPest(loopc).Enabled = False
        Next
112     FrmMain.MousePointer = 11

114     For Y = YMinMapSize To YMaxMapSize
116         For X = XMinMapSize To XMaxMapSize
                ' Capa 1
118             MapData(X, Y).Graphic(1).grhindex = 1
                ' Bloqueos
120             MapData(X, Y).Blocked = 0
                ' Capas 2, 3 y 4
122             MapData(X, Y).Graphic(2).grhindex = 0
124             MapData(X, Y).Graphic(3).grhindex = 0
126             MapData(X, Y).Graphic(4).grhindex = 0
127             MapData(X, y).Graphic(MAP_LAYER_ROOFS).grhindex = 0

                ' NPCs
128             If MapData(X, Y).CharIndex > 0 Then
                    Dim existingCharIndex As Integer
130                 existingCharIndex = MapData(X, Y).CharIndex

132                 If Not (WalkMode = True And existingCharIndex = UserCharIndex) Then
134                     EraseChar existingCharIndex
                    End If

136                 MapData(X, Y).npcIndex = 0

                End If

                ' OBJs
                MapData(X, Y).OBJInfo.objindex = 0
                MapData(X, Y).OBJInfo.Amount = 0
138             MapData(X, Y).ObjGrh.grhindex = 0
                ' Translados
140             MapData(X, Y).TileExit.Map = 0
142             MapData(X, Y).TileExit.X = 0
144             MapData(X, Y).TileExit.Y = 0
                ' Triggers
146             MapData(X, Y).Trigger = 0
148             InitGrh MapData(X, Y).Graphic(1), 1
150         Next X
152     Next Y

154     MapInfo.MapVersion = 0
156     MapInfo.name = "Nuevo Mapa"
158     MapInfo.Music = 0
160     MapInfo.PK = 0
162     MapInfo.MagiaSinEfecto = 0
164     MapInfo.InviSinEfecto = 0
166     MapInfo.ResuSinEfecto = 0
168     MapInfo.Terreno = "BOSQUE"
170     MapInfo.Zona = "CAMPO"
172     MapInfo.Restringir = "No"
174     MapInfo.NoEncriptarMP = 0
176     Call MapInfo_Actualizar
178     Call DibujarMiniMapa
180     bRefreshRadar = True ' Radar
        'Set changed flag
182     MapInfo.Changed = 0
184     FrmMain.MousePointer = 0
        ' Vacio deshacer
186     modEdicion.Deshacer_Clear
188     MapaCargado = True
190     EngineRun = True

        'FrmMain.SetFocus
End Sub

Public Sub MapaV2_Guardar(ByVal SaveAs As String)
        On Error GoTo ErrorSave

        Dim FreeFileMap As Long

        Dim FreeFileInf As Long

        Dim loopc       As Long

        Dim TempInt     As Integer

        Dim Y           As Long

        Dim X           As Long

        Dim ByFlags     As Byte
        
100     If FormatoIAO Then
102         If Save_Map_Data(SaveAs) Then
103             Call WriteMapChangeLog(SaveAs)
                If IsMinimapOutdated() Then Call UpdateMapMinimap(SaveAs)
            End If
104         MapInfo.Changed = 0
            Exit Sub

        End If

106     Kill SaveAs
108     FrmMain.MousePointer = 11

        ' y borramos el .inf tambien
110     If FileExist(Left(SaveAs, Len(SaveAs) - 4) & ".inf", vbNormal) = True Then
112         Kill Left(SaveAs, Len(SaveAs) - 4) & ".inf"

        End If

        'Open .map file
114     FreeFileMap = FreeFile
116     Open SaveAs For Binary As FreeFileMap
118     Seek FreeFileMap, 1
120     SaveAs = Left(SaveAs, Len(SaveAs) - 4)
122     SaveAs = SaveAs & ".inf"
        'Open .inf file
124     FreeFileInf = FreeFile
126     Open SaveAs For Binary As FreeFileInf
128     Seek FreeFileInf, 1
        'map Header
        ' Version del Mapa
        'If FrmMain.lblMapVersion.Caption < 32767 Then
        '    FrmMain.lblMapVersion.Caption = FrmMain.lblMapVersion + 1
        '    frmMapInfo.txtMapVersion = FrmMain.lblMapVersion.Caption
        'End If
130     Put FreeFileMap, , CInt(1)
132     Put FreeFileMap, , MiCabecera
134     Put FreeFileMap, , CByte(Llueve)
136     Put FreeFileMap, , CByte(Nieba)
138     Put FreeFileMap, , CByte(nieblaV)
140     Put FreeFileMap, , CLng(ColorAmb)
142     Put FreeFileMap, , CInt(Ambiente)
144     Put FreeFileMap, , CInt(AmbienteNoche)
146     Put FreeFileMap, , CInt(MidiMusic)
148     Put FreeFileMap, , CInt(Mp3Music)
150     Put FreeFileMap, , TempInt
152     Put FreeFileMap, , TempInt
154     Put FreeFileMap, , TempInt
156     Put FreeFileMap, , TempInt
158     Put FreeFileMap, , TempInt 'Cabezera Particulas
160     Put FreeFileMap, , TempInt 'Cabezera Luces
        'inf Header
162     Put FreeFileInf, , TempInt
164     Put FreeFileInf, , TempInt
166     Put FreeFileInf, , TempInt
168     Put FreeFileInf, , TempInt
170     Put FreeFileInf, , TempInt

        'Write .map file
172     For Y = YMinMapSize To YMaxMapSize
174         For X = XMinMapSize To XMaxMapSize
176             ByFlags = 0

178             If MapData(X, Y).Blocked = 1 Then ByFlags = ByFlags Or 1
180             If MapData(X, Y).Graphic(2).grhindex Then ByFlags = ByFlags Or 2
182             If MapData(X, Y).Graphic(3).grhindex Then ByFlags = ByFlags Or 4
184             If MapData(X, Y).Graphic(4).grhindex Then ByFlags = ByFlags Or 8
186             If MapData(X, Y).Trigger Then ByFlags = ByFlags Or 16
188             If MapData(X, Y).particle_group Then ByFlags = ByFlags Or 32
190             If MapData(X, Y).luz.Rango Then ByFlags = ByFlags Or 64
192             Put FreeFileMap, , ByFlags
194             Put FreeFileMap, , MapData(X, Y).Graphic(1).grhindex

196             For loopc = 2 To 4

198                 If MapData(X, Y).Graphic(loopc).grhindex Then Put FreeFileMap, , MapData(X, Y).Graphic(loopc).grhindex
200             Next loopc

202             If MapData(X, Y).Trigger Then Put FreeFileMap, , MapData(X, Y).Trigger
204             If MapData(X, Y).particle_group > 0 Then Put FreeFileMap, , MapData(X, Y).particle_Index

                ' MsgBox ("Particula: " & MapData(X, y).particle_group & " en: " & X & "-" & y)
206             If MapData(X, Y).luz.Rango > 0 Then
                    'MsgBox ("Luz: " & MapData(X, y).Luz.Rango & " en: " & X & "-" & y & "Color: " & MapData(X, y).Luz.Color)
208                 Put FreeFileMap, , MapData(X, Y).luz.Rango
210                 Put FreeFileMap, , MapData(X, Y).luz.color

                End If

                '.inf file
212             ByFlags = 0

214             If MapData(X, Y).TileExit.Map Then ByFlags = ByFlags Or 1
216             If MapData(X, Y).npcIndex Then ByFlags = ByFlags Or 2
218             If MapData(X, Y).OBJInfo.objindex Then ByFlags = ByFlags Or 4
220             Put FreeFileInf, , ByFlags

222             If MapData(X, Y).TileExit.Map Then
224                 Put FreeFileInf, , MapData(X, Y).TileExit.Map
226                 Put FreeFileInf, , MapData(X, Y).TileExit.X
228                 Put FreeFileInf, , MapData(X, Y).TileExit.Y

                End If

230             If MapData(X, Y).npcIndex Then
232                 Put FreeFileInf, , CInt(MapData(X, Y).npcIndex)

                End If

234             If MapData(X, Y).OBJInfo.objindex Then
236                 Put FreeFileInf, , MapData(X, Y).OBJInfo.objindex
238                 Put FreeFileInf, , MapData(X, Y).OBJInfo.Amount

                End If

240         Next X
242     Next Y

        'Close .map file
244     Close FreeFileMap
        'Close .inf file
246     Close FreeFileInf
248     Call Pestania(SaveAs)
        'write .dat file
250     SaveAs = Left$(SaveAs, Len(SaveAs) - 4) & ".dat"
252     MapInfo_Guardar SaveAs
        'Change mouse icon
254     FrmMain.MousePointer = 0
256     MapInfo.Changed = 0
        Exit Sub
ErrorSave:
258     MsgBox "Error en GuardarV2, nro. " & Err.Number & " - " & Err.Description

End Sub

Public Sub UpdateMapMinimap(ByVal mapRoute As String)
        On Error GoTo UpdateMapMinimap_Err

        Dim mapName     As String
        Dim minimapPath As String

100     mapName = LCase$(mid$(mapRoute, InStrRev(mapRoute, "\") + 1))
102     If InStrRev(mapName, ".") > 0 Then mapName = Left$(mapName, InStrRev(mapName, ".") - 1)

104     If Left$(mapName, Len(MAP_RENDER_FILE_PREFIX)) <> MAP_RENDER_FILE_PREFIX Then Exit Sub
106     If Not IsNumeric(mid$(mapName, Len(MAP_RENDER_FILE_PREFIX) + 1)) Then Exit Sub

108     minimapPath = App.Path & MINIMAP_FOLDER & mapName & ".bmp"

110     If engine.SaveMapMinimap(minimapPath) Then
112         Call DibujarMiniMapa
113         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Minimapa generado: " & mapName & ".bmp", 255, 255, 255, False, True, False)
        Else
114         Call AddtoRichTextBox(FrmMain.RichTextBox1, "No se pudo generar el minimapa de " & mapName & ".", 255, 100, 100, False, True, False)
        End If

        Exit Sub
UpdateMapMinimap_Err:
116     Call RegistrarError(Err.Number, Err.Description, "modMapIO.UpdateMapMinimap", Erl)
End Sub

Public Sub GenerateWorldMinimaps()

        On Error GoTo GenerateWorldMinimaps_Err

        Dim mapsFolder      As String
        Dim originalMapPath As String
        Dim mapFileName     As String
        Dim mapFiles        As Collection
        Dim mapFile         As Variant
        Dim generatedCount  As Long
        Dim failedCount     As Long

100     If Not FormatoIAO Then
102         Call MsgBox("Esta opción solo está disponible con el formato " & MAP_FILE_EXTENSION & ".", vbExclamation, "Minimapas")
            Exit Sub
        End If

104     If Not MapaCargado Or LenB(PATH_Save) = 0 Then
106         Call MsgBox("Abrí un mapa primero: se usa su carpeta para buscar el resto.", vbExclamation, "Minimapas")
            Exit Sub
        End If

108     If MapInfo.Changed = MAP_CHANGED_FLAG Then
110         Call MsgBox("El mapa " & FrmMain.MapPest(4).Caption & " tiene cambios sin guardar." & vbCrLf & _
                        "Guardalo antes de generar los minimapas.", vbExclamation, "Minimapas")
            Exit Sub
        End If

112     If MsgBox("¿Estás seguro de que deseas generar los minimapas de todo el mundo?", vbQuestion + vbYesNo, "Minimapas") <> vbYes Then Exit Sub

114     mapsFolder = PATH_Save
116     originalMapPath = mapsFolder & FrmMain.MapPest(4).Caption & MAP_FILE_EXTENSION

        ' Primero se juntan los archivos: la carga de mapas puede usar Dir() y cortar el recorrido.
118     Set mapFiles = New Collection
120     mapFileName = Dir$(mapsFolder & "*" & MAP_FILE_EXTENSION)
122     Do While LenB(mapFileName) > 0
124         Call mapFiles.Add(mapsFolder & mapFileName)
126         mapFileName = Dir$()
        Loop

128     FrmMain.Enabled = False

130     For Each mapFile In mapFiles
132         FrmMain.MousePointer = vbHourglass

            ' Igual que MapPest_Click: se limpia el mapa antes de cargar, porque la carga no borra lo anterior.
134         Call NuevoMapa
            ' NuevoMapa deja MapaCargado en True: se resetea para detectar si la carga falla.
136         MapaCargado = False
138         Call AbrirMapa(CStr(mapFile))

140         If MapaCargado Then
142             Call UpdateMapMinimap(CStr(mapFile))
144             generatedCount = generatedCount + 1
            Else
146             failedCount = failedCount + 1
148             Call AddtoRichTextBox(FrmMain.RichTextBox1, "No se pudo cargar " & CStr(mapFile) & ".", 255, 100, 100, False, True, False)
            End If

150         DoEvents
        Next mapFile

        ' Se vuelve a abrir el mapa original, con el mismo flujo que MapPest_Click.
152     Call NuevoMapa
154     Call AbrirMapa(originalMapPath)
156     EngineRun = True

158     FrmMain.MousePointer = vbDefault
160     FrmMain.Enabled = True

162     Call AddtoRichTextBox(FrmMain.RichTextBox1, "Minimapas del mundo: " & generatedCount & " generados, " & failedCount & " con error.", 255, 255, 255, False, True, False)

        Exit Sub
GenerateWorldMinimaps_Err:
164     Call RegistrarError(Err.Number, Err.Description, "modMapIO.GenerateWorldMinimaps", Erl)

166     Resume Next

End Sub
' @param Map Especifica el Path del mapa
Public Sub MapaV3_Cargar(ByVal Map As String)

        '<EhHeader>
        On Error GoTo MapaV3_Cargar_Err

        '</EhHeader>
        Dim loopc       As Integer

        Dim TempInt     As Integer

        Dim Body        As Integer

        Dim Head        As Integer

        Dim Heading     As Byte

        Dim Y           As Integer

        Dim X           As Integer

        Dim i           As Byte

        Dim ByFlags     As Byte

        Dim FreeFileMap As Long

        Dim FreeFileInf As Long

100     DoEvents
        'Change mouse icon
102     FrmMain.MousePointer = 11
        'Open files
104     FreeFileMap = FreeFile
106     Open Map For Binary As FreeFileMap
108     Seek FreeFileMap, 1
110     Map = Left$(Map, Len(Map) - 4)
112     Map = Map & ".inf"
114     FreeFileInf = FreeFile
116     Open Map For Binary As FreeFileInf
118     Seek FreeFileInf, 1
        'Cabecera map
120     Get FreeFileMap, , MapInfo.MapVersion
122     Get FreeFileMap, , MiCabecera
124     Get FreeFileMap, , TempInt
126     Get FreeFileMap, , TempInt
128     Get FreeFileMap, , TempInt
130     Get FreeFileMap, , TempInt
        'Cabecera inf
132     Get FreeFileInf, , TempInt
134     Get FreeFileInf, , TempInt
136     Get FreeFileInf, , TempInt
138     Get FreeFileInf, , TempInt
140     Get FreeFileInf, , TempInt

        'Vamos a limpiar las luces y particulas del mapa anterior
        'Engine.Particle_Group_Remove_All
        'Load arrays Ver ReyarB
142     For Y = YMinMapSize To YMaxMapSize
144         For X = XMinMapSize To XMaxMapSize

146             With MapData(X, Y)

148                 For i = 0 To 3

150                     If .light_value(i) = True Then
152                         .light_value(i) = False

                        End If

154                 Next i

156                 Get FreeFileMap, , ByFlags
158                 .Blocked = (ByFlags And 1)
                    'Layer 1
160                 Get FreeFileMap, , .Graphic(1).grhindex
162                 Call InitGrh(.Graphic(1), .Graphic(1).grhindex)

                    'Layer 2 used?
164                 If ByFlags And 2 Then
166                     Get FreeFileMap, , .Graphic(2).grhindex
168                     Call InitGrh(.Graphic(2), .Graphic(2).grhindex)
                    Else
170                     .Graphic(2).grhindex = 0

                    End If

                    'Layer 3 used?
172                 If ByFlags And 4 Then
174                     Get FreeFileMap, , .Graphic(3).grhindex
176                     Call InitGrh(.Graphic(3), .Graphic(3).grhindex)
                    Else
178                     .Graphic(3).grhindex = 0

                    End If

                    'Layer 4 used?
180                 If ByFlags And 8 Then
182                     Get FreeFileMap, , .Graphic(4).grhindex
184                     Call InitGrh(.Graphic(4), .Graphic(4).grhindex)
                    Else
186                     .Graphic(4).grhindex = 0

                    End If

                    'Trigger used?
188                 If ByFlags And 16 Then
190                     Get FreeFileMap, , .Trigger
                    Else
192                     .Trigger = 0

                    End If

                    'Cargamos el archivo ".INF"
194                 Get FreeFileInf, , ByFlags

196                 If ByFlags And 1 Then

198                     With .TileExit
200                         Get FreeFileInf, , .Map
202                         Get FreeFileInf, , .X
204                         Get FreeFileInf, , .Y

                        End With

                    End If

206                 If ByFlags And 2 Then
                        'Get and make NPC
208                     Get FreeFileInf, , .npcIndex

210                     If .npcIndex < 0 Or .npcIndex > 592 Then
212                         .npcIndex = 0
                        Else
214                         Body = ObtenerBodyNpcVisual(.npcIndex)
216                         Head = NpcData(.npcIndex).Head
218                         Heading = NpcData(.npcIndex).Heading
220                         Call MakeChar(NextOpenChar(), Body, Head, Heading, X, Y)

                        End If

                    End If

222                 If ByFlags And 4 Then
                        'Get and make Object
224                     Get FreeFileInf, , .OBJInfo.objindex
226                     Get FreeFileInf, , .OBJInfo.Amount

228                     If .OBJInfo.objindex > 0 And ObjData(.OBJInfo.objindex).grhindex > 0 Then
230                         Call InitGrh(.ObjGrh, ObjData(.OBJInfo.objindex).grhindex)

                        End If

                    End If

                End With

232         Next X
234     Next Y

        'Close files
236     Close FreeFileMap
238     Close FreeFileInf
240     Map = Left$(Map, Len(Map) - 4) & ".dat"
242     Call MapInfo_Cargar(Map)

244     With FrmMain
            '        FrmMain.lblMapVersion.Caption = MapInfo.MapVersion
            'Set changed flag
246         MapInfo.Changed = 0
            ' Vacia el Deshacer
248         Call modEdicion.Deshacer_Clear
            'Change mouse icon
250         .MousePointer = 0
252         Call DibujarMiniMapa

        End With

254     MapaCargado = True
        Exit Sub
        '<EhFooter>
        Exit Sub
MapaV3_Cargar_Err:
        MsgBox Err.Description & vbCrLf & "in WorldEditor.modMapIO.MapaV3_Cargar " & "at line " & Erl, vbExclamation + vbOKOnly, "Application Error"

        Resume Next

        '</EhFooter>
End Sub

Public Sub MapaV2_Cargar(ByVal Map As String)
        On Error GoTo MapaV2_Cargar_Err

100     If FormatoIAO Then
102         Load_Map_Data_CSM (Map)

            Dim ObtenerMapa As String

104         ObtenerMapa = FrmMain.MapPest(4).Caption
106         FrmMain.Label16.Caption = ReadField(3, ObtenerMapa, Asc("a"))
107         Call FrmMain.ApplyMapNameFromNameMapa
            Exit Sub

        End If

        Dim loopc       As Integer

        Dim TempInt     As Integer

        Dim Body        As Integer

        Dim Head        As Integer

        Dim Heading     As Byte

        Dim Y           As Integer

        Dim X           As Integer

        Dim ByFlags     As Byte

        Dim FreeFileMap As Long

        Dim FreeFileInf As Long

108     DoEvents
        'Change mouse icon
110     FrmMain.MousePointer = 11
        'Open files
112     FreeFileMap = FreeFile
114     Open Map For Binary As FreeFileMap
116     Seek FreeFileMap, 1
118     Map = Left(Map, Len(Map) - 4)
120     Map = Map & ".inf"
122     FreeFileInf = FreeFile
124     Open Map For Binary As FreeFileInf
126     Seek FreeFileInf, 1
        'Cabecera map
128     Get FreeFileMap, , MapInfo.MapVersion
130     Get FreeFileMap, , MiCabecera
132     Get FreeFileMap, , Llueve
134     Get FreeFileMap, , Nieba
136     Get FreeFileMap, , TempInt
138     Get FreeFileMap, , TempInt
140     Get FreeFileMap, , TempInt
142     Get FreeFileMap, , TempInt

144     If Not formatoAo Then
146         Get FreeFileMap, , TempInt 'Cabezara Particula
148         Get FreeFileMap, , TempInt 'Cabezara Luces

        End If

        'Cabecera inf
150     Get FreeFileInf, , TempInt
152     Get FreeFileInf, , TempInt
154     Get FreeFileInf, , TempInt
156     Get FreeFileInf, , TempInt
158     Get FreeFileInf, , TempInt
160     engine.Light_Remove_All
        Call RemoveAllFloorLights
162     engine.Particle_Group_Remove_All

        'Load arrays
164     For Y = YMinMapSize To YMaxMapSize
166         For X = XMinMapSize To XMaxMapSize
168             Get FreeFileMap, , ByFlags
170             MapData(X, Y).Blocked = (ByFlags And 1)
172             Get FreeFileMap, , MapData(X, Y).Graphic(1).grhindex
174             InitGrh MapData(X, Y).Graphic(1), MapData(X, Y).Graphic(1).grhindex

                'Layer 2 used
176             If ByFlags And 2 Then
178                 Get FreeFileMap, , MapData(X, Y).Graphic(2).grhindex
180                 InitGrh MapData(X, Y).Graphic(2), MapData(X, Y).Graphic(2).grhindex
                Else
182                 MapData(X, Y).Graphic(2).grhindex = 0

                End If

                'Layer 3 used
184             If ByFlags And 4 Then
186                 Get FreeFileMap, , MapData(X, Y).Graphic(3).grhindex
188                 InitGrh MapData(X, Y).Graphic(3), MapData(X, Y).Graphic(3).grhindex
                Else
190                 MapData(X, Y).Graphic(3).grhindex = 0

                End If

                'Layer 4 used
192             If ByFlags And 8 Then
194                 Get FreeFileMap, , MapData(X, Y).Graphic(4).grhindex
196                 InitGrh MapData(X, Y).Graphic(4), MapData(X, Y).Graphic(4).grhindex
                Else
198                 MapData(X, Y).Graphic(4).grhindex = 0

                End If

                'Trigger used
200             If ByFlags And 16 Then
202                 Get FreeFileMap, , MapData(X, Y).Trigger
                Else
204                 MapData(X, Y).Trigger = 0

                End If

206             If Not formatoAo Then
208                 If ByFlags And 32 Then
210                     Get FreeFileMap, , MapData(X, Y).particle_Index

212                     If MapData(X, Y).particle_Index > 0 Then
214                         General_Particle_Create MapData(X, Y).particle_Index, X, Y

                        End If

                    Else
216                     MapData(X, Y).particle_group = 0

                    End If

218                 If ByFlags And 64 Then
220                     Get FreeFileMap, , MapData(X, Y).luz.Rango
222                     Get FreeFileMap, , MapData(X, Y).luz.color

224                     If MapData(X, Y).luz.Rango > 0 Then
226                         Call AddFloorLight(X, y, MapData(X, y).luz.color, MapData(X, y).luz.Rango)
                        End If

                    Else
228                     MapData(X, Y).luz.Rango = 0
230                     MapData(X, Y).luz.color = 0

                    End If

                End If

                '.inf file
232             Get FreeFileInf, , ByFlags

234             If ByFlags And 1 Then
236                 Get FreeFileInf, , MapData(X, Y).TileExit.Map
238                 Get FreeFileInf, , MapData(X, Y).TileExit.X
240                 Get FreeFileInf, , MapData(X, Y).TileExit.Y

                End If

242             If ByFlags And 2 Then
                    'Get and make NPC
244                 Get FreeFileInf, , MapData(X, Y).npcIndex

246                 If MapData(X, Y).npcIndex > 0 Then
248                     MapData(X, Y).npcIndex = 0
                    Else
250                     Body = ObtenerBodyNpcVisual(MapData(X, Y).npcIndex)
252                     Head = NpcData(MapData(X, Y).npcIndex).Head
254                     Heading = NpcData(MapData(X, Y).npcIndex).Heading
256                     Call MakeChar(NextOpenChar(), Body, Head, Heading, X, Y)

                    End If

                End If

258             If ByFlags And 4 Then
                    'Get and make Object
260                 Get FreeFileInf, , MapData(X, Y).OBJInfo.objindex
262                 Get FreeFileInf, , MapData(X, Y).OBJInfo.Amount

264                 If MapData(X, Y).OBJInfo.objindex > 0 Then
266                     InitGrh MapData(X, Y).ObjGrh, ObjData(MapData(X, Y).OBJInfo.objindex).grhindex

                    End If

                End If

268         Next X
270     Next Y

        'Close files
272     Close FreeFileMap
274     Close FreeFileInf
276     Call Pestania(Map)
278     Call DibujarMiniMapa
280     Call RebuildFloorLights
282     bRefreshRadar = True ' Radar
284     Map = Left$(Map, Len(Map) - 4) & ".dat"
286     MapInfo_Cargar Map

        'FrmMain.lblMapVersion.Caption = MapInfo.MapVersion
288     If Nieba Then
290         FrmMain.Check2.value = 1
        Else
292         FrmMain.Check2.value = 0

        End If

294     If nieblaV Then
296         FrmMain.niebla.value = 1
        Else
298         FrmMain.niebla.value = 0

        End If

        ' If ColorAmb = -1 Then
        '     FrmMain.Check3.value = 1
        '     FrmMain.Picture3.BackColor = CLng(&HFFFFFF)
        '     engine.Map_Base_Light_Set &HFFFFFF
        ' Else
        '     engine.Map_Base_Light_Set ColorAmb
        '     FrmMain.Picture3.BackColor = CLng(ColorAmb)
        '
        ' FrmMain.Check3.value = 0
        ' End If
300     FrmMain.TxtWav.Text = Ambiente
302     FrmMain.TxtMidi.Text = MidiMusic
304     FrmMain.TxtMp3.Text = Mp3Music

306     If Llueve Then
308         FrmMain.check1.value = 1
        Else
310         FrmMain.check1.value = 0

        End If

312     MapDat.music_numberHi = Mp3Music
314     MapDat.ambient = Ambiente
316     MapDat.lluvia = Llueve
318     MapDat.nieve = Nieba
320     MapDat.niebla = nieblaV
        'Set changed flag
322     MapInfo.Changed = 0
        ' Vacia el Deshacer
324     modEdicion.Deshacer_Clear
        'Change mouse icon
326     FrmMain.MousePointer = 0
328     MapaCargado = True
        Exit Sub
MapaV2_Cargar_Err:
330     Call RegistrarError(Err.Number, Err.Description, "modMapIO.MapaV2_Cargar", Erl)

332     Resume Next

End Sub

' *****************************************************************************
' MAPINFO *********************************************************************
' *****************************************************************************
''
' Guardar Informacion del Mapa (.dat)
'
' @param Archivo Especifica el Path del archivo .DAT
Public Sub MapInfo_Guardar(ByVal Archivo As String)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 28/05/06 - Refactorizado 2026-04-25
        '*************************************************
        On Error GoTo MapInfo_Guardar_Err

        Dim zonaBitArray As Long

100     If LenB(MapTitulo) = 0 Then
102         MapTitulo = NameMap_Save

        End If

        ' Convertir zona String a BitArray para almacenamiento optimizado
104     zonaBitArray = StringToZoneBitArray(MapInfo.Zona)

106     Call WriteVar(Archivo, MapTitulo, "Name", MapInfo.name)
108     Call WriteVar(Archivo, MapTitulo, "MusicNum", MapInfo.Music)
110     Call WriteVar(Archivo, MapTitulo, "MagiaSinefecto", Val(MapInfo.MagiaSinEfecto))
112     Call WriteVar(Archivo, MapTitulo, "InviSinEfecto", Val(MapInfo.InviSinEfecto))
114     Call WriteVar(Archivo, MapTitulo, "ResuSinEfecto", Val(MapInfo.ResuSinEfecto))
116     Call WriteVar(Archivo, MapTitulo, "NoEncriptarMP", Val(MapInfo.NoEncriptarMP))
118     Call WriteVar(Archivo, MapTitulo, "Light", MapInfo.Light)
120     Call WriteVar(Archivo, MapTitulo, "Terreno", MapInfo.Terreno)
        
        ' Guardar ambos formatos para compatibilidad
122     Call WriteVar(Archivo, MapTitulo, "Zona", MapInfo.Zona)
124     Call WriteVar(Archivo, MapTitulo, "ZonaBitArray", CLng(zonaBitArray))
        
126     Call WriteVar(Archivo, MapTitulo, "Restringir", MapInfo.Restringir)
128     Call WriteVar(Archivo, MapTitulo, "KeepInviOnAttack", str(MapInfo.invicata))

130     If MapInfo.PK Then
132         Call WriteVar(Archivo, MapTitulo, "Pk", "0")
        Else
134         Call WriteVar(Archivo, MapTitulo, "Pk", "1")

        End If

        Exit Sub
MapInfo_Guardar_Err:
136     Call RegistrarError(Err.Number, Err.Description, "modMapIO.MapInfo_Guardar", Erl)

138     Resume Next

End Sub

''
' Abrir Informacion del Mapa (.dat)
' Carga zona desde BitArray si existe, sino usa String para compatibilidad
'
' @param Archivo Especifica el Path del archivo .DAT
Public Sub MapInfo_Cargar(ByVal Archivo As String)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 02/06/06 - Refactorizado 2026-04-25
        '*************************************************
        On Error Resume Next

        Dim Leer  As New clsIniReader

        Dim loopc As Integer

        Dim Path  As String
        
        Dim zonaBitArray As Long
        Dim zoneStringFromBitArray As String

100     MapTitulo = Empty
102     Leer.Initialize Archivo

104     For loopc = Len(Archivo) To 1 Step -1

106         If mid(Archivo, loopc, 1) = "\" Then
108             Path = Left(Archivo, loopc)
                Exit For

            End If

        Next
110     Archivo = Right(Archivo, Len(Archivo) - (Len(Path)))
112     MapTitulo = UCase(Left(Archivo, Len(Archivo) - 4))
114     MapInfo.name = Leer.GetValue(MapTitulo, "Name")
116     MapInfo.Music = Leer.GetValue(MapTitulo, "MusicNum")
118     MapInfo.MagiaSinEfecto = Val(Leer.GetValue(MapTitulo, "MagiaSinEfecto"))
120     MapInfo.InviSinEfecto = Val(Leer.GetValue(MapTitulo, "InviSinEfecto"))
122     MapInfo.ResuSinEfecto = Val(Leer.GetValue(MapTitulo, "ResuSinEfecto"))
124     MapInfo.NoEncriptarMP = Val(Leer.GetValue(MapTitulo, "NoEncriptarMP"))
126     MapInfo.Light = Leer.GetValue(MapTitulo, "Light")

128     If Val(Leer.GetValue(MapTitulo, "Pk")) = 0 Then
130         MapInfo.PK = True
        Else
132         MapInfo.PK = False

        End If

134     MapInfo.Terreno = Leer.GetValue(MapTitulo, "Terreno")
        
        ' Manejo implicito: Intenta cargar desde BitArray, sino usa String
136     zonaBitArray = Val(Leer.GetValue(MapTitulo, "ZonaBitArray"))
        
138     If zonaBitArray > 0 Then
            ' BitArray existe: convertir a String
140         zoneStringFromBitArray = ZoneBitArrayToString(zonaBitArray)
142         MapInfo.Zona = zoneStringFromBitArray
        Else
            ' Compatibilidad: cargar desde campo String original
144         MapInfo.Zona = Leer.GetValue(MapTitulo, "Zona")
        End If
        
146     MapInfo.Restringir = Leer.GetValue(MapTitulo, "Restringir")
148     MapInfo.invicata = Val(Leer.GetValue(MapTitulo, "KeepInviOnAttack"))
        
        'FORMATO IAO
150     MapDat.map_name = MapInfo.name
152     MapDat.InviCata_mode = MapInfo.invicata
154     MapDat.restrict_mode = MapInfo.Restringir
156     MapDat.music_numberLow = MapInfo.Music
158     MapDat.zone = MapInfo.Zona
160     MapDat.terrain = MapInfo.Terreno
162     MidiMusic = MapDat.music_numberLow
164     Call MapInfo_Actualizar

End Sub

''
' Actualiza el formulario de MapInfo
'
Public Sub MapInfo_Actualizar()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 02/06/06
        '*************************************************
        On Error Resume Next

        ' Mostrar en Formularios
100     frmMapInfo.txtMapNombre.Text = MapInfo.name
102     frmMapInfo.txtMapMusica.Text = MapInfo.Music
104     frmMapInfo.txtMapTerreno.Text = MapInfo.Terreno
106     frmMapInfo.txtMapZona.Text = MapInfo.Zona
108     frmMapInfo.chkMapInvicata.value = MapInfo.invicata
110     frmMapInfo.chkMapMagiaSinEfecto.value = MapInfo.MagiaSinEfecto
112     frmMapInfo.chkMapInviSinEfecto.value = MapInfo.InviSinEfecto
114     frmMapInfo.chkMapResuSinEfecto.value = MapInfo.ResuSinEfecto

End Sub
''
' Calcula la orden de Pestanas
'
' @param Map Especifica path del mapa
Public Sub Pestania(ByVal Map As String)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 28/05/06
        '*************************************************
        On Error GoTo Pestanas_Err

        Dim loopc As Integer

100     If FormatoIAO Then

102         For loopc = Len(Map) To 1 Step -1

104             If mid(Map, loopc, 1) = "\" Then
106                 PATH_Save = Left(Map, loopc)
                    Exit For

                End If

            Next
108         Map = Right(Map, Len(Map) - (Len(PATH_Save)))

110         For loopc = Len(Left(Map, Len(Map) - 4)) To 1 Step -1

112             If IsNumeric(mid(Left(Map, Len(Map) - 4), loopc, 1)) = False Then
114                 NumMap_Save = Right(Left(Map, Len(Map) - 4), Len(Left(Map, Len(Map) - 4)) - loopc)
116                 NameMap_Save = Left(Map, loopc)
                    Exit For

                End If

            Next

118         For loopc = (NumMap_Save - 4) To (NumMap_Save + 8)

120             If FileExist(PATH_Save & NameMap_Save & loopc & ".csm", vbArchive) = True Then
122                 FrmMain.MapPest(loopc - NumMap_Save + 4).visible = True
124                 FrmMain.MapPest(loopc - NumMap_Save + 4).Enabled = True
126                 FrmMain.MapPest(loopc - NumMap_Save + 4).Caption = NameMap_Save & loopc
                Else
128                 FrmMain.MapPest(loopc - NumMap_Save + 4).visible = False

                End If

            Next
        Else

130         For loopc = Len(Map) To 1 Step -1

132             If mid(Map, loopc, 1) = "\" Then
134                 PATH_Save = Left(Map, loopc)
                    Exit For

                End If

            Next
136         Map = Right(Map, Len(Map) - (Len(PATH_Save)))

138         For loopc = Len(Left(Map, Len(Map) - 4)) To 1 Step -1

140             If IsNumeric(mid(Left(Map, Len(Map) - 4), loopc, 1)) = False Then
142                 NumMap_Save = Right(Left(Map, Len(Map) - 4), Len(Left(Map, Len(Map) - 4)) - loopc)
144                 NameMap_Save = Left(Map, loopc)
                    Exit For

                End If

            Next

146         For loopc = (NumMap_Save - 4) To (NumMap_Save + 8)

148             If FileExist(PATH_Save & NameMap_Save & loopc & ".map", vbArchive) = True Then
150                 FrmMain.MapPest(loopc - NumMap_Save + 4).visible = True
152                 FrmMain.MapPest(loopc - NumMap_Save + 4).Enabled = True
154                 FrmMain.MapPest(loopc - NumMap_Save + 4).Caption = NameMap_Save & loopc
                Else
156                 FrmMain.MapPest(loopc - NumMap_Save + 4).visible = False

                End If

            Next

        End If

        Exit Sub
Pestanas_Err:
158     Call RegistrarError(Err.Number, Err.Description, "modMapIO.Pestanas", Erl)

160     Resume Next

End Sub
