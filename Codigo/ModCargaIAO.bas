Attribute VB_Name = "ModCargaIAO"
Option Explicit

Public FormatoIAO As Boolean

'***************************
'Sinuhe - Map format .CSM
'***************************
'The only current map
Private Type Position

    X As Integer
    Y As Integer

End Type

'Item type
Private Type tItem

    objindex As Integer
    Amount As Integer

End Type

Private Type tWorldPos

    Map As Integer
    X As Integer
    Y As Integer

End Type

Private Type Grh

    grhindex As Long
    FrameCounter As Single
    speed As Single
    Started As Byte
    alpha_blend As Boolean
    angle As Single

End Type

Private Type GrhData

    sX As Integer
    sY As Integer
    fileNum As Integer
    pixelWidth As Integer
    pixelHeight As Integer
    TileWidth As Single
    TileHeight As Single
    NumFrames As Integer
    Frames() As Integer
    speed As Integer
    mini_map_color As Long

End Type

Private Type tMapHeader

    NumeroBloqueados As Long
    NumeroLayers(1 To MAP_LAYER_COUNT) As Long
    NumeroTriggers As Long
    NumeroLuces As Long
    NumeroParticulas As Long
    NumeroNPCs As Long
    NumeroOBJs As Long
    NumeroTE As Long

End Type

Private Type tDatosBloqueadosOld

    X As Integer
    Y As Integer

End Type

Private Type tDatosBloqueados

    X As Integer
    Y As Integer
    lados As Byte

End Type

Private Type tDatosGrh
    X As Integer
    Y As Integer
    grhindex As Long
End Type

'Contenedor para guardar los tiles de una capa (VB6 no permite arrays de arrays dinamicos)
Private Type tCapaGrh
    Datos() As tDatosGrh
End Type

Private Type tDatosTrigger

    X As Integer
    Y As Integer
    Trigger As Integer

End Type

Private Type tDatosLuces

    X As Integer
    Y As Integer
    color As Long
    Rango As Byte

End Type

Private Type tDatosParticulas

    X As Integer
    Y As Integer
    particula As Long

End Type

Private Type tDatosNPC

    X As Integer
    Y As Integer
    npcIndex As Integer

End Type

Private Type tDatosObjs

    X As Integer
    Y As Integer
    objindex As Integer
    ObjAmmount As Integer

End Type

Private Type tDatosTE

    X As Integer
    Y As Integer
    DestM As Integer
    DestX As Integer
    DestY As Integer

End Type

Private Type tMapSize

    XMax As Integer
    XMin As Integer
    YMax As Integer
    YMin As Integer

End Type

Private Type tMapDat

    map_name As String
    InviCata_mode As Byte
    restrict_mode As String
    music_numberHi As Long
    music_numberLow As Long
    Seguro As Byte
    zone As String
    terrain As String
    ambient As String
    base_light As Long
    letter_grh As Long
    level As Long
    extra2 As Long
    salida As String
    lluvia As Byte
    nieve As Byte
    niebla As Byte

End Type

Public LoadingMap As Boolean

Private MapSize   As tMapSize

Public MapDat     As tMapDat

Private Const MAP_FILE_EXTENSION As String = ".csm"
' En el editor siempre se cargan todos los datos del mapa (el cliente usa Client_Mode = True)
Private Const Client_Mode As Boolean = False

Private Function ReadCsmHeader(ByVal fh As Integer, ByRef header As tMapHeader) As Boolean

        On Error GoTo ReadCsmHeader_Err

        Dim signatureOrBlocked As Long
        Dim Capa               As Long

100     Get #fh, , signatureOrBlocked

102     If signatureOrBlocked = CSM_FIVE_LAYER_SIGNATURE Then
104         Get #fh, , header
        Else
106         header.NumeroBloqueados = signatureOrBlocked
108         header.NumeroLayers(3) = 0

110         For Capa = 1 To LEGACY_MAP_LAYER_COUNT
112             If Capa <= 2 Then
114                 Get #fh, , header.NumeroLayers(Capa)
                Else
116                 Get #fh, , header.NumeroLayers(Capa + 1)
                End If
118         Next Capa

120         Get #fh, , header.NumeroTriggers
122         Get #fh, , header.NumeroLuces
124         Get #fh, , header.NumeroParticulas
126         Get #fh, , header.NumeroNPCs
128         Get #fh, , header.NumeroOBJs
130         Get #fh, , header.NumeroTE
        End If

132     If header.NumeroBloqueados < 0 Or header.NumeroBloqueados > CSM_MAX_TILE_ENTRIES Then Exit Function

134     For Capa = 1 To MAP_LAYER_COUNT
136         If header.NumeroLayers(Capa) < 0 Or header.NumeroLayers(Capa) > CSM_MAX_TILE_ENTRIES Then Exit Function
138     Next Capa

140     ReadCsmHeader = True
        Exit Function

ReadCsmHeader_Err:
142     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.ReadCsmHeader", Erl)
144     ReadCsmHeader = False

End Function

Private Function OpenCsmMap(ByVal MapRoute As String, ByRef header As tMapHeader) As Integer

        On Error GoTo OpenCsmMap_Err

        Dim fh As Integer

100     fh = FreeFile
102     Open MapRoute For Binary As fh

104     If Not ReadCsmHeader(fh, header) Then
106         Close fh
108         Call MsgBox("Formato de mapa no soportado o archivo dañado: " & MapRoute, vbCritical)
            Exit Function
        End If

110     Get #fh, , MapSize
112     Get #fh, , MapDat
114     ReDim MapData(XMinMapSize To XMaxMapSize, YMinMapSize To YMaxMapSize)

116     OpenCsmMap = fh
        Exit Function

OpenCsmMap_Err:
118     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.OpenCsmMap", Erl)
120     If fh <> 0 Then Close fh
122     OpenCsmMap = 0

End Function

Private Sub LoadGrhLayers(ByVal fh As Integer, ByRef header As tMapHeader, ByVal inicializarGrh As Boolean)

        On Error GoTo LoadGrhLayers_Err

        Dim capaGrh() As tDatosGrh
        Dim Capa      As Long
        Dim i         As Long

100     For Capa = 1 To MAP_LAYER_COUNT
102         If header.NumeroLayers(Capa) > 0 Then
104             ReDim capaGrh(1 To header.NumeroLayers(Capa))
106             Get #fh, , capaGrh

108             For i = 1 To header.NumeroLayers(Capa)
110                 MapData(capaGrh(i).X, capaGrh(i).Y).Graphic(Capa).grhindex = capaGrh(i).grhindex
112                 If inicializarGrh Then
114                     Call InitGrh(MapData(capaGrh(i).X, capaGrh(i).Y).Graphic(Capa), capaGrh(i).grhindex)
                    End If
116             Next i
            End If
118     Next Capa

        Exit Sub

LoadGrhLayers_Err:
120     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.LoadGrhLayers", Erl)
122     Resume Next

End Sub

Public Function Load_Map_Data_CSM(ByVal MapRoute As String, Optional ByVal Client_Mode As Boolean = False) As Boolean

        On Error GoTo Load_Map_Data_CSM_Err

100     ColorAmb = 0 'Luz Base por defecto
102     engine.Map_Base_Light_Set ColorAmb
104     engine.Light_Remove_All
106     Call RemoveAllFloorLights
108     engine.Particle_Group_Remove_All

        Dim ERRORDESC    As String
        Dim fh           As Integer
        Dim MH           As tMapHeader
        Dim Blqs()       As tDatosBloqueados
        Dim Triggers()   As tDatosTrigger
        Dim Luces()      As tDatosLuces
        Dim Particulas() As tDatosParticulas
        Dim Objetos()    As tDatosObjs
        Dim NPCs()       As tDatosNPC
        Dim TEs()        As tDatosTE
        Dim Body         As Integer
        Dim Head         As Integer
        Dim Heading      As Byte
        Dim i            As Long

        fh = OpenCsmMap(MapRoute, MH)
        If fh = 0 Then Exit Function

126     With MH

            'Cargamos Bloqueos
128         If .NumeroBloqueados > 0 Then
130             ERRORDESC = "Error al cargar bloqueos"
132             ReDim Blqs(1 To .NumeroBloqueados)
134             Get #fh, , Blqs

136             For i = 1 To .NumeroBloqueados
138                 MapData(Blqs(i).X, Blqs(i).Y).Blocked = Blqs(i).lados
140             Next i
            End If

            'Cargamos las capas de graficos (1 a MAP_LAYER_COUNT)
            ERRORDESC = "Error al cargar capas"
            Call LoadGrhLayers(fh, MH, True)

206         If .NumeroTriggers > 0 Then
208             ERRORDESC = "Error al cargar Triggers"
210             ReDim Triggers(1 To .NumeroTriggers)
212             Get #fh, , Triggers

214             For i = 1 To .NumeroTriggers
216                 MapData(Triggers(i).X, Triggers(i).Y).Trigger = Triggers(i).Trigger
218             Next i

            End If

220         If .NumeroParticulas > 0 Then
222             ERRORDESC = "Error al cargar Particulas"
224             ReDim Particulas(1 To .NumeroParticulas)
226             Get #fh, , Particulas

228             For i = 1 To .NumeroParticulas
230                 MapData(Particulas(i).X, Particulas(i).Y).particle_Index = Particulas(i).particula
232                 General_Particle_Create MapData(Particulas(i).X, Particulas(i).Y).particle_Index, Particulas(i).X, Particulas(i).Y
234             Next i
            End If

236         If .NumeroLuces > 0 Then
238             ERRORDESC = "Error al cargar Luces"
240             ReDim Luces(1 To .NumeroLuces)
242             Get #fh, , Luces

244             For i = 1 To .NumeroLuces
246                 MapData(Luces(i).X, Luces(i).Y).luz.color = Luces(i).color
248                 MapData(Luces(i).X, Luces(i).Y).luz.Rango = Luces(i).Rango

250                 If MapData(Luces(i).X, Luces(i).Y).luz.Rango <> 0 Then
252                     Call AddFloorLight(Luces(i).X, Luces(i).y, MapData(Luces(i).X, Luces(i).y).luz.color, MapData(Luces(i).X, Luces(i).y).luz.Rango)
                    End If

264             Next i

            End If

266         If Not Client_Mode Then
268             If .NumeroOBJs > 0 Then
270                 ERRORDESC = "Error al cargar Objetos"
272                 ReDim Objetos(1 To .NumeroOBJs)
274                 Get #fh, , Objetos

276                 For i = 1 To .NumeroOBJs
278                     MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.objindex = Objetos(i).objindex
280                     MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.Amount = Objetos(i).ObjAmmount

282                     If MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.objindex > 0 Then
284                         InitGrh MapData(Objetos(i).X, Objetos(i).Y).ObjGrh, ObjData(MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.objindex).grhindex
                        End If
286                 Next i
                End If

288             If .NumeroNPCs > 0 Then
290                 ERRORDESC = "Error al cargar NPCS"
292                 ReDim NPCs(1 To .NumeroNPCs)
294                 Get #fh, , NPCs

296                 For i = 1 To .NumeroNPCs
298                     MapData(NPCs(i).X, NPCs(i).Y).npcIndex = NPCs(i).npcIndex
300                     Body = ObtenerBodyNpcVisual(MapData(NPCs(i).X, NPCs(i).Y).npcIndex)
302                     Head = NpcData(MapData(NPCs(i).X, NPCs(i).Y).npcIndex).Head
304                     Heading = NpcData(MapData(NPCs(i).X, NPCs(i).Y).npcIndex).Heading
306                     Call MakeChar(NextOpenChar(), Body, Head, Heading, NPCs(i).X, NPCs(i).Y)
308                 Next i
                End If

310             If .NumeroTE > 0 Then
312                 ERRORDESC = "Error al cargar TilesExit"
314                 ReDim TEs(1 To .NumeroTE)
316                 Get #fh, , TEs

318                 For i = 1 To .NumeroTE
320                     MapData(TEs(i).X, TEs(i).Y).TileExit.Map = TEs(i).DestM
322                     MapData(TEs(i).X, TEs(i).Y).TileExit.X = TEs(i).DestX
324                     MapData(TEs(i).X, TEs(i).Y).TileExit.Y = TEs(i).DestY
326                 Next i

                End If

            End If

        End With

328     Close fh
330     ERRORDESC = "Error al cargar variables"
332     Call CargarVariables
334     FrmMain.TxtMidi.Text = MapDat.music_numberLow
336     Load_Map_Data_CSM = True
338     Call Pestania(MapRoute)
340     Call DibujarMiniMapa
342     Call RebuildFloorLights
344     bRefreshRadar = True ' Radar
346     MapInfo.Changed = 0
348     modEdicion.Deshacer_Clear
350     FrmMain.MousePointer = 0
352     MapaCargado = True
353     Call TakeMapSnapshot(mapRoute)
        Exit Function

Load_Map_Data_CSM_Err:
358     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.Load_Map_Data_CSM", Erl)
360     Resume Next

End Function

Public Function LoadHouseTemplateArea(ByVal mapRoute As String, ByVal areaX1 As Integer, ByVal areaY1 As Integer, ByVal areaX2 As Integer, ByVal areaY2 As Integer) As Boolean

        On Error GoTo LoadHouseTemplateArea_Err

        Dim fh           As Integer
        Dim header       As tMapHeader
        Dim mapSizeData  As tMapSize
        Dim mapDatData   As tMapDat
        Dim blocks()     As tDatosBloqueados
        Dim layerGrh()   As tDatosGrh
        Dim triggers()   As tDatosTrigger
        Dim particles()  As tDatosParticulas
        Dim lights()     As tDatosLuces
        Dim objects()    As tDatosObjs
        Dim layerIndex   As Long
        Dim itemIndex    As Long
        Dim areaWidth    As Integer
        Dim areaHeight   As Integer

100     If LenB(Dir$(mapRoute)) = 0 Then Exit Function
102     If areaX1 < XMinMapSize Or areaY1 < YMinMapSize Or areaX2 > XMaxMapSize Or areaY2 > YMaxMapSize Then Exit Function
104     If areaX2 < areaX1 Or areaY2 < areaY1 Then Exit Function

106     areaWidth = areaX2 - areaX1 + 1
108     areaHeight = areaY2 - areaY1 + 1

110     fh = FreeFile
112     Open mapRoute For Binary As fh

114     If Not ReadCsmHeader(fh, header) Then
116         Close fh
            Exit Function
        End If

        ' Se leen en variables locales para no pisar MapSize/MapDat del mapa abierto
118     Get #fh, , mapSizeData
120     Get #fh, , mapDatData

122     SeleccionAncho = areaWidth
124     SeleccionAlto = areaHeight
126     ReDim SeleccionMap(areaWidth, areaHeight) As MapBlock

128     If header.NumeroBloqueados > 0 Then
130         ReDim blocks(1 To header.NumeroBloqueados)
132         Get #fh, , blocks
134         For itemIndex = 1 To header.NumeroBloqueados
136             If IsInsideArea(blocks(itemIndex).X, blocks(itemIndex).y, areaX1, areaY1, areaX2, areaY2) Then
138                 SeleccionMap(blocks(itemIndex).X - areaX1, blocks(itemIndex).y - areaY1).blocked = blocks(itemIndex).lados
                End If
140         Next itemIndex
        End If

142     For layerIndex = 1 To MAP_LAYER_COUNT
144         If header.NumeroLayers(layerIndex) > 0 Then
146             ReDim layerGrh(1 To header.NumeroLayers(layerIndex))
148             Get #fh, , layerGrh
150             For itemIndex = 1 To header.NumeroLayers(layerIndex)
152                 If IsInsideArea(layerGrh(itemIndex).X, layerGrh(itemIndex).y, areaX1, areaY1, areaX2, areaY2) Then
154                     Call EnsureGrhLoaded(layerGrh(itemIndex).grhIndex)
156                     Call InitGrh(SeleccionMap(layerGrh(itemIndex).X - areaX1, layerGrh(itemIndex).y - areaY1).Graphic(layerIndex), layerGrh(itemIndex).grhIndex)
                    End If
158             Next itemIndex
            End If
160     Next layerIndex

162     If header.NumeroTriggers > 0 Then
164         ReDim triggers(1 To header.NumeroTriggers)
166         Get #fh, , triggers
168         For itemIndex = 1 To header.NumeroTriggers
170             If IsInsideArea(triggers(itemIndex).X, triggers(itemIndex).y, areaX1, areaY1, areaX2, areaY2) Then
172                 SeleccionMap(triggers(itemIndex).X - areaX1, triggers(itemIndex).y - areaY1).trigger = triggers(itemIndex).trigger
                End If
174         Next itemIndex
        End If

        ' Particulas y luces se leen solo para avanzar en el archivo (el modo pegado no las copia)
176     If header.NumeroParticulas > 0 Then
178         ReDim particles(1 To header.NumeroParticulas)
180         Get #fh, , particles
        End If

182     If header.NumeroLuces > 0 Then
184         ReDim lights(1 To header.NumeroLuces)
186         Get #fh, , lights
        End If

188     If header.NumeroOBJs > 0 Then
190         ReDim objects(1 To header.NumeroOBJs)
192         Get #fh, , objects
194         For itemIndex = 1 To header.NumeroOBJs
196             If IsInsideArea(objects(itemIndex).X, objects(itemIndex).y, areaX1, areaY1, areaX2, areaY2) Then
198                 If objects(itemIndex).objIndex > 0 Then
200                     With SeleccionMap(objects(itemIndex).X - areaX1, objects(itemIndex).y - areaY1)
202                         .objInfo.objIndex = objects(itemIndex).objIndex
204                         .objInfo.amount = objects(itemIndex).ObjAmmount
206                         Call EnsureGrhLoaded(ObjData(objects(itemIndex).objIndex).grhIndex)
208                         Call InitGrh(.objGrh, ObjData(objects(itemIndex).objIndex).grhIndex)
                        End With
                    End If
                End If
210         Next itemIndex
        End If

212     Close fh
214     LoadHouseTemplateArea = True
        Exit Function

LoadHouseTemplateArea_Err:
216     If fh <> 0 Then Close fh
218     LoadHouseTemplateArea = False
220     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.LoadHouseTemplateArea", Erl)

End Function

Private Function IsInsideArea(ByVal tileX As Integer, ByVal tileY As Integer, ByVal areaX1 As Integer, ByVal areaY1 As Integer, ByVal areaX2 As Integer, ByVal areaY2 As Integer) As Boolean

100     IsInsideArea = (tileX >= areaX1 And tileX <= areaX2 And tileY >= areaY1 And tileY <= areaY2)

End Function

Private Sub EnsureGrhLoaded(ByVal grhIndex As Long)

        On Error GoTo EnsureGrhLoaded_Err

100     If grhIndex < LBound(GrhData) Or grhIndex > UBound(GrhData) Then Exit Sub
102     If GrhData(grhIndex).NumFrames = 0 And GrhData(grhIndex).fileNum > 0 Then Call FrmMain.LoadGrhData(grhIndex)

        Exit Sub
EnsureGrhLoaded_Err:
104     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.EnsureGrhLoaded", Erl)

End Sub

Public Function Load_Map_Data_CSM_Fast(ByVal MapRoute As String, Optional ByVal Client_Mode As Boolean = False) As Boolean

        On Error GoTo Load_Map_Data_CSM_Fast_Err

100     ColorAmb = 0 'Luz Base por defecto
102     engine.Map_Base_Light_Set ColorAmb

        Dim ERRORDESC    As String
        Dim fh           As Integer
        Dim MH           As tMapHeader
        Dim Blqs()       As tDatosBloqueados
        Dim Triggers()   As tDatosTrigger
        Dim Luces()      As tDatosLuces
        Dim Particulas() As tDatosParticulas
        Dim Objetos()    As tDatosObjs
        Dim NPCs()       As tDatosNPC
        Dim TEs()        As tDatosTE
        Dim Body         As Integer
        Dim Head         As Integer
        Dim Heading      As Byte
        Dim i            As Long

        fh = OpenCsmMap(MapRoute, MH)
        If fh = 0 Then Exit Function

120     With MH

            'Cargamos Bloqueos
122         If .NumeroBloqueados > 0 Then
124             ERRORDESC = "Error al cargar bloqueos"
126             ReDim Blqs(1 To .NumeroBloqueados)
128             Get #fh, , Blqs

130             For i = 1 To .NumeroBloqueados
132                 MapData(Blqs(i).X, Blqs(i).Y).Blocked = Blqs(i).lados
134             Next i
            End If

            'Cargamos las capas de graficos sin inicializar animaciones (modo rapido)
            ERRORDESC = "Error al cargar capas"
            Call LoadGrhLayers(fh, MH, False)

192         If .NumeroTriggers > 0 Then
194             ERRORDESC = "Error al cargar Triggers"
196             ReDim Triggers(1 To .NumeroTriggers)
198             Get #fh, , Triggers

200             For i = 1 To .NumeroTriggers
202                 MapData(Triggers(i).X, Triggers(i).Y).Trigger = Triggers(i).Trigger
204             Next i

            End If

206         If .NumeroParticulas > 0 Then
208             ERRORDESC = "Error al cargar Particulas"
210             ReDim Particulas(1 To .NumeroParticulas)
212             Get #fh, , Particulas

214             For i = 1 To .NumeroParticulas
216                 MapData(Particulas(i).X, Particulas(i).Y).particle_Index = Particulas(i).particula
218             Next i
            End If

220         If .NumeroLuces > 0 Then
222             ERRORDESC = "Error al cargar Luces"
224             ReDim Luces(1 To .NumeroLuces)
226             Get #fh, , Luces

228             For i = 1 To .NumeroLuces
230                 MapData(Luces(i).X, Luces(i).Y).luz.color = Luces(i).color
232                 MapData(Luces(i).X, Luces(i).Y).luz.Rango = Luces(i).Rango
244             Next i
            End If

246         If Not Client_Mode Then
248             If .NumeroOBJs > 0 Then
250                 ERRORDESC = "Error al cargar Objetos"
252                 ReDim Objetos(1 To .NumeroOBJs)
254                 Get #fh, , Objetos

256                 For i = 1 To .NumeroOBJs
258                     MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.objindex = Objetos(i).objindex
260                     MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.Amount = Objetos(i).ObjAmmount
264                 Next i
                End If

266             If .NumeroNPCs > 0 Then
268                 ERRORDESC = "Error al cargar NPCS"
270                 ReDim NPCs(1 To .NumeroNPCs)
272                 Get #fh, , NPCs

274                 For i = 1 To .NumeroNPCs
276                     MapData(NPCs(i).X, NPCs(i).Y).npcIndex = NPCs(i).npcIndex
278                     Body = ObtenerBodyNpcVisual(MapData(NPCs(i).X, NPCs(i).Y).npcIndex)
280                     Head = NpcData(MapData(NPCs(i).X, NPCs(i).Y).npcIndex).Head
282                     Heading = NpcData(MapData(NPCs(i).X, NPCs(i).Y).npcIndex).Heading
284                 Next i
                End If

286             If .NumeroTE > 0 Then
288                 ERRORDESC = "Error al cargar TilesExit"
290                 ReDim TEs(1 To .NumeroTE)
292                 Get #fh, , TEs

294                 For i = 1 To .NumeroTE
296                     MapData(TEs(i).X, TEs(i).Y).TileExit.Map = TEs(i).DestM
298                     MapData(TEs(i).X, TEs(i).Y).TileExit.X = TEs(i).DestX
300                     MapData(TEs(i).X, TEs(i).Y).TileExit.Y = TEs(i).DestY
302                 Next i

                End If

            End If

        End With

304     Close fh
306     ERRORDESC = "Error al cargar variables"
308     Call CargarVariables
310     FrmMain.TxtMidi.Text = MapDat.music_numberLow
312     Load_Map_Data_CSM_Fast = True
314     Call DibujarMiniMapa
316     engine.Light_Render_All
318     bRefreshRadar = True ' Radar
320     MapInfo.Changed = 0
322     FrmMain.MousePointer = 0
324     MapaCargado = True
        Exit Function

Load_Map_Data_CSM_Fast_Err:
330     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.Load_Map_Data_CSM_Fast", Erl)
332     Resume Next

End Function

Public Function Save_Map_Data(ByVal MapRoute As String) As Boolean

        On Error GoTo ErrorHandler

        Dim cur$
        Dim fh           As Integer
        Dim MH           As tMapHeader
        Dim Blqs()       As tDatosBloqueados
        Dim Capas(1 To MAP_LAYER_COUNT) As tCapaGrh
        Dim Capa         As Long
        Dim Triggers()   As tDatosTrigger
        Dim Luces()      As tDatosLuces
        Dim Particulas() As tDatosParticulas
        Dim Objetos()    As tDatosObjs
        Dim NPCs()       As tDatosNPC
        Dim TEs()        As tDatosTE
        Dim firma        As Long
        Dim i            As Integer
        Dim j            As Integer

        ' Sacar la extension solo si esta al final (la ruta puede tener ".." o puntos en carpetas)
100     If LCase$(Right$(MapRoute, Len(MAP_FILE_EXTENSION))) = MAP_FILE_EXTENSION Then
102         MapRoute = Left$(MapRoute, Len(MapRoute) - Len(MAP_FILE_EXTENSION))
        End If
104     MapRoute = MapRoute & MAP_FILE_EXTENSION
106     Call establecerVariables

108     For j = 1 To 100
110         For i = 1 To 100

112             With MapData(i, j)

114                 If .Blocked > 0 Then
116                     MH.NumeroBloqueados = MH.NumeroBloqueados + 1
118                     ReDim Preserve Blqs(1 To MH.NumeroBloqueados)
120                     Blqs(MH.NumeroBloqueados).X = i
122                     Blqs(MH.NumeroBloqueados).Y = j
124                     Blqs(MH.NumeroBloqueados).lados = .Blocked
                    End If

126                 For Capa = 1 To MAP_LAYER_COUNT
128                     If .Graphic(Capa).grhindex > 0 Then
130                         MH.NumeroLayers(Capa) = MH.NumeroLayers(Capa) + 1
132                         ReDim Preserve Capas(Capa).Datos(1 To MH.NumeroLayers(Capa))
134                         Capas(Capa).Datos(MH.NumeroLayers(Capa)).X = i
136                         Capas(Capa).Datos(MH.NumeroLayers(Capa)).Y = j
138                         Capas(Capa).Datos(MH.NumeroLayers(Capa)).grhindex = .Graphic(Capa).grhindex
                        End If
140                 Next Capa

174                 If .Trigger > 0 Then
176                     MH.NumeroTriggers = MH.NumeroTriggers + 1
178                     ReDim Preserve Triggers(1 To MH.NumeroTriggers)
180                     Triggers(MH.NumeroTriggers).X = i
182                     Triggers(MH.NumeroTriggers).Y = j
184                     Triggers(MH.NumeroTriggers).Trigger = .Trigger

                    End If

186                 If .particle_Index > 0 Then
188                     MH.NumeroParticulas = MH.NumeroParticulas + 1
190                     ReDim Preserve Particulas(1 To MH.NumeroParticulas)
192                     Particulas(MH.NumeroParticulas).X = i
194                     Particulas(MH.NumeroParticulas).Y = j
196                     Particulas(MH.NumeroParticulas).particula = .particle_Index
                    End If

198                 If .luz.Rango > 0 Then
200                     MH.NumeroLuces = MH.NumeroLuces + 1
202                     ReDim Preserve Luces(1 To MH.NumeroLuces)
204                     Luces(MH.NumeroLuces).X = i
206                     Luces(MH.NumeroLuces).Y = j
208                     Luces(MH.NumeroLuces).color = .luz.color
210                     Luces(MH.NumeroLuces).Rango = .luz.Rango

                    End If

212                 If .OBJInfo.objindex > 0 Then
214                     MH.NumeroOBJs = MH.NumeroOBJs + 1
216                     ReDim Preserve Objetos(1 To MH.NumeroOBJs)
218                     Objetos(MH.NumeroOBJs).objindex = .OBJInfo.objindex
220                     Objetos(MH.NumeroOBJs).ObjAmmount = .OBJInfo.Amount
222                     Objetos(MH.NumeroOBJs).X = i
224                     Objetos(MH.NumeroOBJs).Y = j

                    End If

226                 If .npcIndex > 0 Then
228                     MH.NumeroNPCs = MH.NumeroNPCs + 1
230                     ReDim Preserve NPCs(1 To MH.NumeroNPCs)
232                     NPCs(MH.NumeroNPCs).npcIndex = .npcIndex
234                     NPCs(MH.NumeroNPCs).X = i
236                     NPCs(MH.NumeroNPCs).Y = j

                    End If

238                 If .TileExit.Map <> 0 Then
240                     MH.NumeroTE = MH.NumeroTE + 1
242                     ReDim Preserve TEs(1 To MH.NumeroTE)
244                     TEs(MH.NumeroTE).DestM = .TileExit.Map
246                     TEs(MH.NumeroTE).DestX = .TileExit.X
248                     TEs(MH.NumeroTE).DestY = .TileExit.Y
250                     TEs(MH.NumeroTE).X = i
252                     TEs(MH.NumeroTE).Y = j

                    End If

                End With

254         Next i
256     Next j

        'Si el archivo ya existe y era mas largo, Put no lo trunca: lo borramos antes.
257     If FileExist(MapRoute, vbNormal) Then Call Kill(MapRoute)

258     fh = FreeFile
260     Open MapRoute For Binary As fh

        'Formato nuevo: firma W5L2 + encabezado de 5 capas
        firma = CSM_FIVE_LAYER_SIGNATURE
261     Put #fh, , firma
262     Put #fh, , MH
264     Put #fh, , MapSize
266     Put #fh, , MapDat

268     With MH
270         If .NumeroBloqueados > 0 Then Put #fh, , Blqs

272         For Capa = 1 To MAP_LAYER_COUNT
274             If .NumeroLayers(Capa) > 0 Then Put #fh, , Capas(Capa).Datos
276         Next Capa

280         If .NumeroTriggers > 0 Then Put #fh, , Triggers
282         If .NumeroParticulas > 0 Then Put #fh, , Particulas
284         If .NumeroLuces > 0 Then Put #fh, , Luces
286         If .NumeroOBJs > 0 Then Put #fh, , Objetos
288         If .NumeroNPCs > 0 Then Put #fh, , NPCs
290         If .NumeroTE > 0 Then Put #fh, , TEs
        End With

292     Close fh

294     If FileExist(App.Path & "\..\Recursos\init\NameMapa.dat", vbNormal) Then
            Dim arch As String
296         arch = App.Path & "\..\Recursos\init\" & "NameMapa.dat"
298         Call WriteVar(arch, "NameMapa", FrmMain.MapPest(4).Caption, MapDat.map_name)
        End If

300     Save_Map_Data = True
        Exit Function

ErrorHandler:
302     If fh <> 0 Then Close fh

End Function

Sub establecerVariables()

        On Error GoTo establecerVariables_Err

100     MapDat.ambient = Ambiente
102     MapDat.lluvia = MapDat.lluvia
104     MapDat.nieve = Nieba
106     MapDat.niebla = nieblaV
108     MapDat.map_name = MapDat.map_name
110     MapDat.InviCata_mode = MapDat.InviCata_mode
112     MapDat.restrict_mode = MapDat.restrict_mode
114     MapDat.music_numberLow = MidiMusic
116     MapDat.music_numberHi = Mp3Music
118     MapDat.zone = MapDat.zone
120     MapDat.terrain = MapDat.terrain
122     MapDat.base_light = ColorAmb
        Exit Sub
establecerVariables_Err:
124     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.establecerVariables", Erl)

126     Resume Next

End Sub

Sub CargarVariables()

        On Error GoTo CargarVariables_Err

100     Ambiente = MapDat.ambient
102     Llueve = MapDat.lluvia
104     Nieba = MapDat.nieve
106     nieblaV = MapDat.niebla
108     MapInfo.Name = MapDat.map_name
110     MapInfo.invicata = MapDat.InviCata_mode
112     MapInfo.Restringir = MapDat.restrict_mode
114     MidiMusic = MapDat.music_numberLow
116     Mp3Music = MapDat.music_numberHi
118     MapInfo.Zona = MapDat.zone
120     MapInfo.Terreno = MapDat.terrain
122     ColorAmb = MapDat.base_light
124     Call CompletarForms
        Exit Sub
CargarVariables_Err:
126     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.CargarVariables", Erl)

128     Resume Next

End Sub

Sub CompletarForms()

        On Error Resume Next

100     LoadingMap = True
102     FrmMain.TxtMidi = MidiMusic
104     FrmMain.TxtMp3 = Mp3Music
106     FrmMain.TxtWav = Ambiente
108     FrmMain.ColorLuz = ColorAmb
110     FrmMain.check1.Value = IIf((MapDat.lluvia = 1), 1, 0)
112     FrmMain.Check2.Value = IIf((Nieba = 1), 1, 0)
114     FrmMain.niebla = IIf((nieblaV = 1), 1, 0)
116     FrmMain.LuzMapa = ColorAmb
118     FrmMain.txtnamemapa = MapDat.map_name

        'FrmMain.txtMapRestringir = MapDat.restrict_mode
        ' Si es un string, es porque usa el sistema viejo.
        ' Lo pasamos al nuevo.
120     If Not IsNumeric(MapDat.restrict_mode) Then

            ' El único que se usaba era "NEWBIE"
122         If UCase$(MapDat.restrict_mode) = "NEWBIE" Then
124             MapDat.restrict_mode = "1"
            Else
126             MapDat.restrict_mode = "0"

            End If

        End If

        ' Usamos los flags
        Dim FLAGS As Integer

128     FLAGS = Val(MapDat.restrict_mode)

        Dim i As Integer

130     For i = FrmMain.MapFlags.LBound To FrmMain.MapFlags.UBound

132         If (FLAGS And 2 ^ i) <> 0 Then
134             FrmMain.MapFlags(i).Value = vbChecked
            Else
136             FrmMain.MapFlags(i).Value = vbUnchecked

            End If

        Next
138     FrmMain.txtMapTerreno = MapDat.terrain
140     FrmMain.txtMapZona = MapDat.zone
        'If MapDat.seguro = 1 Then
        ' MsgBox "Mapa seguro"
        ' End If
142     FrmMain.Seguro.Value = MapDat.Seguro
144     FrmMain.invicata.Value = MapDat.InviCata_mode

        ' Dim Rojo As Byte, Verde As Byte, Azul As Byte &HFFFFFF
        'Call Obtener_RGB(ColorAmb, Rojo, Verde, Azul)
        'Colocamos el color de fondo pasandole a la función de vb RGB los valores
146     If Val(ColorAmb) <> 0 Then

            Dim BackC As Long

            Dim r, g, b As Byte

148         r = (ColorAmb And 16711680) / 65536
150         g = (ColorAmb And 65280) / 256
152         b = ColorAmb And 255
154         BackC = RGB(r, g, b)
156         FrmMain.Picture3.BackColor = BackC
158         FrmMain.LuzMapa.Text = Hex(ColorAmb)
160         engine.Map_Base_Light_Set ColorAmb
162         FrmMain.Check3.Value = 0
        Else
            'ColorAmb = &HFFFFFF
164         FrmMain.LuzMapa = ColorAmb
166         FrmMain.Picture3.BackColor = ColorAmb
168         engine.Map_Base_Light_Set ColorAmb
170         FrmMain.Check3.Value = 1

        End If

        Call FrmMain.ResetNightView
        Call FrmMain.SyncLightOptions

172     FrmMain.lvlMin.Text = MapDat.level And &HFF
174     FrmMain.lvlMax.Text = (MapDat.level And &HFF00) / &H100

176     If LenB(MapDat.salida) <> 0 Then

            Dim Fields() As String

178         Fields = Split(MapDat.salida, "-")
180         FrmMain.OutMap.Text = Val(Fields(0))
182         FrmMain.OutX.Text = Val(Fields(1))
184         FrmMain.OutY.Text = Val(Fields(2))
        Else
186         FrmMain.OutMap.Text = "0"
188         FrmMain.OutX.Text = "0"
190         FrmMain.OutY.Text = "0"

        End If

192     LoadingMap = False

End Sub

Public Function Load_Map_Data_CSM_Fast_ConBloqueosViejos(ByVal MapRoute As String) As Boolean

        On Error GoTo Load_Map_Data_CSM_Fast_ConBloqueosViejos_Err

        Dim ERRORDESC    As String
        Dim fh           As Integer
        Dim MH           As tMapHeader
        Dim Blqs()       As tDatosBloqueadosOld
        Dim Triggers()   As tDatosTrigger
        Dim Luces()      As tDatosLuces
        Dim Particulas() As tDatosParticulas
        Dim Objetos()    As tDatosObjs
        Dim NPCs()       As tDatosNPC
        Dim TEs()        As tDatosTE
        Dim Body         As Integer
        Dim Head         As Integer
        Dim Heading      As Byte
        Dim i            As Long

        fh = OpenCsmMap(MapRoute, MH)
        If fh = 0 Then Exit Function

116     With MH

            'Cargamos Bloqueos (formato viejo: sin lados, se bloquean los 4)
118         If .NumeroBloqueados > 0 Then
120             ERRORDESC = "Error al cargar bloqueos"
122             ReDim Blqs(1 To .NumeroBloqueados)
124             Get #fh, , Blqs

126             For i = 1 To .NumeroBloqueados
128                 MapData(Blqs(i).X, Blqs(i).Y).Blocked = &HF
130             Next i
            End If

            'Cargamos las capas de graficos sin inicializar animaciones
            ERRORDESC = "Error al cargar capas"
            Call LoadGrhLayers(fh, MH, False)

188         If .NumeroTriggers > 0 Then
190             ERRORDESC = "Error al cargar Triggers"
192             ReDim Triggers(1 To .NumeroTriggers)
194             Get #fh, , Triggers

196             For i = 1 To .NumeroTriggers
198                 MapData(Triggers(i).X, Triggers(i).Y).Trigger = Triggers(i).Trigger
200             Next i

            End If

202         If .NumeroParticulas > 0 Then
204             ERRORDESC = "Error al cargar Particulas"
206             ReDim Particulas(1 To .NumeroParticulas)
208             Get #fh, , Particulas

210             For i = 1 To .NumeroParticulas
212                 MapData(Particulas(i).X, Particulas(i).Y).particle_Index = Particulas(i).particula
214             Next i
            End If

216         If .NumeroLuces > 0 Then
218             ERRORDESC = "Error al cargar Luces"
220             ReDim Luces(1 To .NumeroLuces)
222             Get #fh, , Luces

224             For i = 1 To .NumeroLuces
226                 MapData(Luces(i).X, Luces(i).Y).luz.color = Luces(i).color
228                 MapData(Luces(i).X, Luces(i).Y).luz.Rango = Luces(i).Rango
240             Next i
            End If

242         If Not Client_Mode Then
244         If .NumeroOBJs > 0 Then
246             ERRORDESC = "Error al cargar Objetos"
248             ReDim Objetos(1 To .NumeroOBJs)
250             Get #fh, , Objetos

252             For i = 1 To .NumeroOBJs
254                 MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.objindex = Objetos(i).objindex
256                 MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.Amount = Objetos(i).ObjAmmount
258             Next i
            End If

260         If .NumeroNPCs > 0 Then
262             ERRORDESC = "Error al cargar NPCS"
264             ReDim NPCs(1 To .NumeroNPCs)
266             Get #fh, , NPCs

268             For i = 1 To .NumeroNPCs
270                 MapData(NPCs(i).X, NPCs(i).Y).npcIndex = NPCs(i).npcIndex
272                 Body = ObtenerBodyNpcVisual(MapData(NPCs(i).X, NPCs(i).Y).npcIndex)
274                 Head = NpcData(MapData(NPCs(i).X, NPCs(i).Y).npcIndex).Head
276                 Heading = NpcData(MapData(NPCs(i).X, NPCs(i).Y).npcIndex).Heading
278                 Call MakeChar(NextOpenChar(), Body, Head, Heading, NPCs(i).X, NPCs(i).Y)
280             Next i
            End If

282         If .NumeroTE > 0 Then
284             ERRORDESC = "Error al cargar TilesExit"
286             ReDim TEs(1 To .NumeroTE)
288             Get #fh, , TEs

290             For i = 1 To .NumeroTE
292                 MapData(TEs(i).X, TEs(i).Y).TileExit.Map = TEs(i).DestM
294                 MapData(TEs(i).X, TEs(i).Y).TileExit.X = TEs(i).DestX
296                 MapData(TEs(i).X, TEs(i).Y).TileExit.Y = TEs(i).DestY
298             Next i
            End If
            End If
        End With

300     Close fh
302     ERRORDESC = "Error al cargar variables"
304     Call CargarVariables
306     Load_Map_Data_CSM_Fast_ConBloqueosViejos = True
308     bRefreshRadar = True ' Radar
310     MapInfo.Changed = 0
312     MapaCargado = True
        Exit Function

Load_Map_Data_CSM_Fast_ConBloqueosViejos_Err:
318     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.Load_Map_Data_CSM_Fast_ConBloqueosViejos", Erl)
320     Resume Next

End Function
