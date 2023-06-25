Attribute VB_Name = "ModCargaIAO"

Public FormatoIAO As Boolean

'***************************
'Sinuhe - Map format .CSM
'***************************

'The only current map

Private Type Position

    X As Integer
    y As Integer

End Type

'Item type
Private Type tItem

    objindex As Integer
    Amount As Integer

End Type

Private Type tWorldPos

    Map As Integer
    X As Integer
    y As Integer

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
    FileNum As Integer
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
    NumeroLayers(1 To 4) As Long
    NumeroTriggers As Long
    NumeroLuces As Long
    NumeroParticulas As Long
    NumeroNPCs As Long
    NumeroOBJs As Long
    NumeroTE As Long

End Type

Private Type tDatosBloqueadosOld

    X As Integer
    y As Integer

End Type

Private Type tDatosBloqueados

    X As Integer
    y As Integer
    lados As Byte

End Type

Private Type tDatosGrh

    X As Integer
    y As Integer
    grhindex As Long

End Type

Private Type tDatosTrigger

    X As Integer
    y As Integer
    Trigger As Integer

End Type

Private Type tDatosLuces

    X As Integer
    y As Integer
    color As Long
    Rango As Byte

End Type

Private Type tDatosParticulas

    X As Integer
    y As Integer
    Particula As Long

End Type

Private Type tDatosNPC

    X As Integer
    y As Integer
    NPCIndex As Integer

End Type

Private Type tDatosObjs

    X As Integer
    y As Integer
    objindex As Integer
    ObjAmmount As Integer

End Type

Private Type tDatosTE

    X As Integer
    y As Integer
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
    backup_mode As Byte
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

Public Function Load_Map_Data_CSM(ByVal MapRoute As String, _
                                  Optional ByVal Client_Mode As Boolean = False) As Boolean
    
        On Error GoTo Load_Map_Data_CSM_Err

        'On Error GoTo ErrorHandler
100     ColorAmb = 0 'Luz Base por defecto
102     engine.Map_Base_Light_Set ColorAmb

104     engine.Light_Remove_All
106     LightA.Delete_All_LigthRound
    
108     engine.Particle_Group_Remove_All
        ' Call Borrar_Mapa

        Dim ERRORDESC    As String

        Dim fh           As Integer

        Dim MH           As tMapHeader

        Dim Blqs()       As tDatosBloqueados

        Dim L1()         As tDatosGrh

        Dim L2()         As tDatosGrh

        Dim L3()         As tDatosGrh

        Dim L4()         As tDatosGrh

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

        Dim j            As Long

110     fh = FreeFile
112     Open MapRoute For Binary As fh

114     Get #fh, , MH
116     Get #fh, , MapSize
118     Get #fh, , MapDat

120     With MapSize
122         ReDim MapData(1 To 100, 1 To 100)

            Rem      ReDim L1(1 To 100, 1 To 100)
        End With
    
124     ERRORDESC = "Error al cargar el layer 1"
        Rem  Get #fh, , L1

126     With MH

            'Cargamos Bloqueos

128         If .NumeroBloqueados > 0 Then
130             ERRORDESC = "Error al cargar bloqueos"
132             ReDim Blqs(1 To .NumeroBloqueados)
            
134             Get #fh, , Blqs

136             For i = 1 To .NumeroBloqueados
138                 MapData(Blqs(i).X, Blqs(i).y).Blocked = Blqs(i).lados
140             Next i

            End If
        
            'Cargamos Layer 1
        
142         If .NumeroLayers(1) > 0 Then
144             ERRORDESC = "Error al cargar el layer 1"
146             ReDim L1(1 To .NumeroLayers(1))
148             Get #fh, , L1

150             For i = 1 To .NumeroLayers(1)
            
152                 MapData(L1(i).X, L1(i).y).Graphic(1).grhindex = L1(i).grhindex
            
154                 InitGrh MapData(L1(i).X, L1(i).y).Graphic(1), MapData(L1(i).X, L1(i).y).Graphic(1).grhindex
                    ' Call Map_Grh_Set(L2(i).x, L2(i).y, L2(i).GrhIndex, 2)
156             Next i

            End If
        
            'Cargamos Layer 2
        
158         If .NumeroLayers(2) > 0 Then
160             ERRORDESC = "Error al cargar el layer 2"
162             ReDim L2(1 To .NumeroLayers(2))
164             Get #fh, , L2

166             For i = 1 To .NumeroLayers(2)
            
168                 MapData(L2(i).X, L2(i).y).Graphic(2).grhindex = L2(i).grhindex
            
170                 InitGrh MapData(L2(i).X, L2(i).y).Graphic(2), MapData(L2(i).X, L2(i).y).Graphic(2).grhindex
                    ' Call Map_Grh_Set(L2(i).x, L2(i).y, L2(i).GrhIndex, 2)
172             Next i

            End If
                
174         If .NumeroLayers(3) > 0 Then
176             ERRORDESC = "Error al cargar el layer 3"
178             ReDim L3(1 To .NumeroLayers(3))
180             Get #fh, , L3

182             For i = 1 To .NumeroLayers(3)
            
184                 MapData(L3(i).X, L3(i).y).Graphic(3).grhindex = L3(i).grhindex
186                 InitGrh MapData(L3(i).X, L3(i).y).Graphic(3), MapData(L3(i).X, L3(i).y).Graphic(3).grhindex
188             Next i

            End If
        
190         If .NumeroLayers(4) > 0 Then
192             ERRORDESC = "Error al cargar el layer 4"
194             ReDim L4(1 To .NumeroLayers(4))
196             Get #fh, , L4

198             For i = 1 To .NumeroLayers(4)
200                 MapData(L4(i).X, L4(i).y).Graphic(4).grhindex = L4(i).grhindex
202                 InitGrh MapData(L4(i).X, L4(i).y).Graphic(4), MapData(L4(i).X, L4(i).y).Graphic(4).grhindex
         
204             Next i

            End If
        
206         If .NumeroTriggers > 0 Then
208             ERRORDESC = "Error al cargar Triggers"
210             ReDim Triggers(1 To .NumeroTriggers)
212             Get #fh, , Triggers

214             For i = 1 To .NumeroTriggers
216                 MapData(Triggers(i).X, Triggers(i).y).Trigger = Triggers(i).Trigger
218             Next i

            End If
        
220         If .NumeroParticulas > 0 Then
222             ERRORDESC = "Error al cargar Particulas"
224             ReDim Particulas(1 To .NumeroParticulas)
226             Get #fh, , Particulas

228             For i = 1 To .NumeroParticulas
            
230                 MapData(Particulas(i).X, Particulas(i).y).particle_Index = Particulas(i).Particula
            
232                 General_Particle_Create MapData(Particulas(i).X, Particulas(i).y).particle_Index, Particulas(i).X, Particulas(i).y
            
                    'MapData(Particulas(i).x, Particulas(i).y).particle_group_index = General_Particle_Create(Particulas(i).Particula, Particulas(i).x, Particulas(i).y)
234             Next i

            End If
        
236         If .NumeroLuces > 0 Then
238             ERRORDESC = "Error al cargar Luces"
240             ReDim Luces(1 To .NumeroLuces)
242             Get #fh, , Luces

244             For i = 1 To .NumeroLuces
246                 MapData(Luces(i).X, Luces(i).y).luz.color = Luces(i).color
248                 MapData(Luces(i).X, Luces(i).y).luz.Rango = Luces(i).Rango

250                 If MapData(Luces(i).X, Luces(i).y).luz.Rango <> 0 Then
252                     If MapData(Luces(i).X, Luces(i).y).luz.Rango < 100 Then
254                         engine.Light_Create Luces(i).X, Luces(i).y, MapData(Luces(i).X, Luces(i).y).luz.color, MapData(Luces(i).X, Luces(i).y).luz.Rango, Luces(i).X & Luces(i).y
                        Else

                            Dim r, g, b As Byte

256                         b = (MapData(Luces(i).X, Luces(i).y).luz.color And 16711680) / 65536
258                         g = (MapData(Luces(i).X, Luces(i).y).luz.color And 65280) / 256
260                         r = MapData(Luces(i).X, Luces(i).y).luz.color And 255
                    
262                         LightA.Create_Light_To_Map Luces(i).X, Luces(i).y, MapData(Luces(i).X, Luces(i).y).luz.Rango - 99, b, g, r

                        End If

                    End If
               
264             Next i

            End If
        
266         If Not Client_Mode Then
268             If .NumeroOBJs > 0 Then
270                 ERRORDESC = "Error al cargar Objetos"
272                 ReDim Objetos(1 To .NumeroOBJs)
274                 Get #fh, , Objetos

276                 For i = 1 To .NumeroOBJs
                        ' Map_Item_Add Objetos(i).x, Objetos(i).y, Objetos(i).ObjIndex, Objetos(i).ObjAmmount
                
278                     MapData(Objetos(i).X, Objetos(i).y).OBJInfo.objindex = Objetos(i).objindex
280                     MapData(Objetos(i).X, Objetos(i).y).OBJInfo.Amount = Objetos(i).ObjAmmount

                        ' Debug.Print ObjData(MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.objindex).name
282                     If MapData(Objetos(i).X, Objetos(i).y).OBJInfo.objindex > 0 Then
284                         InitGrh MapData(Objetos(i).X, Objetos(i).y).ObjGrh, ObjData(MapData(Objetos(i).X, Objetos(i).y).OBJInfo.objindex).grhindex

                        End If
                
286                 Next i

                End If
            
288             If .NumeroNPCs > 0 Then
290                 ERRORDESC = "Error al cargar NPCS"
292                 ReDim NPCs(1 To .NumeroNPCs)
294                 Get #fh, , NPCs

296                 For i = 1 To .NumeroNPCs
                
                        '  Debug.Print .NumeroNPCs
                        'If NPCs(i).NPCIndex > 500 Then
298                     MapData(NPCs(i).X, NPCs(i).y).NPCIndex = NPCs(i).NPCIndex
    
300                     Body = NpcData(MapData(NPCs(i).X, NPCs(i).y).NPCIndex).Body
302                     Head = NpcData(MapData(NPCs(i).X, NPCs(i).y).NPCIndex).Head
304                     Heading = NpcData(MapData(NPCs(i).X, NPCs(i).y).NPCIndex).Heading
306                     Call MakeChar(NextOpenChar(), Body, Head, Heading, NPCs(i).X, NPCs(i).y)
                
                        ' End If
                
                        'Map_NPC_Add NPCs(i).x, NPCs(i).y, NPCs(i).NpcIndex
308                 Next i

                End If
            
310             If .NumeroTE > 0 Then
312                 ERRORDESC = "Error al cargar TilesExit"
314                 ReDim TEs(1 To .NumeroTE)
316                 Get #fh, , TEs

318                 For i = 1 To .NumeroTE
                
320                     MapData(TEs(i).X, TEs(i).y).TileExit.Map = TEs(i).DestM
322                     MapData(TEs(i).X, TEs(i).y).TileExit.X = TEs(i).DestX
324                     MapData(TEs(i).X, TEs(i).y).TileExit.y = TEs(i).DestY
326                 Next i

                End If

            End If
        
        End With

328     Close fh

330     ERRORDESC = "Error al cargar variables"
332     Call CargarVariables

334     FrmMain.TxtMidi.Text = MapDat.music_numberLow

336     Load_Map_Data_CSM = True

338     Call Pestañas(MapRoute)
340     Call DibujarMiniMapa
342     engine.Light_Render_All
    
344     bRefreshRadar = True ' Radar
        'Set changed flag
346     MapInfo.Changed = 0
    
        ' Vacia el Deshacer
348     modEdicion.Deshacer_Clear
    
        'Change mouse icon
350     FrmMain.MousePointer = 0
352     MapaCargado = True

        Exit Function

ErrorHandler:
354     MsgBox "Error al cargar el mapa: " & ERRORDESC

356     If fh <> 0 Then Close fh
    
        Exit Function

Load_Map_Data_CSM_Err:
358     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.Load_Map_Data_CSM", Erl)

360     Resume Next
    
End Function

Public Function Load_Map_Data_CSM_Fast(ByVal MapRoute As String, _
                                       Optional ByVal Client_Mode As Boolean = False) As Boolean
    
        On Error GoTo Load_Map_Data_CSM_Err

        'On Error GoTo ErrorHandler
100     ColorAmb = 0 'Luz Base por defecto
102     engine.Map_Base_Light_Set ColorAmb

        'engine.Light_Remove_All
        'LightA.Delete_All_LigthRound
    
        'engine.Particle_Group_Remove_All
        ' Call Borrar_Mapa

        Dim ERRORDESC    As String

        Dim fh           As Integer

        Dim MH           As tMapHeader

        Dim Blqs()       As tDatosBloqueados

        Dim L1()         As tDatosGrh

        Dim L2()         As tDatosGrh

        Dim L3()         As tDatosGrh

        Dim L4()         As tDatosGrh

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

        Dim j            As Long

104     fh = FreeFile
106     Open MapRoute For Binary As fh

108     Get #fh, , MH
110     Get #fh, , MapSize
112     Get #fh, , MapDat

114     With MapSize
116         ReDim MapData(1 To 100, 1 To 100)

            Rem      ReDim L1(1 To 100, 1 To 100)
        End With
    
118     ERRORDESC = "Error al cargar el layer 1"
        Rem  Get #fh, , L1

120     With MH

            'Cargamos Bloqueos

122         If .NumeroBloqueados > 0 Then
124             ERRORDESC = "Error al cargar bloqueos"
126             ReDim Blqs(1 To .NumeroBloqueados)
            
128             Get #fh, , Blqs

130             For i = 1 To .NumeroBloqueados
132                 MapData(Blqs(i).X, Blqs(i).y).Blocked = Blqs(i).lados
134             Next i

            End If
        
            'Cargamos Layer 1
        
136         If .NumeroLayers(1) > 0 Then
138             ERRORDESC = "Error al cargar el layer 1"
140             ReDim L1(1 To .NumeroLayers(1))
142             Get #fh, , L1

144             For i = 1 To .NumeroLayers(1)
            
146                 MapData(L1(i).X, L1(i).y).Graphic(1).grhindex = L1(i).grhindex
            
                    'InitGrh MapData(L1(i).X, L1(i).y).Graphic(1), MapData(L1(i).X, L1(i).y).Graphic(1).grhindex
                    ' Call Map_Grh_Set(L2(i).x, L2(i).y, L2(i).GrhIndex, 2)
148             Next i

            End If
        
            'Cargamos Layer 2
        
150         If .NumeroLayers(2) > 0 Then
152             ERRORDESC = "Error al cargar el layer 2"
154             ReDim L2(1 To .NumeroLayers(2))
156             Get #fh, , L2

158             For i = 1 To .NumeroLayers(2)
            
160                 MapData(L2(i).X, L2(i).y).Graphic(2).grhindex = L2(i).grhindex
            
                    'InitGrh MapData(L2(i).X, L2(i).y).Graphic(2), MapData(L2(i).X, L2(i).y).Graphic(2).grhindex
                    ' Call Map_Grh_Set(L2(i).x, L2(i).y, L2(i).GrhIndex, 2)
162             Next i

            End If
                
164         If .NumeroLayers(3) > 0 Then
166             ERRORDESC = "Error al cargar el layer 3"
168             ReDim L3(1 To .NumeroLayers(3))
170             Get #fh, , L3

172             For i = 1 To .NumeroLayers(3)
            
174                 MapData(L3(i).X, L3(i).y).Graphic(3).grhindex = L3(i).grhindex
                    'InitGrh MapData(L3(i).X, L3(i).y).Graphic(3), MapData(L3(i).X, L3(i).y).Graphic(3).grhindex
176             Next i

            End If
        
178         If .NumeroLayers(4) > 0 Then
180             ERRORDESC = "Error al cargar el layer 4"
182             ReDim L4(1 To .NumeroLayers(4))
184             Get #fh, , L4

186             For i = 1 To .NumeroLayers(4)
188                 MapData(L4(i).X, L4(i).y).Graphic(4).grhindex = L4(i).grhindex
                    'InitGrh MapData(L4(i).X, L4(i).y).Graphic(4), MapData(L4(i).X, L4(i).y).Graphic(4).grhindex
         
190             Next i

            End If
        
192         If .NumeroTriggers > 0 Then
194             ERRORDESC = "Error al cargar Triggers"
196             ReDim Triggers(1 To .NumeroTriggers)
198             Get #fh, , Triggers

200             For i = 1 To .NumeroTriggers
202                 MapData(Triggers(i).X, Triggers(i).y).Trigger = Triggers(i).Trigger
204             Next i

            End If
        
206         If .NumeroParticulas > 0 Then
208             ERRORDESC = "Error al cargar Particulas"
210             ReDim Particulas(1 To .NumeroParticulas)
212             Get #fh, , Particulas

214             For i = 1 To .NumeroParticulas
            
216                 MapData(Particulas(i).X, Particulas(i).y).particle_Index = Particulas(i).Particula
            
                    'General_Particle_Create MapData(Particulas(i).X, Particulas(i).y).particle_Index, Particulas(i).X, Particulas(i).y
            
                    'MapData(Particulas(i).x, Particulas(i).y).particle_group_index = General_Particle_Create(Particulas(i).Particula, Particulas(i).x, Particulas(i).y)
218             Next i

            End If
        
220         If .NumeroLuces > 0 Then
222             ERRORDESC = "Error al cargar Luces"
224             ReDim Luces(1 To .NumeroLuces)
226             Get #fh, , Luces

228             For i = 1 To .NumeroLuces
230                 MapData(Luces(i).X, Luces(i).y).luz.color = Luces(i).color
232                 MapData(Luces(i).X, Luces(i).y).luz.Rango = Luces(i).Rango

234                 If MapData(Luces(i).X, Luces(i).y).luz.Rango <> 0 Then
236                     If MapData(Luces(i).X, Luces(i).y).luz.Rango < 100 Then
                            'engine.Light_Create Luces(i).X, Luces(i).y, MapData(Luces(i).X, Luces(i).y).luz.color, MapData(Luces(i).X, Luces(i).y).luz.Rango, Luces(i).X & Luces(i).y
                        Else

                            Dim r, g, b As Byte

238                         b = (MapData(Luces(i).X, Luces(i).y).luz.color And 16711680) / 65536
240                         g = (MapData(Luces(i).X, Luces(i).y).luz.color And 65280) / 256
242                         r = MapData(Luces(i).X, Luces(i).y).luz.color And 255
                    
                            'LightA.Create_Light_To_Map Luces(i).X, Luces(i).y, MapData(Luces(i).X, Luces(i).y).luz.Rango - 99, b, g, r

                        End If

                    End If
               
244             Next i

            End If
        
246         If Not Client_Mode Then
248             If .NumeroOBJs > 0 Then
250                 ERRORDESC = "Error al cargar Objetos"
252                 ReDim Objetos(1 To .NumeroOBJs)
254                 Get #fh, , Objetos

256                 For i = 1 To .NumeroOBJs
                        ' Map_Item_Add Objetos(i).x, Objetos(i).y, Objetos(i).ObjIndex, Objetos(i).ObjAmmount
                
258                     MapData(Objetos(i).X, Objetos(i).y).OBJInfo.objindex = Objetos(i).objindex
260                     MapData(Objetos(i).X, Objetos(i).y).OBJInfo.Amount = Objetos(i).ObjAmmount

                        ' Debug.Print ObjData(MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.objindex).name
262                     If MapData(Objetos(i).X, Objetos(i).y).OBJInfo.objindex > 0 Then
                            'InitGrh MapData(Objetos(i).X, Objetos(i).y).ObjGrh, ObjData(MapData(Objetos(i).X, Objetos(i).y).OBJInfo.objindex).grhindex

                        End If
                
264                 Next i

                End If
            
266             If .NumeroNPCs > 0 Then
268                 ERRORDESC = "Error al cargar NPCS"
270                 ReDim NPCs(1 To .NumeroNPCs)
272                 Get #fh, , NPCs

274                 For i = 1 To .NumeroNPCs
                
                        '  Debug.Print .NumeroNPCs
                        'If NPCs(i).NPCIndex > 500 Then
276                     MapData(NPCs(i).X, NPCs(i).y).NPCIndex = NPCs(i).NPCIndex
    
278                     Body = NpcData(MapData(NPCs(i).X, NPCs(i).y).NPCIndex).Body
280                     Head = NpcData(MapData(NPCs(i).X, NPCs(i).y).NPCIndex).Head
282                     Heading = NpcData(MapData(NPCs(i).X, NPCs(i).y).NPCIndex).Heading
                        'Call MakeChar(NextOpenChar(), Body, Head, Heading, NPCs(i).X, NPCs(i).y)
                
                        ' End If
                
                        'Map_NPC_Add NPCs(i).x, NPCs(i).y, NPCs(i).NpcIndex
284                 Next i

                End If
            
286             If .NumeroTE > 0 Then
288                 ERRORDESC = "Error al cargar TilesExit"
290                 ReDim TEs(1 To .NumeroTE)
292                 Get #fh, , TEs

294                 For i = 1 To .NumeroTE
                
296                     MapData(TEs(i).X, TEs(i).y).TileExit.Map = TEs(i).DestM
298                     MapData(TEs(i).X, TEs(i).y).TileExit.X = TEs(i).DestX
300                     MapData(TEs(i).X, TEs(i).y).TileExit.y = TEs(i).DestY
302                 Next i

                End If

            End If
        
        End With

304     Close fh

306     ERRORDESC = "Error al cargar variables"
308     Call CargarVariables

310     FrmMain.TxtMidi.Text = MapDat.music_numberLow

312     Load_Map_Data_CSM_Fast = True

        'Call Pestañas(MapRoute)
314     Call DibujarMiniMapa
316     engine.Light_Render_All
    
318     bRefreshRadar = True ' Radar
        'Set changed flag
320     MapInfo.Changed = 0
    
        ' Vacia el Deshacer
        'modEdicion.Deshacer_Clear
    
        'Change mouse icon
322     FrmMain.MousePointer = 0
324     MapaCargado = True

        Exit Function

ErrorHandler:
326     MsgBox "Error al cargar el mapa: " & ERRORDESC

328     If fh <> 0 Then Close fh
    
        Exit Function

Load_Map_Data_CSM_Err:
330     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.Load_Map_Data_CSM", Erl)

332     Resume Next
    
End Function

Public Function Save_Map_Data(ByVal MapRoute As String) As Boolean

        On Error GoTo ErrorHandler

        Dim cur$

100     cur$ = General_Field_Read(i, MapRoute, ".")
102     MapRoute = General_Field_Read(1, cur$, ".")
    
104     MapRoute = MapRoute & ".csm"

        'Debug.Print MapRoute

        Dim fh           As Integer

        Dim MH           As tMapHeader

        Dim Blqs()       As tDatosBloqueados

        Dim L1()         As tDatosGrh

        Dim L2()         As tDatosGrh

        Dim L3()         As tDatosGrh

        Dim L4()         As tDatosGrh

        Dim Triggers()   As tDatosTrigger

        Dim Luces()      As tDatosLuces

        Dim Particulas() As tDatosParticulas

        Dim Objetos()    As tDatosObjs

        Dim NPCs()       As tDatosNPC

        Dim TEs()        As tDatosTE

106     Call establecerVariables

        Dim j      As Integer

        Dim tmpLng As Long

108     For j = 1 To 100
110         For i = 1 To 100

112             With MapData(i, j)
            
114                 If .Blocked > 0 Then
116                     MH.NumeroBloqueados = MH.NumeroBloqueados + 1
118                     ReDim Preserve Blqs(1 To MH.NumeroBloqueados)
120                     Blqs(MH.NumeroBloqueados).X = i
122                     Blqs(MH.NumeroBloqueados).y = j
124                     Blqs(MH.NumeroBloqueados).lados = .Blocked

                    End If
            
                    Rem L1(i, j) = .Graphic(1).grhindex
            
126                 If .Graphic(1).grhindex > 0 Then
128                     MH.NumeroLayers(1) = MH.NumeroLayers(1) + 1
130                     ReDim Preserve L1(1 To MH.NumeroLayers(1))
132                     L1(MH.NumeroLayers(1)).X = i
134                     L1(MH.NumeroLayers(1)).y = j
136                     L1(MH.NumeroLayers(1)).grhindex = .Graphic(1).grhindex

                    End If
            
138                 If .Graphic(2).grhindex > 0 Then
140                     MH.NumeroLayers(2) = MH.NumeroLayers(2) + 1
142                     ReDim Preserve L2(1 To MH.NumeroLayers(2))
144                     L2(MH.NumeroLayers(2)).X = i
146                     L2(MH.NumeroLayers(2)).y = j
148                     L2(MH.NumeroLayers(2)).grhindex = .Graphic(2).grhindex

                    End If
            
150                 If .Graphic(3).grhindex > 0 Then
152                     MH.NumeroLayers(3) = MH.NumeroLayers(3) + 1
154                     ReDim Preserve L3(1 To MH.NumeroLayers(3))
156                     L3(MH.NumeroLayers(3)).X = i
158                     L3(MH.NumeroLayers(3)).y = j
160                     L3(MH.NumeroLayers(3)).grhindex = .Graphic(3).grhindex

                    End If
            
162                 If .Graphic(4).grhindex > 0 Then
164                     MH.NumeroLayers(4) = MH.NumeroLayers(4) + 1
166                     ReDim Preserve L4(1 To MH.NumeroLayers(4))
168                     L4(MH.NumeroLayers(4)).X = i
170                     L4(MH.NumeroLayers(4)).y = j
172                     L4(MH.NumeroLayers(4)).grhindex = .Graphic(4).grhindex

                    End If
            
174                 If .Trigger > 0 Then
176                     MH.NumeroTriggers = MH.NumeroTriggers + 1
178                     ReDim Preserve Triggers(1 To MH.NumeroTriggers)
180                     Triggers(MH.NumeroTriggers).X = i
182                     Triggers(MH.NumeroTriggers).y = j
184                     Triggers(MH.NumeroTriggers).Trigger = .Trigger

                    End If
            
186                 If .particle_Index > 0 Then
188                     MH.NumeroParticulas = MH.NumeroParticulas + 1
190                     ReDim Preserve Particulas(1 To MH.NumeroParticulas)
192                     Particulas(MH.NumeroParticulas).X = i
194                     Particulas(MH.NumeroParticulas).y = j
196                     Particulas(MH.NumeroParticulas).Particula = .particle_Index

                    End If
            
198                 If MapData(i, j).luz.Rango > 0 Then
200                     MH.NumeroLuces = MH.NumeroLuces + 1
202                     ReDim Preserve Luces(1 To MH.NumeroLuces)
204                     Luces(MH.NumeroLuces).X = i
206                     Luces(MH.NumeroLuces).y = j
208                     Luces(MH.NumeroLuces).color = .luz.color
210                     Luces(MH.NumeroLuces).Rango = .luz.Rango

                    End If
            
212                 If .OBJInfo.objindex > 0 Then
214                     MH.NumeroOBJs = MH.NumeroOBJs + 1
216                     ReDim Preserve Objetos(1 To MH.NumeroOBJs)
218                     Objetos(MH.NumeroOBJs).objindex = .OBJInfo.objindex
220                     Objetos(MH.NumeroOBJs).ObjAmmount = .OBJInfo.Amount
               
222                     Objetos(MH.NumeroOBJs).X = i
224                     Objetos(MH.NumeroOBJs).y = j
                
                    End If
            
226                 If .NPCIndex > 0 Then
228                     MH.NumeroNPCs = MH.NumeroNPCs + 1
230                     ReDim Preserve NPCs(1 To MH.NumeroNPCs)
232                     NPCs(MH.NumeroNPCs).NPCIndex = .NPCIndex
234                     NPCs(MH.NumeroNPCs).X = i
236                     NPCs(MH.NumeroNPCs).y = j

                    End If
            
238                 If .TileExit.Map <> 0 Then
240                     MH.NumeroTE = MH.NumeroTE + 1
242                     ReDim Preserve TEs(1 To MH.NumeroTE)
244                     TEs(MH.NumeroTE).DestM = .TileExit.Map
246                     TEs(MH.NumeroTE).DestX = .TileExit.X
248                     TEs(MH.NumeroTE).DestY = .TileExit.y
250                     TEs(MH.NumeroTE).X = i
252                     TEs(MH.NumeroTE).y = j

                    End If

                End With

254         Next i
256     Next j
          
258     fh = FreeFile
260     Open MapRoute For Binary As fh
    
262     Put #fh, , MH
264     Put #fh, , MapSize
266     Put #fh, , MapDat
        Rem   Put #fh, , L1
    
268     With MH

270         If .NumeroBloqueados > 0 Then Put #fh, , Blqs

272         If .NumeroLayers(1) > 0 Then Put #fh, , L1

274         If .NumeroLayers(2) > 0 Then Put #fh, , L2

276         If .NumeroLayers(3) > 0 Then Put #fh, , L3

278         If .NumeroLayers(4) > 0 Then Put #fh, , L4

280         If .NumeroTriggers > 0 Then Put #fh, , Triggers

282         If .NumeroParticulas > 0 Then Put #fh, , Particulas

284         If .NumeroLuces > 0 Then Put #fh, , Luces

286         If .NumeroOBJs > 0 Then Put #fh, , Objetos

288         If .NumeroNPCs > 0 Then Put #fh, , NPCs

290         If .NumeroTE > 0 Then Put #fh, , TEs

        End With

292     Close fh

        Dim Obj     As Integer

        Dim NPC     As Integer

        Dim hechizo As Integer

294     If FileExist(App.Path & "\..\Recursos\init\NameMapa.dat", vbNormal) Then
    
            Dim arch As String

296         arch = App.Path & "\..\Recursos\init\" & "NameMapa.dat"
298         Call WriteVar(arch, "NameMapa", FrmMain.MapPest(4).Caption, MapDat.map_name)

        End If

        ' MsgBox "Mapa grabado"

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
110     MapDat.backup_mode = MapDat.backup_mode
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
110     MapInfo.BackUp = MapDat.backup_mode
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
        Dim FLAGS As Byte

128     FLAGS = Val(MapDat.restrict_mode)
    
        Dim i As Byte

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
144     FrmMain.BackUp.Value = MapDat.backup_mode
    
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

        Dim L1()         As tDatosGrh

        Dim L2()         As tDatosGrh

        Dim L3()         As tDatosGrh

        Dim L4()         As tDatosGrh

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

        Dim j            As Long
    
100     fh = FreeFile
102     Open MapRoute For Binary As fh
    
104     Get #fh, , MH
106     Get #fh, , MapSize
108     Get #fh, , MapDat
    
110     With MapSize
112         ReDim MapData(1 To 100, 1 To 100)

            Rem      ReDim L1(1 To 100, 1 To 100)
        End With
        
114     ERRORDESC = "Error al cargar el layer 1"
        Rem  Get #fh, , L1
    
116     With MH
    
            'Cargamos Bloqueos
    
118         If .NumeroBloqueados > 0 Then
120             ERRORDESC = "Error al cargar bloqueos"
122             ReDim Blqs(1 To .NumeroBloqueados)
                
124             Get #fh, , Blqs

126             For i = 1 To .NumeroBloqueados
128                 MapData(Blqs(i).X, Blqs(i).y).Blocked = &HF
130             Next i
    
            End If
            
            'Cargamos Layer 1
            
132         If .NumeroLayers(1) > 0 Then
134             ERRORDESC = "Error al cargar el layer 1"
136             ReDim L1(1 To .NumeroLayers(1))
138             Get #fh, , L1

140             For i = 1 To .NumeroLayers(1)
                
142                 MapData(L1(i).X, L1(i).y).Graphic(1).grhindex = L1(i).grhindex
                
                    'InitGrh MapData(L1(i).X, L1(i).y).Graphic(1), MapData(L1(i).X, L1(i).y).Graphic(1).grhindex
                    ' Call Map_Grh_Set(L2(i).x, L2(i).y, L2(i).GrhIndex, 2)
144             Next i

            End If
            
            'Cargamos Layer 2
            
146         If .NumeroLayers(2) > 0 Then
148             ERRORDESC = "Error al cargar el layer 2"
150             ReDim L2(1 To .NumeroLayers(2))
152             Get #fh, , L2

154             For i = 1 To .NumeroLayers(2)
                
156                 MapData(L2(i).X, L2(i).y).Graphic(2).grhindex = L2(i).grhindex
                
                    'InitGrh MapData(L2(i).X, L2(i).y).Graphic(2), MapData(L2(i).X, L2(i).y).Graphic(2).grhindex
                    ' Call Map_Grh_Set(L2(i).x, L2(i).y, L2(i).GrhIndex, 2)
158             Next i

            End If
                    
160         If .NumeroLayers(3) > 0 Then
162             ERRORDESC = "Error al cargar el layer 3"
164             ReDim L3(1 To .NumeroLayers(3))
166             Get #fh, , L3

168             For i = 1 To .NumeroLayers(3)
                
170                 MapData(L3(i).X, L3(i).y).Graphic(3).grhindex = L3(i).grhindex
                    'InitGrh MapData(L3(i).X, L3(i).y).Graphic(3), MapData(L3(i).X, L3(i).y).Graphic(3).grhindex
172             Next i

            End If
            
174         If .NumeroLayers(4) > 0 Then
176             ERRORDESC = "Error al cargar el layer 4"
178             ReDim L4(1 To .NumeroLayers(4))
180             Get #fh, , L4

182             For i = 1 To .NumeroLayers(4)
184                 MapData(L4(i).X, L4(i).y).Graphic(4).grhindex = L4(i).grhindex
                    'InitGrh MapData(L4(i).X, L4(i).y).Graphic(4), MapData(L4(i).X, L4(i).y).Graphic(4).grhindex
             
186             Next i

            End If
            
188         If .NumeroTriggers > 0 Then
190             ERRORDESC = "Error al cargar Triggers"
192             ReDim Triggers(1 To .NumeroTriggers)
194             Get #fh, , Triggers

196             For i = 1 To .NumeroTriggers
198                 MapData(Triggers(i).X, Triggers(i).y).Trigger = Triggers(i).Trigger
200             Next i

            End If
            
202         If .NumeroParticulas > 0 Then
204             ERRORDESC = "Error al cargar Particulas"
206             ReDim Particulas(1 To .NumeroParticulas)
208             Get #fh, , Particulas

210             For i = 1 To .NumeroParticulas
                
212                 MapData(Particulas(i).X, Particulas(i).y).particle_Index = Particulas(i).Particula
                
                    'General_Particle_Create MapData(Particulas(i).X, Particulas(i).y).particle_Index, Particulas(i).X, Particulas(i).y
                
                    'MapData(Particulas(i).x, Particulas(i).y).particle_group_index = General_Particle_Create(Particulas(i).Particula, Particulas(i).x, Particulas(i).y)
214             Next i

            End If
            
216         If .NumeroLuces > 0 Then
218             ERRORDESC = "Error al cargar Luces"
220             ReDim Luces(1 To .NumeroLuces)
222             Get #fh, , Luces

224             For i = 1 To .NumeroLuces
226                 MapData(Luces(i).X, Luces(i).y).luz.color = Luces(i).color
228                 MapData(Luces(i).X, Luces(i).y).luz.Rango = Luces(i).Rango

230                 If MapData(Luces(i).X, Luces(i).y).luz.Rango <> 0 Then
232                     If MapData(Luces(i).X, Luces(i).y).luz.Rango < 100 Then
                            'engine.Light_Create Luces(i).X, Luces(i).y, MapData(Luces(i).X, Luces(i).y).luz.color, MapData(Luces(i).X, Luces(i).y).luz.Rango, Luces(i).X & Luces(i).y
                        Else

                            Dim r, g, b As Byte

234                         b = (MapData(Luces(i).X, Luces(i).y).luz.color And 16711680) / 65536
236                         g = (MapData(Luces(i).X, Luces(i).y).luz.color And 65280) / 256
238                         r = MapData(Luces(i).X, Luces(i).y).luz.color And 255
                        
                            'LightA.Create_Light_To_Map Luces(i).X, Luces(i).y, MapData(Luces(i).X, Luces(i).y).luz.Rango - 99, b, g, r
                        End If

                    End If
                   
240             Next i

            End If
            
242         If Not Client_Mode Then
244             If .NumeroOBJs > 0 Then
246                 ERRORDESC = "Error al cargar Objetos"
248                 ReDim Objetos(1 To .NumeroOBJs)
250                 Get #fh, , Objetos

252                 For i = 1 To .NumeroOBJs
                        ' Map_Item_Add Objetos(i).x, Objetos(i).y, Objetos(i).ObjIndex, Objetos(i).ObjAmmount
                    
254                     MapData(Objetos(i).X, Objetos(i).y).OBJInfo.objindex = Objetos(i).objindex
256                     MapData(Objetos(i).X, Objetos(i).y).OBJInfo.Amount = Objetos(i).ObjAmmount
                        ' Debug.Print ObjData(MapData(Objetos(i).X, Objetos(i).Y).OBJInfo.objindex).name
                        'If MapData(Objetos(i).X, Objetos(i).y).OBJInfo.objindex > 0 Then
                        '    InitGrh MapData(Objetos(i).X, Objetos(i).y).ObjGrh, ObjData(MapData(Objetos(i).X, Objetos(i).y).OBJInfo.objindex).grhindex
                        'End If

258                 Next i

                End If
                
260             If .NumeroNPCs > 0 Then
262                 ERRORDESC = "Error al cargar NPCS"
264                 ReDim NPCs(1 To .NumeroNPCs)
266                 Get #fh, , NPCs

268                 For i = 1 To .NumeroNPCs
                    
                        '  Debug.Print .NumeroNPCs
                        'If NPCs(i).NPCIndex > 500 Then
270                     MapData(NPCs(i).X, NPCs(i).y).NPCIndex = NPCs(i).NPCIndex
        
272                     Body = NpcData(MapData(NPCs(i).X, NPCs(i).y).NPCIndex).Body
274                     Head = NpcData(MapData(NPCs(i).X, NPCs(i).y).NPCIndex).Head
276                     Heading = NpcData(MapData(NPCs(i).X, NPCs(i).y).NPCIndex).Heading
278                     Call MakeChar(NextOpenChar(), Body, Head, Heading, NPCs(i).X, NPCs(i).y)
                    
                        ' End If
                    
                        'Map_NPC_Add NPCs(i).x, NPCs(i).y, NPCs(i).NpcIndex
280                 Next i

                End If
                
282             If .NumeroTE > 0 Then
284                 ERRORDESC = "Error al cargar TilesExit"
286                 ReDim TEs(1 To .NumeroTE)
288                 Get #fh, , TEs

290                 For i = 1 To .NumeroTE
                    
292                     MapData(TEs(i).X, TEs(i).y).TileExit.Map = TEs(i).DestM
294                     MapData(TEs(i).X, TEs(i).y).TileExit.X = TEs(i).DestX
296                     MapData(TEs(i).X, TEs(i).y).TileExit.y = TEs(i).DestY
298                 Next i

                End If

            End If
            
        End With
    
300     Close fh
    
302     ERRORDESC = "Error al cargar variables"
304     Call CargarVariables
    
        'FrmMain.TxtMidi.Text = MapDat.music_numberLow
    
306     Load_Map_Data_CSM_Fast_ConBloqueosViejos = True

        'Call Pestañas(MapRoute)
        'Call DibujarMiniMapa
        'engine.Light_Render_All
    
308     bRefreshRadar = True ' Radar
        'Set changed flag
310     MapInfo.Changed = 0
    
        ' Vacia el Deshacer
        'modEdicion.Deshacer_Clear
312     MapaCargado = True

        Exit Function

ErrorHandler:
314     MsgBox "Error al cargar el mapa: " & ERRORDESC

316     If fh <> 0 Then Close fh
    
        Exit Function

Load_Map_Data_CSM_Fast_ConBloqueosViejos_Err:
318     Call RegistrarError(Err.Number, Err.Description, "ModCargaIAO.Load_Map_Data_CSM_Fast_ConBloqueosViejos", Erl)

320     Resume Next
    
End Function
