Attribute VB_Name = "modLightGlow"
'Luces redondas con brillo aditivo, portadas del cliente (TileEngine_Map + clsLucesRedondas)
Option Explicit

Public Const ROUND_LIGHT_MIN_RANGE     As Integer = 100
Public Const ROUND_LIGHT_RANGE_OFFSET  As Integer = 99
Public Const LEGACY_SQUARE_RANGE_BONUS As Integer = 1
Public Const GLOW_SEGMENTS             As Long = 24
Public Const GLOW_MAX_RANGE_TILES      As Long = 8
Public Const GLOW_CENTER_ALPHA         As Long = 150
Public Const GLOW_CHANNEL_MAX          As Long = 255
Public Const GLOW_INNER_RADIUS_FACTOR  As Single = 0.4

Private Const GLOW_TILE_PIXELS      As Long = 32
Private Const GLOW_HALF_TILE_PIXELS As Long = 16
Private Const GLOW_VERTICES_PER_FAN As Long = GLOW_SEGMENTS * 3
Private Const COLOR_RED_MASK        As Long = &HFF0000
Private Const COLOR_GREEN_MASK      As Long = &HFF00&
Private Const COLOR_BLUE_MASK       As Long = &HFF&
Private Const COLOR_RED_DIVISOR     As Long = &H10000
Private Const COLOR_GREEN_DIVISOR   As Long = &H100&

Private Type tGlowLight
    active     As Boolean
    mapX       As Integer
    mapY       As Integer
    rangeTiles As Integer
    red        As Long
    green      As Long
    blue       As Long
End Type

Private glowLights()   As tGlowLight
Private glowLightCount As Integer
Private glowCircleX(0 To GLOW_SEGMENTS) As Single
Private glowCircleY(0 To GLOW_SEGMENTS) As Single
Private glowVertices(0 To GLOW_VERTICES_PER_FAN - 1) As TLVERTEX

Public Sub InitGlowTables()

        On Error GoTo InitGlowTables_Err

        Dim segment     As Long
        Dim angle       As Single
        Dim fullTurn    As Single
        Dim vertexIndex As Long

100     fullTurn = 8 * Atn(1) ' 2 * PI

102     For segment = 0 To GLOW_SEGMENTS
104         angle = fullTurn * segment / GLOW_SEGMENTS
106         glowCircleX(segment) = Cos(angle)
108         glowCircleY(segment) = Sin(angle)
110     Next segment

112     For vertexIndex = 0 To GLOW_VERTICES_PER_FAN - 1
114         glowVertices(vertexIndex).rhw = 1
116     Next vertexIndex
        Exit Sub
InitGlowTables_Err:
118     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.InitGlowTables", Erl)

120     Resume Next

End Sub

Public Sub AddFloorLight(ByVal mapX As Integer, ByVal mapY As Integer, ByVal colorValue As Long, ByVal legacyRange As Integer)

        On Error GoTo AddFloorLight_Err

        Dim lightSlot As Integer

100     Call RemoveFloorLight(mapX, mapY)
102     If legacyRange <= 0 Then Exit Sub

104     lightSlot = FindFreeGlowSlot()

106     If lightSlot > glowLightCount Then
108         glowLightCount = lightSlot
110         ReDim Preserve glowLights(1 To glowLightCount) As tGlowLight
        End If

112     With glowLights(lightSlot)
114         .active = True
116         .mapX = mapX
118         .mapY = mapY
120         .rangeTiles = ConvertLegacyRange(legacyRange)
122         .red = (colorValue And COLOR_RED_MASK) \ COLOR_RED_DIVISOR
124         .green = (colorValue And COLOR_GREEN_MASK) \ COLOR_GREEN_DIVISOR
126         .blue = colorValue And COLOR_BLUE_MASK
        End With
        Exit Sub
AddFloorLight_Err:
128     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.AddFloorLight", Erl)

130     Resume Next

End Sub

Public Sub RemoveFloorLight(ByVal mapX As Integer, ByVal mapY As Integer)

        On Error GoTo RemoveFloorLight_Err

        Dim lightIndex As Integer

100     For lightIndex = 1 To glowLightCount
102         If glowLights(lightIndex).active Then
104             If glowLights(lightIndex).mapX = mapX And glowLights(lightIndex).mapY = mapY Then
106                 glowLights(lightIndex).active = False
                    Exit Sub
                End If
            End If
108     Next lightIndex
        Exit Sub
RemoveFloorLight_Err:
110     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.RemoveFloorLight", Erl)

112     Resume Next

End Sub

Public Sub RemoveAllFloorLights()

        On Error GoTo RemoveAllFloorLights_Err

100     If glowLightCount > 0 Then Erase glowLights
102     glowLightCount = 0
        Exit Sub
RemoveAllFloorLights_Err:
104     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.RemoveAllFloorLights", Erl)

106     Resume Next

End Sub

Public Sub RenderFloorLightGlows(ByVal minX As Long, ByVal maxX As Long, ByVal minY As Long, ByVal maxY As Long, ByVal startPixelX As Long, ByVal startPixelY As Long)

        On Error GoTo RenderFloorLightGlows_Err

        Dim savedColorOp   As Long
        Dim savedAlphaOp   As Long
        Dim savedColorArg  As Long
        Dim savedAlphaArg  As Long
        Dim savedSrcBlend  As Long
        Dim savedDestBlend As Long
        Dim savedAlphaTest As Long
        Dim lightIndex     As Integer
        Dim rangeTiles     As Long
        Dim centerX        As Single
        Dim centerY        As Single
        Dim radius         As Single

100     If glowLightCount = 0 Then Exit Sub

102     savedColorOp = D3DDevice.GetTextureStageState(0, D3DTSS_COLOROP)
104     savedAlphaOp = D3DDevice.GetTextureStageState(0, D3DTSS_ALPHAOP)
106     savedColorArg = D3DDevice.GetTextureStageState(0, D3DTSS_COLORARG1)
108     savedAlphaArg = D3DDevice.GetTextureStageState(0, D3DTSS_ALPHAARG1)
110     savedSrcBlend = D3DDevice.GetRenderState(D3DRS_SRCBLEND)
112     savedDestBlend = D3DDevice.GetRenderState(D3DRS_DESTBLEND)
114     savedAlphaTest = D3DDevice.GetRenderState(D3DRS_ALPHATESTENABLE)

116     Call D3DDevice.SetTexture(0, Nothing)
118     Call D3DDevice.SetRenderState(D3DRS_ALPHATESTENABLE, False)
120     Call D3DDevice.SetTextureStageState(0, D3DTSS_COLOROP, D3DTOP_SELECTARG1)
122     Call D3DDevice.SetTextureStageState(0, D3DTSS_COLORARG1, D3DTA_DIFFUSE)
124     Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, D3DTOP_SELECTARG1)
126     Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAARG1, D3DTA_DIFFUSE)
        ' Resultado = fondo * (1 + luz): aclara la textura sin lavarla
128     Call D3DDevice.SetRenderState(D3DRS_SRCBLEND, D3DBLEND_DESTCOLOR)
130     Call D3DDevice.SetRenderState(D3DRS_DESTBLEND, D3DBLEND_ONE)

132     For lightIndex = 1 To glowLightCount
134         With glowLights(lightIndex)
136             If .active Then
138                 rangeTiles = .rangeTiles
140                 If rangeTiles > GLOW_MAX_RANGE_TILES Then rangeTiles = GLOW_MAX_RANGE_TILES

142                 If .mapX + rangeTiles >= minX And .mapX - rangeTiles <= maxX And .mapY + rangeTiles >= minY And .mapY - rangeTiles <= maxY Then
144                     centerX = startPixelX + (.mapX - minX) * GLOW_TILE_PIXELS + GLOW_HALF_TILE_PIXELS
146                     centerY = startPixelY + (.mapY - minY) * GLOW_TILE_PIXELS + GLOW_HALF_TILE_PIXELS
148                     radius = rangeTiles * GLOW_TILE_PIXELS + GLOW_HALF_TILE_PIXELS
150                     Call DrawGlowFan(centerX, centerY, radius, .red, .green, .blue)
152                     Call DrawGlowFan(centerX, centerY, radius * GLOW_INNER_RADIUS_FACTOR, .red, .green, .blue)
                    End If
                End If
            End With
154     Next lightIndex

156     Call D3DDevice.SetRenderState(D3DRS_SRCBLEND, savedSrcBlend)
158     Call D3DDevice.SetRenderState(D3DRS_DESTBLEND, savedDestBlend)
160     Call D3DDevice.SetTextureStageState(0, D3DTSS_COLOROP, savedColorOp)
162     Call D3DDevice.SetTextureStageState(0, D3DTSS_COLORARG1, savedColorArg)
164     Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAOP, savedAlphaOp)
166     Call D3DDevice.SetTextureStageState(0, D3DTSS_ALPHAARG1, savedAlphaArg)
168     Call D3DDevice.SetRenderState(D3DRS_ALPHATESTENABLE, savedAlphaTest)
        Exit Sub
RenderFloorLightGlows_Err:
170     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.RenderFloorLightGlows", Erl)

172     Resume Next

End Sub

Private Sub DrawGlowFan(ByVal centerX As Single, ByVal centerY As Single, ByVal radius As Single, ByVal red As Long, ByVal green As Long, ByVal blue As Long)

        On Error GoTo DrawGlowFan_Err

        Dim centerColor As Long
        Dim edgeColor   As Long
        Dim segment     As Long
        Dim baseIndex   As Long

100     centerColor = D3DColorARGB(GLOW_CHANNEL_MAX, red * GLOW_CENTER_ALPHA \ GLOW_CHANNEL_MAX, green * GLOW_CENTER_ALPHA \ GLOW_CHANNEL_MAX, blue * GLOW_CENTER_ALPHA \ GLOW_CHANNEL_MAX)
102     edgeColor = D3DColorARGB(GLOW_CHANNEL_MAX, 0, 0, 0)

104     For segment = 0 To GLOW_SEGMENTS - 1
106         baseIndex = segment * 3

108         glowVertices(baseIndex).X = centerX
110         glowVertices(baseIndex).y = centerY
112         glowVertices(baseIndex).color = centerColor

114         glowVertices(baseIndex + 1).X = centerX + glowCircleX(segment) * radius
116         glowVertices(baseIndex + 1).y = centerY + glowCircleY(segment) * radius
118         glowVertices(baseIndex + 1).color = edgeColor

120         glowVertices(baseIndex + 2).X = centerX + glowCircleX(segment + 1) * radius
122         glowVertices(baseIndex + 2).y = centerY + glowCircleY(segment + 1) * radius
124         glowVertices(baseIndex + 2).color = edgeColor
126     Next segment

128     Call D3DDevice.DrawPrimitiveUP(D3DPT_TRIANGLELIST, GLOW_SEGMENTS, glowVertices(0), Len(glowVertices(0)))
        Exit Sub
DrawGlowFan_Err:
130     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.DrawGlowFan", Erl)

132     Resume Next

End Sub

Private Function FindFreeGlowSlot() As Integer

        On Error GoTo FindFreeGlowSlot_Err

        Dim lightSlot As Integer

100     For lightSlot = 1 To glowLightCount
102         If Not glowLights(lightSlot).active Then
104             FindFreeGlowSlot = lightSlot
                Exit Function
            End If
106     Next lightSlot

108     FindFreeGlowSlot = glowLightCount + 1
        Exit Function
FindFreeGlowSlot_Err:
110     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.FindFreeGlowSlot", Erl)

112     Resume Next

End Function

Private Function ConvertLegacyRange(ByVal legacyRange As Integer) As Integer

        On Error GoTo ConvertLegacyRange_Err

100     If legacyRange < ROUND_LIGHT_MIN_RANGE Then
102         ConvertLegacyRange = legacyRange + LEGACY_SQUARE_RANGE_BONUS
        Else
104         ConvertLegacyRange = legacyRange - ROUND_LIGHT_RANGE_OFFSET
        End If
        Exit Function
ConvertLegacyRange_Err:
106     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.ConvertLegacyRange", Erl)

108     Resume Next

End Function

Public Sub AddObjectFloorLight(ByVal mapX As Integer, ByVal mapY As Integer, ByVal objIndex As Integer)

        On Error GoTo AddObjectFloorLight_Err

        Dim lightDefinition As String
        Dim lightRange      As Integer
        Dim lightColor      As Long

100     If objIndex <= 0 Or objIndex > NumOBJs Then Exit Sub

102     lightDefinition = ObjData(objIndex).CreaLuz
104     If LenB(lightDefinition) = 0 Then Exit Sub

106     lightRange = Val(ReadField(1, lightDefinition, Asc(":")))
108     lightColor = Val(ReadField(2, lightDefinition, Asc(":")))
110     Call AddFloorLight(mapX, mapY, lightColor, lightRange)
        Exit Sub
AddObjectFloorLight_Err:
112     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.AddObjectFloorLight", Erl)

114     Resume Next

End Sub

Public Sub RebuildFloorLights()

        On Error GoTo RebuildFloorLights_Err

        Dim mapX As Integer
        Dim mapY As Integer

100     Call RemoveAllFloorLights

102     For mapY = YMinMapSize To YMaxMapSize
104         For mapX = XMinMapSize To XMaxMapSize
106             If MapData(mapX, mapY).luz.Rango > 0 Then
108                 Call AddFloorLight(mapX, mapY, MapData(mapX, mapY).luz.color, MapData(mapX, mapY).luz.Rango)
                End If

110             Call AddObjectFloorLight(mapX, mapY, MapData(mapX, mapY).objInfo.objIndex)
112         Next mapX
114     Next mapY
        Exit Sub
RebuildFloorLights_Err:
116     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.RebuildFloorLights", Erl)

118     Resume Next

End Sub

Public Function TileHasLight(ByVal mapX As Integer, ByVal mapY As Integer) As Boolean

        On Error GoTo TileHasLight_Err

        Dim objIndex As Integer

100     If MapData(mapX, mapY).luz.Rango > 0 Then
102         TileHasLight = True
            Exit Function
        End If

104     objIndex = MapData(mapX, mapY).objInfo.objIndex

106     If objIndex > 0 And objIndex <= NumOBJs Then
108         TileHasLight = (LenB(ObjData(objIndex).CreaLuz) <> 0)
        End If
        Exit Function
TileHasLight_Err:
110     Call RegistrarError(Err.Number, Err.Description, "modLightGlow.TileHasLight", Erl)

112     Resume Next

End Function
