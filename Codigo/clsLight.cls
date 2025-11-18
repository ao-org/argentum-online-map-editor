VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsLight"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Base 0

Private Type tLight

    RGBcolor As D3DCOLORVALUE
    active As Boolean
    map_x As Byte
    map_y As Byte
    range As Byte

End Type

Private light_list() As tLight

Private NumLights    As Integer

Public Function Create_Light_To_Map(ByVal map_x As Byte, _
                                    ByVal map_y As Byte, _
                                    Optional range As Byte = 3, _
                                    Optional ByVal red As Byte = 255, _
                                    Optional ByVal green = 255, _
                                    Optional ByVal blue As Byte = 255)

        On Error GoTo Create_Light_To_Map_Err

100     NumLights = NumLights + 1
102     ReDim Preserve light_list(1 To NumLights) As tLight
        'Le damos color
104     light_list(NumLights).RGBcolor.r = red
106     light_list(NumLights).RGBcolor.g = green
108     light_list(NumLights).RGBcolor.b = blue
        'Alpha (Si borras esto RE KB!!)
110     light_list(NumLights).RGBcolor.A = 255
        'Un rango determinado
112     light_list(NumLights).range = range
        'La activamos para que se pueda renderizar
114     light_list(NumLights).active = True
        'Pos en el mapa
116     light_list(NumLights).map_x = map_x
118     light_list(NumLights).map_y = map_y
120     LightA.LightRenderAll
        Exit Function
Create_Light_To_Map_Err:
122     Call RegistrarError(Err.Number, Err.Description, "clsLight.Create_Light_To_Map", Erl)

124     Resume Next

End Function

Public Function Delete_Light_To_Map(ByVal X As Byte, ByVal y As Byte)

        On Error GoTo Delete_Light_To_Map_Err

        Dim i As Long

100     For i = 1 To NumLights

102         If light_list(i).map_x = X And light_list(i).map_y = y Then
104             Delete_Light_To_Index i
                Exit Function

            End If

106     Next i

        Exit Function
Delete_Light_To_Map_Err:
108     Call RegistrarError(Err.Number, Err.Description, "clsLight.Delete_Light_To_Map", Erl)

110     Resume Next

End Function

Public Function Delete_Light_To_Index(ByVal light_index As Byte)

        On Error Resume Next

        Dim min_x As Long

        Dim min_y As Long

        Dim max_x As Long

        Dim max_y As Long

        Dim Ya    As Integer

        Dim Xa    As Integer

100     light_list(light_index).active = False
102     NumLights = NumLights - 1
104     min_x = light_list(light_index).map_x - light_list(light_index).range
106     max_x = light_list(light_index).map_x + light_list(light_index).range
108     min_y = light_list(light_index).map_y - light_list(light_index).range
110     max_y = light_list(light_index).map_y + light_list(light_index).range

112     If min_x <= 0 Then min_x = 1
114     If max_x > 100 Then min_x = 100
116     If min_y <= 0 Then min_y = 1
118     If max_y > 100 Then max_y = 100

120     For Ya = min_y To max_y
122         For Xa = min_x To max_x

124             If InMapBounds(Xa, Ya) Then
126                 MapData(Xa, Ya).light_value(0) = 0
128                 MapData(Xa, Ya).light_value(1) = 0
130                 MapData(Xa, Ya).light_value(2) = 0
132                 MapData(Xa, Ya).light_value(3) = 0

                End If

134         Next Xa
136     Next Ya

138     LightA.LightRenderAll

End Function

Private Function LightCalculate(ByVal cRadio As Integer, _
                                ByVal LightX As Integer, _
                                ByVal LightY As Integer, _
                                ByVal XCoord As Integer, _
                                ByVal YCoord As Integer, _
                                TileLight As Long, _
                                LightColor As D3DCOLORVALUE, _
                                AmbientColor As D3DCOLORVALUE) As Long

        On Error GoTo LightCalculate_Err

        Dim XDist        As Single

        Dim YDist        As Single

        Dim VertexDist   As Single

        Dim pRadio       As Integer

        Dim CurrentColor As D3DCOLORVALUE

100     pRadio = cRadio * 32
102     XDist = LightX + 16 - XCoord
104     YDist = LightY + 16 - YCoord
106     VertexDist = Sqr(XDist * XDist + YDist * YDist)

108     If VertexDist <= pRadio Then
110         Call D3DXColorLerp(CurrentColor, LightColor, AmbientColor, VertexDist / pRadio)
112         LightCalculate = D3DColorXRGB(Round(CurrentColor.r), Round(CurrentColor.g), Round(CurrentColor.b))
            '        If TileLight > LightCalculate Then LightCalculate = TileLight
        Else
114         LightCalculate = TileLight

        End If

        Exit Function
LightCalculate_Err:
116     Call RegistrarError(Err.Number, Err.Description, "clsLight.LightCalculate", Erl)

118     Resume Next

End Function
 
Private Sub LightRender(ByVal light_index As Integer)

        On Error Resume Next

100     If light_index = 0 Then Exit Sub
102     If light_list(light_index).active = False Then Exit Sub

        Dim min_x        As Integer

        Dim min_y        As Integer

        Dim max_x        As Integer

        Dim max_y        As Integer

        Dim color        As Long

        Dim Ya           As Integer

        Dim Xa           As Integer

        Dim TileLight    As D3DCOLORVALUE

        Dim AmbientColor As D3DCOLORVALUE

        Dim LightColor   As D3DCOLORVALUE

        Dim XCoord       As Integer

        Dim YCoord       As Integer

        Dim Ambiental    As Long

104     Ambiental = ColorAmb

106     If Ambiental = 0 Then Ambiental = -1

        Dim r, g, b As Byte

108     b = (Ambiental And 16711680) / 65536
110     g = (Ambiental And 65280) / 256
112     r = Ambiental And 255
114     AmbientColor.r = r
116     AmbientColor.g = g
118     AmbientColor.b = b
120     AmbientColor.A = 255
122     LightColor = light_list(light_index).RGBcolor

124     If light_list(light_index).range > light_list(light_index).map_x Then
            ' Imprimir el error en la ventana de depuraci?n
126         Debug.Print "Error en coordenadas X: " & light_list(light_index).map_x & ", Y: " & light_list(light_index).map_y & " | range: " & light_list(light_index).range
            ' Ajustar el valor de range
128         light_list(light_index).range = light_list(light_index).map_x

        End If

130     If light_list(light_index).range > light_list(light_index).map_y Then
            ' Imprimir el error en la ventana de depuraci?n
132         Debug.Print "Error en coordenadas X: " & light_list(light_index).map_x & ", Y: " & light_list(light_index).map_y & " | range: " & light_list(light_index).range
            ' Ajustar el valor de range
134         light_list(light_index).range = light_list(light_index).map_y

        End If

136     min_x = light_list(light_index).map_x - light_list(light_index).range
138     max_x = light_list(light_index).map_x + light_list(light_index).range
140     min_y = light_list(light_index).map_y - light_list(light_index).range
142     max_y = light_list(light_index).map_y + light_list(light_index).range

144     If min_x <= 0 Then min_x = 1
146     If max_x > 100 Then min_x = 100
148     If min_y <= 0 Then min_y = 1
150     If max_y > 100 Then max_y = 100

152     For Ya = min_y To max_y
154         For Xa = min_x To max_x

156             If InMapBounds(Xa, Ya) Then
158                 XCoord = Xa * 32
160                 YCoord = Ya * 32
162                 MapData(Xa, Ya).light_value(1) = LightCalculate(light_list(light_index).range, light_list(light_index).map_x * 32, light_list(light_index).map_y * 32, XCoord, _
                            YCoord, MapData(Xa, Ya).light_value(1), LightColor, AmbientColor)
164                 XCoord = Xa * 32 + 32
166                 YCoord = Ya * 32
168                 MapData(Xa, Ya).light_value(3) = LightCalculate(light_list(light_index).range, light_list(light_index).map_x * 32, light_list(light_index).map_y * 32, XCoord, _
                            YCoord, MapData(Xa, Ya).light_value(3), LightColor, AmbientColor)
170                 XCoord = Xa * 32
172                 YCoord = Ya * 32 + 32
174                 MapData(Xa, Ya).light_value(0) = LightCalculate(light_list(light_index).range, light_list(light_index).map_x * 32, light_list(light_index).map_y * 32, XCoord, _
                            YCoord, MapData(Xa, Ya).light_value(0), LightColor, AmbientColor)
176                 XCoord = Xa * 32 + 32
178                 YCoord = Ya * 32 + 32
180                 MapData(Xa, Ya).light_value(2) = LightCalculate(light_list(light_index).range, light_list(light_index).map_x * 32, light_list(light_index).map_y * 32, XCoord, _
                            YCoord, MapData(Xa, Ya).light_value(2), LightColor, AmbientColor)

                End If

182         Next Xa
184     Next Ya

End Sub

Public Sub LightRenderAll()

        On Error GoTo LightRenderAll_Err

        Dim i As Long

100     For i = 1 To NumLights
102         LightRender i
104     Next i

        Exit Sub
LightRenderAll_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsLight.LightRenderAll", Erl)

108     Resume Next

End Sub

Public Function Delete_All_LigthRound()

        On Error GoTo Delete_All_LigthRound_Err

        Dim i As Long

100     For i = 1 To NumLights
102         Delete_Light_To_Index i
104     Next i

        Exit Function
Delete_All_LigthRound_Err:
106     Call RegistrarError(Err.Number, Err.Description, "clsLight.Delete_All_LigthRound", Erl)

108     Resume Next

End Function
