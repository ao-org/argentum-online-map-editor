Attribute VB_Name = "FixMapas"
Option Explicit

Public Sub FixPuertas(ByVal X As Integer, ByVal y As Integer, ByVal handle As Integer)

        Dim BordeX As Integer, BordeY As Integer

100     BordeX = 11
102     BordeY = 8

104     If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, y).OBJInfo.objindex).Subtipo = 4 Then
106         If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
108             If Not FrmRender.IsBlock(X + 1, y) And Not ((MapData(X + 1, y).Blocked And 1) <> 0 And Not (MapData(X + 1, y).Blocked And 1) <> 0) Then
110                 If FrmRender.chkPuertas.Value = 1 Then
112                     MapData(X + 1, y).Blocked = 1
114                     MapInfo.Changed = 1
116                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y & " :::: SE COLOCA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"
                    Else
118                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y & " :::: FALTA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"

                    End If

                End If

120             If Not FrmRender.IsBlock(X - 1, y) And Not ((MapData(X - 1, y).Blocked And 1) <> 0 And Not (MapData(X + 1, y).Blocked And 1) <> 0) Then
122                 If FrmRender.chkPuertas.Value = 1 Then
124                     MapData(X - 1, y).Blocked = 1
126                     MapInfo.Changed = 1
128                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: SE COLOCA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"
                    Else
130                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: FALTA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"

                    End If

                End If

132             If Not FrmRender.IsBlock(X + 1, y + 1) And Not ((MapData(X + 1, y + 1).Blocked And 4) <> 0 And Not (MapData(X + 1, y + 1).Blocked And 4) <> 0) Then
134                 If FrmRender.chkPuertas.Value = 1 Then
136                     MapData(X + 1, y + 1).Blocked = 4
138                     MapInfo.Changed = 1
140                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y + 1 & " :::: SE COLOCA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"
                    Else
142                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y + 1 & " :::: FALTA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"

                    End If

                End If

144             If Not FrmRender.IsBlock(X - 1, y + 1) And Not ((MapData(X - 1, y + 1).Blocked And 4) <> 0 And Not (MapData(X + 1, y + 1).Blocked And 4) <> 0) Then
146                 If FrmRender.chkPuertas.Value = 1 Then
148                     MapData(X - 1, y + 1).Blocked = 4
150                     MapInfo.Changed = 1
152                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y + 1 & " :::: SE COLOCA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"
                    Else
154                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y + 1 & " :::: FALTA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"

                    End If

                End If

156             If ObjData(MapData(X, y).OBJInfo.objindex).Cerrada = 1 Then
158                 If FrmRender.chkPuertas.Value = 1 Then
160                     If (MapData(X, y).Blocked And 1) = 0 Then
162                         MapData(X, y).Blocked = 1
164                         MapInfo.Changed = 1
166                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: SE COLOCA BLOQUEO EN LA PUERTA"

                        End If

168                     If (MapData(X, y + 1).Blocked And 4) = 0 Then
170                         MapData(X, y + 1).Blocked = 4
172                         MapInfo.Changed = 1
174                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y + 1 & " :::: SE COLOCA BLOQUEO EN LA PUERTA"

                        End If

                    Else

176                     If (MapData(X, y).Blocked And 1) = 0 Then
178                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: FALTA COLOCAR BLOQUEO NORTE EN LA PUERTA"

                        End If

180                     If (MapData(X, y + 1).Blocked And 4) = 0 Then
182                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y + 1 & " :::: FALTA COLOCAR BLOQUEO SUR EN LA PUERTA"

                        End If

                    End If

                End If

            End If

        End If

End Sub
