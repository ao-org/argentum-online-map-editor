Attribute VB_Name = "FixMapas"
Option Explicit

Public Sub FixPuertas(ByVal X As Integer, ByVal y As Integer, ByVal handle As Integer)

        Dim BordeX As Integer, BordeY As Integer

100     BordeX = 11
102     BordeY = 8

        ' Comprobamos si el objeto es una puerta con las condiciones especificadas
104     If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, y).OBJInfo.objindex).Subtipo = 4 Then

            ' Comprobamos si la puerta está dentro de los límites del mapa
106         If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then

                ' Verificamos el bloque en las posiciones adyacentes (este, oeste, sur, norte)
108             If X + 1 <= XMaxMapSize Then
                    ' Este
110                 Call VerificarYActualizarBloqueo(X + 1, y, 1, handle)

                End If

112             If X - 1 >= XMinMapSize Then
                    ' Oeste
114                 Call VerificarYActualizarBloqueo(X - 1, y, 1, handle)

                End If

116             If X + 1 <= XMaxMapSize And y + 1 <= YMaxMapSize Then
                    ' Sur Este
118                 Call VerificarYActualizarBloqueo(X + 1, y + 1, 4, handle)

                End If

120             If X - 1 >= XMinMapSize And y + 1 <= YMaxMapSize Then
                    ' Sur Oeste
122                 Call VerificarYActualizarBloqueo(X - 1, y + 1, 4, handle)

                End If

132                     PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin: " & X & ", " & y & " :::: FALTA COLOCAR BLOQUEO NORTE EN LA PUERTA"
136                     PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin: " & X & ", " & y + 1 & " :::: FALTA COLOCAR BLOQUEO SUR EN LA PUERTA"
110             PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin: " & X & ", " & y & " :::: SE COLOCA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"
112             PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin: " & X & ", " & y & " :::: FALTA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"
                Else

                    ' Si la puerta no está cerrada, reportamos que falta el bloqueo
130                 If (MapData(X, y).Blocked And 1) = 0 Then
132                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: FALTA COLOCAR BLOQUEO NORTE EN LA PUERTA"

                    End If

134                 If (MapData(X, y + 1).Blocked And 4) = 0 Then
136                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y + 1 & " :::: FALTA COLOCAR BLOQUEO SUR EN LA PUERTA"

                    End If

                End If

            End If

        End If

End Sub

' Función para verificar y actualizar el bloqueo de las celdas adyacentes
Private Sub VerificarYActualizarBloqueo(ByVal X As Integer, _
                                        ByVal y As Integer, _
                                        ByVal bloquea As Integer, _
                                        ByVal handle As Integer, _
                                        Optional ByVal esPuertaCerrada As Boolean = False)

        ' Asegurarnos de que las coordenadas no están fuera de los límites del mapa
100     If X < XMinMapSize Or X > XMaxMapSize Or y < YMinMapSize Or y > YMaxMapSize Then Exit Sub

        ' Si el tile no está bloqueado y debe ser bloqueado
102     If Not FrmRender.IsBlock(X, y) And Not ((MapData(X, y).Blocked And bloquea) <> 0) Then
104         If FrmRender.chkPuertas.Value = 1 Then
106             MapData(X, y).Blocked = bloquea
108             MapInfo.Changed = 1
                ' Reportar que se ha colocado el bloqueo
110             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: SE COLOCA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"
            Else
                ' Si no se coloca el bloqueo
112             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: FALTA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"

            End If

        End If

End Sub
