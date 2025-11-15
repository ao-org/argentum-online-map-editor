Attribute VB_Name = "FixMapas"
Option Explicit

Public Sub FixPuertas(ByVal X As Integer, ByVal y As Integer, ByVal handle As Integer)

    Dim BordeX As Integer, BordeY As Integer

    BordeX = 11
    BordeY = 8

    ' Comprobamos si el objeto es una puerta con las condiciones especificadas
    If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, y).OBJInfo.objindex).Subtipo = 4 Then

        ' Comprobamos si la puerta está dentro de los límites del mapa
        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then

            ' Verificamos el bloque en las posiciones adyacentes (este, oeste, sur, norte)
            If X + 1 <= XMaxMapSize Then
                ' Este
                Call VerificarYActualizarBloqueo(X + 1, y, 1, handle)

            End If

            If X - 1 >= XMinMapSize Then
                ' Oeste
                Call VerificarYActualizarBloqueo(X - 1, y, 1, handle)

            End If

            If X + 1 <= XMaxMapSize And y + 1 <= YMaxMapSize Then
                ' Sur Este
                Call VerificarYActualizarBloqueo(X + 1, y + 1, 4, handle)

            End If

            If X - 1 >= XMinMapSize And y + 1 <= YMaxMapSize Then
                ' Sur Oeste
                Call VerificarYActualizarBloqueo(X - 1, y + 1, 4, handle)

            End If

            ' Si la puerta está cerrada, comprobar si se debe bloquear
            If ObjData(MapData(X, y).OBJInfo.objindex).Cerrada = 1 Then
                Call VerificarYActualizarBloqueo(X, y, 1, handle, True)
                Call VerificarYActualizarBloqueo(X, y + 1, 4, handle, True)
            Else

                ' Si la puerta no está cerrada, reportamos que falta el bloqueo
                If (MapData(X, y).Blocked And 1) = 0 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: FALTA COLOCAR BLOQUEO NORTE EN LA PUERTA"

                End If

                If (MapData(X, y + 1).Blocked And 4) = 0 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y + 1 & " :::: FALTA COLOCAR BLOQUEO SUR EN LA PUERTA"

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
    If X < XMinMapSize Or X > XMaxMapSize Or y < YMinMapSize Or y > YMaxMapSize Then Exit Sub

    ' Si el tile no está bloqueado y debe ser bloqueado
    If Not FrmRender.IsBlock(X, y) And Not ((MapData(X, y).Blocked And bloquea) <> 0) Then
        If FrmRender.chkPuertas.Value = 1 Then
            MapData(X, y).Blocked = bloquea
            MapInfo.Changed = 1
            ' Reportar que se ha colocado el bloqueo
            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: SE COLOCA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"
        Else
            ' Si no se coloca el bloqueo
            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: FALTA BLOQUEO TOTAL EN LA PARED DE LA PUERTA"

        End If

    End If

End Sub
