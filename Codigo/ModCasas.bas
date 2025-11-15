Attribute VB_Name = "ModCasas"
Option Explicit

Public Sub FixCasas(ByVal X As Integer, ByVal y As Integer, ByVal handle As Integer, ByVal Norte As Integer, ByVal Sur As Integer, ByVal Este As Integer, ByVal Oeste As Integer)

    Dim BordeX As Integer, BordeY As Integer

    Dim iz     As Integer

    Dim de     As Integer

    Dim ar     As Integer

    Dim ab     As Integer

    BordeX = 11
    BordeY = 8

    '        Dim grhIndex As Integer
    '        grhIndex = MapData(X, y).Graphic(3).grhIndex
    If (MapData(X, y).Graphic(3).grhindex >= 12747 And MapData(X, y).Graphic(3).grhindex <= 12750) Or (MapData(X, y).Graphic(3).grhindex >= 5624 And MapData(X, y).Graphic( _
            3).grhindex <= 5627) Or (MapData(X, y).Graphic(3).grhindex >= 50815 And MapData(X, y).Graphic(3).grhindex <= 50876) Or (MapData(X, y).Graphic(3).grhindex >= 47629 _
            And MapData(X, y).Graphic(3).grhindex <= 47692) Or MapData(X, y).Graphic(3).grhindex = 12286 Or MapData(X, y).Graphic(3).grhindex = 4602 Or MapData(X, y).Graphic( _
            3).grhindex = 4603 Or MapData(X, y).Graphic(3).grhindex = 49546 Or MapData(X, y).Graphic(3).grhindex = 28223 Or MapData(X, y).Graphic(3).grhindex = 2093 Or MapData( _
            X, y).Graphic(3).grhindex = 2460 Or MapData(X, y).Graphic(3).grhindex = 2407 Or MapData(X, y).Graphic(3).grhindex = 2408 Or MapData(X, y).Graphic(3).grhindex = 12213 _
            Or MapData(X, y).Graphic(3).grhindex = 12137 Or MapData(X, y).Graphic(3).grhindex = 9217 Or MapData(X, y).Graphic(3).grhindex = 9218 Or MapData(X, y).Graphic( _
            3).grhindex = 49550 Or MapData(X, y).Graphic(3).grhindex = 28085 Or MapData(X, y).Graphic(3).grhindex = 49549 Or MapData(X, y).Graphic(3).grhindex = 12198 Or MapData( _
            X, y).Graphic(3).grhindex = 12199 Or MapData(X, y).Graphic(3).grhindex = 12122 Or MapData(X, y).Graphic(3).grhindex = 12123 Or MapData(X, y).Graphic(3).grhindex = _
            49547 Or MapData(X, y).Graphic(3).grhindex = 9206 Or MapData(X, y).Graphic(3).grhindex = 12120 Or MapData(X, y).Graphic(3).grhindex = 12196 Or MapData(X, y).Graphic( _
            3).grhindex = 9205 Or MapData(X, y).Graphic(3).grhindex = 12213 Or MapData(X, y).Graphic(3).grhindex = 12137 Then

        ' agregar particulas
        Dim Costado As Integer

        Dim i       As Integer

        '***************************************************************************************
        'Bloqeos casas atras
        '***************************************************************************************
        If MapData(X, y).Graphic(3).grhindex = 9205 Or MapData(X, y).Graphic(3).grhindex = 49546 Or MapData(X, y).Graphic(3).grhindex = 12213 Or MapData(X, y).Graphic( _
                3).grhindex = 12137 And MapData(X, y + 1).Trigger < 50 Then
            If FrmRender.chkCasas.Value = 1 Then

                For i = 1 To 8
                    iz = 0

                    If FrmRender.IsNorte(X + 4 - i, y - 1) Then iz = iz + Norte
                    If FrmRender.IsEste(X + 5 - i, y) Then iz = iz + Este
                    If FrmRender.IsOeste(X + 3 - i, y) Then iz = iz + Oeste
                    If MapData(X + 4 - i, y).Blocked <> (1 + iz) And Not MapData(X + 4 - i, y).Blocked = 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & _
                                " ::::  SE PUEDE SALIR POR ATRAS. Falta bloqueo atras de la casa."
                        MapData(X + 4 - i, y).Blocked = (1 + iz)
                        MapInfo.Changed = 1

                    End If

                    iz = 0

                    If FrmRender.IsSur(X + 4 - i, y + 2) Then iz = iz + Sur
                    If FrmRender.IsEste(X + 5 - i, y + 1) Then iz = iz + Este
                    If FrmRender.IsOeste(X + 3 - i, y + 1) Then iz = iz + Oeste
                    If MapData(X + 4 - i, y + 1).Blocked <> (4 + iz) And Not MapData(X + 4 - i, y + 1).Blocked = 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & _
                                " ::::  SE PUEDE ENTRAR POR ATRAS. Falta bloqueo dentro de la casa."
                        MapData(X + 4 - i, y + 1).Blocked = 4 + iz
                        MapInfo.Changed = 1

                    End If

                    iz = 0
                Next i

            Else

                For i = 1 To 8
                    iz = 0

                    If FrmRender.IsNorte(X + 4 - i, y - 1) Then iz = iz + Norte
                    If FrmRender.IsEste(X + 5 - i, y) Then iz = iz + Este
                    If FrmRender.IsOeste(X + 3 - i, y) Then iz = iz + Oeste
                    If MapData(X + 4 - i, y).Blocked <> (1 + iz) And Not MapData(X + 4 - i, y).Blocked = 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & _
                                " ::::  SE PUEDE SALIR POR ATRAS. Falta bloqueo atras de la casa."

                    End If

                    iz = 0

                    If FrmRender.IsSur(X + 4 - i, y + 2) Then iz = iz + Sur
                    If FrmRender.IsEste(X + 5 - i, y + 1) Then iz = iz + Este
                    If FrmRender.IsOeste(X + 3 - i, y + 1) Then iz = iz + Oeste
                    If MapData(X + 4 - i, y + 1).Blocked <> (4 + iz) And Not MapData(X + 4 - i, y + 1).Blocked = 15 And Not MapData(X + 4 - i, y + 1).Blocked = 12 And Not _
                            MapData(X + 4 - i, y + 1).Blocked = 6 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & _
                                " ::::  SE PUEDE ENTRAR POR ATRAS. Falta bloqueo dentro de la casa."

                    End If

                    iz = 0
                Next i

            End If

        End If

        '***************************************************************************************
        'Bloqeos casas Paredes DER by ReyarB
        '***************************************************************************************
        If MapData(X, y).Graphic(3).grhindex = 9218 Or MapData(X, y).Graphic(3).grhindex = 49550 Or MapData(X, y).Graphic(3).grhindex = 12199 Or MapData(X, y).Graphic( _
                3).grhindex = 12123 Then
            If FrmRender.chkCasas.Value = 1 Then
                iz = 0

                For i = 1 To 6

                    If FrmRender.IsNorte(X, y + 3 - i) Then iz = iz + Norte
                    If FrmRender.IsSur(X, y + 5 - i) Then iz = iz + Sur
                    If FrmRender.IsEste(X + 1, y + 4 - i) Then iz = iz + Este
                    If iz = 16 Then iz = 0
                    If MapData(X, y + 4 - i).Blocked <> (2 + iz) And Not MapData(X, y + 4 - i).Blocked = 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y + 4 - i & _
                                " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
                        MapData(X, y + 4 - i).Blocked = (2 + iz)
                        MapInfo.Changed = 1

                    End If

                    iz = 0
                Next
                iz = 0

                For i = 1 To 5

                    If FrmRender.IsNorte(X - 1, y + 2 - i) Then iz = iz + Norte
                    If FrmRender.IsSur(X - 1, y + 4 - i) Then iz = iz + Sur
                    If FrmRender.IsOeste(X - 2, y + 3 - i) Then iz = iz + Oeste
                    If iz = 16 Then iz = 0
                    If MapData(X - 1, y + 3 - i).Blocked <> (8 + iz) And Not MapData(X - 1, y + 3 - i).Blocked = 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & y + 3 - i & _
                                " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
                        MapData(X - 1, y + 3 - i).Blocked = 8 + iz
                        MapInfo.Changed = 1

                    End If

                    iz = 0
                Next
            Else
                iz = 0

                For i = 1 To 6

                    If FrmRender.IsNorte(X, y + 3 - i) Then iz = iz + Norte
                    If FrmRender.IsSur(X, y + 5 - i) Then iz = iz + Sur
                    If FrmRender.IsEste(X + 1, y + 4 - i) Then iz = iz + Este
                    If iz = 16 Then iz = 0
                    If MapData(X, y + 4 - i).Blocked <> (2 + iz) Then
                        If MapData(X, y + 4 - i).Blocked = 15 Then Exit Sub
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y + 4 - i & _
                                " ::::  SE Puede entrar faltaba bloqueo en la Pared de la casa."

                    End If

                    iz = 0
                Next
                iz = 0

                For i = 1 To 5

                    If FrmRender.IsNorte(X - 1, y + 2 - i) Then iz = iz + Norte
                    If FrmRender.IsSur(X - 1, y + 4 - i) Then iz = iz + Sur
                    If FrmRender.IsOeste(X - 2, y + 3 - i) Then iz = iz + Oeste
                    If iz = 16 Then iz = 0
                    If MapData(X - 1, y + 3 - i).Blocked <> (8 + iz) Then
                        If MapData(X - 1, y + 3 - i).Blocked <> 15 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & y + 3 - i & _
                                    " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

                        End If

                    End If

                    iz = 0
                Next

            End If

        End If

        '***************************************************************************************
        'Bloqeos casas Paredes IZQ by ReyarB
        '***************************************************************************************
        If MapData(X, y).Graphic(3).grhindex = 9217 Or MapData(X, y).Graphic(3).grhindex = 49549 Or MapData(X, y).Graphic(3).grhindex = 12198 Or MapData(X, y).Graphic( _
                3).grhindex = 12122 Then
            If FrmRender.chkCasas.Value = 1 Then
                iz = 0

                For i = 1 To 6

                    If FrmRender.IsNorte(X, y + 3 - i) Then iz = iz + Norte
                    If FrmRender.IsSur(X, y + 5 - i) Then iz = iz + Sur
                    If FrmRender.IsOeste(X - 1, y + 4 - i) Then iz = iz + Oeste
                    If iz = 16 Then iz = 0
                    If MapData(X, y + 4 - i).Blocked <> (8 + iz) And Not MapData(X, y + 4 - i).Blocked = 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y + 4 - i & _
                                " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."
                        MapData(X, y + 4 - i).Blocked = 8 + iz
                        MapInfo.Changed = 1

                    End If

                    iz = 0
                Next
                iz = 0

                For i = 1 To 5

                    If FrmRender.IsNorte(X + 1, y + 2 - i) Then iz = iz + Norte
                    If FrmRender.IsSur(X + 1, y + 4 - i) Then iz = iz + Sur
                    If FrmRender.IsEste(X + 2, y + 3 - i) Then iz = iz + Este
                    If MapData(X + 1, y + 3 - i).Blocked <> (2 + iz) And Not MapData(X + 1, y + 3 - i).Blocked = 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & y + 3 - i & _
                                " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."
                        MapData(X + 1, y + 3 - i).Blocked = 2 + iz
                        MapInfo.Changed = 1

                    End If

                    iz = 0
                Next
            Else
                iz = 0

                For i = 1 To 6

                    If FrmRender.IsNorte(X, y + 3 - i) Then iz = iz + Norte
                    If FrmRender.IsSur(X, y + 5 - i) Then iz = iz + Sur
                    If FrmRender.IsOeste(X - 1, y + 4 - i) Then iz = iz + Oeste
                    If iz = 16 Then iz = 0
                    If MapData(X, y + 4 - i).Blocked <> (8 + iz) And Not MapData(X, y + 4 - i).Blocked = 15 And Not MapData(X, y + 4 - i).Blocked > 8 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y + 4 - i & _
                                " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."

                    End If

                    iz = 0
                Next
                iz = 0

                For i = 1 To 5

                    If FrmRender.IsSur(X + 1, y + 4 - i) Then iz = iz + Sur
                    If FrmRender.IsEste(X + 2, y + 3 - i) Then iz = iz + Este
                    If FrmRender.IsNorte(X + 1, y + 2 - i) Then iz = iz + Norte
                    If MapData(X + 1, y + 3 - i).Blocked <> (2 + iz) And Not MapData(X + 1, y + 3 - i).Blocked = 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & y + 3 - i & _
                                " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."

                    End If

                    iz = 0
                Next

            End If

        End If

        '********************************************************************************************
        'Bloqeos casas Frente   49547 9206 12120 12196
        '*******************************************************************************************
        If MapData(X, y).Graphic(3).grhindex = 49547 Or MapData(X, y).Graphic(3).grhindex = 9206 Or MapData(X, y).Graphic(3).grhindex = 12120 Or MapData(X, y).Graphic( _
                3).grhindex = 12196 Then

            Dim BloqAbajo As Integer

            i = 0

            If FrmRender.chkCasas.Value = 1 Then

                For i = 1 To 8

                    If i = 1 Then BloqAbajo = 15
                    If i = 2 Then BloqAbajo = 12
                    If i = 3 Then BloqAbajo = 6
                    If i = 4 Then BloqAbajo = 12
                    If i = 5 Then BloqAbajo = 4
                    If i = 6 Then BloqAbajo = 4
                    If i = 7 Then BloqAbajo = 4
                    If i = 8 Then BloqAbajo = 4
                    If MapData(X + 4 - i, y + 1).Blocked <> BloqAbajo Then
                        If MapData(X + 4 - i, y + 1).Blocked >= 15 Then
                            iz = 15 - BloqAbajo
                        Else
                            iz = MapData(X + 4 - i, y + 1).Blocked

                        End If

                        If (MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y + 1).Blocked = 6 Or MapData(X + 4 - i, y + _
                                1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or _
                                MapData(X + 4 - i, y + 1).Blocked = 15) Then
                            iz = MapData(X + 4 - i, y + 1).Blocked - BloqAbajo

                        End If

                        If Not (MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y + 1).Blocked = 6 Or MapData(X + 4 - i, y + _
                                1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or _
                                MapData(X + 4 - i, y + 1).Blocked = 15) Then
                            If (ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 1 And (i <> 2 Or i <> 3)) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & _
                                        " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."
                                MapData(X + 4 - i, y + 1).Blocked = (BloqAbajo + iz)
                                MapInfo.Changed = 1
                            Else

                                If Not (i = 2 Or i = 3) Then Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & _
                                        " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."
                                If Not (i = 2 Or i = 3) Then
                                    MapData(X + 4 - i, y + 1).Blocked = (BloqAbajo + iz)
                                    MapInfo.Changed = 1

                                End If

                            End If

                        End If

                    End If

                    If i = 1 Then BloqAbajo = 9
                    If i = 8 Then BloqAbajo = 3
                    If i >= 2 And i <= 7 Then BloqAbajo = 1
                    If MapData(X + 4 - i, y).Blocked <> BloqAbajo Then
                        If MapData(X + 4 - i, y).Blocked >= 15 Then
                            iz = 15 - BloqAbajo
                        Else

                            If i = 7 Then
                                Debug.Print " es 7"
                                iz = MapData(X + 4 - i, y).Blocked - 1

                            End If

                            If i = 6 Then
                                Debug.Print " es 6"
                                iz = MapData(X + 4 - i, y).Blocked

                            End If

                        End If

                        If Not ((ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Or MapData(X + 4 - i, y).Blocked = 4 Or MapData(X + 4 - i, _
                                y).Blocked = 3 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData( _
                                X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + _
                                1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & _
                                    " ::::  SE PUEDE ENTRAR POR ADELANTE. Se coloca bloqueo "
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & _
                                    " ::::  SE PUEDE ENTRAR POR ADELANTE. Se coloca bloqueo "
                        Else

                            If Not (i = 2 Or i = 3) Then
                                MapData(X + 4 - i, y).Blocked = (BloqAbajo + iz)
                                MapInfo.Changed = 1

                            End If

                            If Not ((ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Or MapData(X + 4 - i, y).Blocked = 4 Or MapData(X + 4 - i, _
                                    y).Blocked = 3 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 4 Or _
                                    MapData(X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - _
                                    i, y + 1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & _
                                        " ::::  SE PUEDE ENTRAR POR ADELANTE. Falta bloqueo dentro de la casa."

                            End If

                        End If

                    End If

                Next i

            Else

                For i = 1 To 8

                    If i = 1 Then BloqAbajo = 15
                    If i = 2 Then BloqAbajo = 12
                    If i = 3 Then BloqAbajo = 6
                    If i = 4 Then BloqAbajo = 12
                    If i = 5 Then BloqAbajo = 4
                    If i = 6 Then BloqAbajo = 4
                    If i = 7 Then BloqAbajo = 4
                    If i = 8 Then BloqAbajo = 4
                    If MapData(X + 4 - i, y + 1).Blocked <> BloqAbajo Then
                        If MapData(X + 4 - i, y + 1).Blocked >= 15 Then
                            iz = 15 - BloqAbajo
                        Else
                            iz = MapData(X + 4 - i, y + 1).Blocked

                        End If

                        If (MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y + 1).Blocked = 6 Or MapData(X + 4 - i, y + _
                                1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or _
                                MapData(X + 4 - i, y + 1).Blocked = 15) Then
                            iz = MapData(X + 4 - i, y + 1).Blocked - BloqAbajo

                        End If

                        If Not (MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y + 1).Blocked = 6 Or MapData(X + 4 - i, y + _
                                1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or _
                                MapData(X + 4 - i, y + 1).Blocked = 15) Then
                            If (ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 1 And (i <> 2 Or i <> 3)) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & _
                                        " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."
                            Else

                                If Not (i = 2 Or i = 3) Then Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & _
                                        " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."

                            End If

                        End If

                    End If

                    If i = 1 Then BloqAbajo = 9
                    If i = 8 Then BloqAbajo = 3
                    If i >= 2 And i <= 7 Then BloqAbajo = 1
                    If MapData(X + 4 - i, y).Blocked <> BloqAbajo Then
                        If MapData(X + 4 - i, y).Blocked >= 15 Then
                            iz = 15 - BloqAbajo
                        Else
                            iz = MapData(X + 4 - i, y).Blocked

                        End If

                        If Not ((ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Or MapData(X + 4 - i, y).Blocked = 4 Or MapData(X + 4 - i, _
                                y).Blocked = 3 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData( _
                                X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + _
                                1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & _
                                    " ::::  SE PUEDE ENTRAR POR ADELANTE. Falta bloqueo dentro de la casa."

                        End If

                    End If

                Next i

            End If

        End If

        '*********************************************************************
        'Hogar a leña de casas grh 49546,12213 by ReyarB
        '*********************************************************************
        If ((MapData(X, y).Graphic(3).grhindex = 49546 Or MapData(X, y).Graphic(3).grhindex = 9205 Or MapData(X, y).Graphic(3).grhindex = 12213 Or MapData(X, y).Graphic( _
                3).grhindex = 12137) And MapData(X, y + 1).Trigger < 50) Then
            If FrmRender.chkCasas.Value = 1 Then
                If MapData(X - 3, y).particle_Index <> 250 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 3 & ", " & y & " :::: Se puso la Particula = 250"
                    MapData(X - 3, y).particle_Index = 250
                    MapInfo.Changed = 1

                End If

                If MapData(X - 3, y - 2).particle_Index <> 180 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 3 & ", " & y - 2 & " :::: Se puso la Particula = 180"
                    MapData(X - 3, y - 2).particle_Index = 180
                    MapInfo.Changed = 1

                End If

            Else

                If MapData(X - 3, y).particle_Index <> 250 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 3 & ", " & y & " :::: FALTA la Particula = 250"

                End If

                If MapData(X - 3, y - 2).particle_Index <> 180 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 3 & ", " & y - 2 & " :::: FALTA la Particula = 180"

                End If

            End If

        End If

        If ((MapData(X, y).Graphic(3).grhindex = 2407 Or MapData(X, y).Graphic(3).grhindex = 2408) And MapData(X, y).Trigger < 50) Then
            Call FrmRender.HogarLeña(X, y, MapData(X, y).Graphic(3).grhindex, MapData(X, y).particle_Index)

        End If

        '***************************************************************************************
        'Carteles de casas by ReyarB bloq parcial en X,Y X,Y-1
        '***************************************************************************************
        If (MapData(X, y).Graphic(3).grhindex >= 50815 And MapData(X, y).Graphic(3).grhindex <= 50876) Or (MapData(X, y).Graphic(3).grhindex >= 47629 And MapData(X, y).Graphic( _
                3).grhindex <= 47692) Then
            If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                If FrmRender.chkCarteles.Value = 1 Then
                    iz = 0

                    If FrmRender.IsNorte(X, y - 1) Then iz = iz + Norte
                    If FrmRender.IsEste(X + 1, y) Then iz = iz + Este
                    If FrmRender.IsOeste(X - 1, y) Then iz = iz + Oeste
                    If (MapData(X, y).Blocked <> 1 + iz) Then
                        MapData(X, y).Blocked = 1 + iz
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex & _
                                " ya fue puesto."

                    End If

                    iz = 0

                    If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
                    If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
                    If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este
                    If (MapData(X, y + 1).Blocked <> 4 + iz) Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y + 1 & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic( _
                                3).grhindex & " ya fue puesto."
                        MapData(X, y + 1).Blocked = 4 + iz
                        MapInfo.Changed = 1

                    End If

                Else
                    iz = 0

                    If FrmRender.IsNorte(X, y - 1) Then iz = iz + Norte
                    If FrmRender.IsEste(X + 1, y) Then iz = iz + Este
                    If FrmRender.IsOeste(X - 1, y) Then iz = iz + Oeste
                    If (MapData(X, y).Blocked <> 1 + iz) Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y & " :::: Falta Bloqueo " & MapData(X, y).Graphic(3).grhindex

                    End If

                    iz = 0

                    If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
                    If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
                    If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este
                    If (MapData(X, y + 1).Blocked <> 4 + iz) Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y + 1 & " :::: Falta Bloqueo " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

            End If

        End If

        iz = 0
        de = 0
        ar = 0
        ab = 0

    End If

    If MapData(X, y).Graphic(2).grhindex = 14294 Then

        '            Print #handle, FrmMain.MapPest(4).Caption & ",  Sotano de casas, " & MapData(X - 1, y).TileExit.Map
        If FrmRender.chkCasas = 1 Then 'ReyarB Casas Escalera
            ''                MapData(X - 1, y - 2).Graphic(3).grhindex = 0
            ''                MapData(X - 1, y - 3).Graphic(3).grhindex = 0
            '                MapData(X - 2, y - 1).Graphic(3).grhindex = 29258
            ''                MapData(X - 1, y).Blocked = 0
            ''                MapData(X - 1, y - 1).Blocked = 0
            ''                MapData(X - 1, y - 2).Blocked = 0
            ''                MapData(X - 1, y - 3).Blocked = 0
            ''                If MapData(X - 1, y - 4).Blocked = 3 Then
            ''                    MapData(X - 1, y - 4).Blocked = 2
            ''                End If
            '                MapData(X - 2, y - 1).Blocked = 15
            '
            '                MapData(X - 1, y).TileExit.Map = MapData(X, y).TileExit.Map
            '                MapData(X - 1, y).TileExit.X = MapData(X, y).TileExit.X - 1
            '                MapData(X - 1, y).TileExit.y = MapData(X, y).TileExit.y
            MapData(X + 1, y).Blocked = 2
            MapData(X + 1, y - 1).Blocked = 2
            MapData(X + 1, y - 2).Blocked = 2
            MapData(X + 1, y - 3).Blocked = 2
            MapData(X, y).Blocked = 8
            MapData(X, y - 1).Blocked = 8
            MapData(X, y - 2).Blocked = 8
            MapData(X, y - 3).Blocked = 8
            MapData(X - 1, y).Blocked = 3
            MapData(X - 1, y - 1).Blocked = 2
            MapData(X - 1, y - 2).Blocked = 2
            MapData(X - 1, y - 3).Blocked = 2
            MapData(X, y).Blocked = 9
            MapInfo.Changed = 1
        Else

            'informe de traslados de sotanos
            If FrmRender.InfoTrasladoSotano.Value = True Then
                Print #handle, FrmMain.MapPest(4).Caption & ",  Sotano de casas, " & MapData(X - 1, y).TileExit.Map & " X=" & MapData(X - 1, y).TileExit.X & " X=" & MapData(X - _
                        1, y).TileExit.y

            End If

        End If

    End If

End Sub
