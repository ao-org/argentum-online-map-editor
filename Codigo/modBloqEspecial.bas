Attribute VB_Name = "modBloqEspecial"

Public Sub Particulas(ByVal X As Integer, _
                      ByVal y As Integer, _
                      ByVal handle As Integer, _
                      Rango, _
                      color, _
                      grafico, _
                      particula, _
                      ByVal Norte As Integer, _
                      ByVal Sur As Integer, _
                      ByVal Este As Integer, _
                      ByVal Oeste As Integer)

    Dim iz As Integer

    Dim de As Integer

    Dim ar As Integer

    Dim ab As Integer

    '<EhHeader>
    On Error GoTo Particulas_Err

    '</EhHeader>
    '100     Debug.Print "        X=" & X
    '102     Debug.Print "        y=" & y
    '104     Debug.Print "   handle=" & handle
    '106     Debug.Print "  grafico=" & grafico
    '108     Debug.Print "    color=" & color
    '110     Debug.Print "particula=" & particula
    '112     Debug.Print "    rango=" & Rango
    'Print #handle, FrmMain.MapPest(4).Caption & " ::: encontre el grafico " & MapData(X, y).Graphic(3).grhindex & " en : " & X & ", " & y
    '************32001*************
    If (MapData(X, y).Graphic(3).grhindex = 32001) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X - 1, y - 2).particle_Index <> 319 Then
                MapData(X - 1, y - 2).particle_Index = 319
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 1 & ", " & y - 2 & " :::: : 319"
                MapInfo.Changed = 1

            End If

            If MapData(X - 1, y - 1).particle_Index <> 320 Then
                MapData(X - 1, y - 1).particle_Index = 320
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 1 & ", " & y - 1 & " :::: : 320"
                MapInfo.Changed = 1

            End If

            If MapData(X, y + 1).particle_Index <> 313 Then
                MapData(X, y + 1).particle_Index = 313
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X + 2 & ", " & y + 1 & " :::: : 313"
                MapInfo.Changed = 1

            End If

            If MapData(X + 1, y).luz.Rango = 0 Or MapData(X - 2, y).luz.Rango = 0 Then

                With MapData(X + 1, y).luz
                    .Rango = 101
                    .color = 16777215

                End With

                With MapData(X - 2, y).luz
                    .Rango = 101
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 101"

            End If

            If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                MapData(X - 1, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y & "y en " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X - 1, y - 2).particle_Index <> 319 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 1 & ", " & y - 2 & " :::: : 319"

            End If

            If MapData(X, y + 1).particle_Index <> 313 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y + 1 & " :::: : 313"

            End If

            If MapData(X - 1, y - 1).particle_Index <> 320 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 1 & ", " & y - 1 & " :::: : 320"

            End If

            If MapData(X + 1, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X + 1 & ", " & y & " :::: Rango de: 101"

            End If

            If MapData(X - 2, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X - 2 & ", " & y & " :::: Rango de: 101"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

            If MapData(X - 1, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

            End If

        End If

    End If

    '************32000*************
    If (MapData(X, y).Graphic(3).grhindex = 32000) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 319 Then
                MapData(X, y - 2).particle_Index = 319
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 2 & " :::: : 319"
                MapInfo.Changed = 1

            End If

            If MapData(X, y - 1).particle_Index <> 320 Then
                MapData(X, y - 1).particle_Index = 320
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 320"
                MapInfo.Changed = 1

            End If

            If MapData(X - 2, y + 1).particle_Index <> 313 Then
                MapData(X - 2, y + 1).particle_Index = 313
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 2 & ", " & y + 1 & " :::: : 313"
                MapInfo.Changed = 1

            End If

            If MapData(X + 1, y).luz.Rango = 0 Or MapData(X - 2, y).luz.Rango = 0 Then

                With MapData(X + 1, y).luz
                    .Rango = 101
                    .color = 16777215

                End With

                With MapData(X - 2, y).luz
                    .Rango = 101
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 101"

            End If

            If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                MapData(X - 1, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y & "y en " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 319 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 2 & " :::: : 319"

            End If

            If MapData(X - 2, y + 1).particle_Index <> 313 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 2 & ", " & y + 1 & " :::: : 313"

            End If

            If MapData(X, y - 1).particle_Index <> 320 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 320"

            End If

            If MapData(X + 1, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X + 1 & ", " & y & " :::: Rango de: 101"

            End If

            If MapData(X - 2, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X - 2 & ", " & y & " :::: Rango de: 101"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

            If MapData(X - 1, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

            End If

        End If

    End If

    '**********************************
    '************31999*************
    If (MapData(X, y).Graphic(3).grhindex = 31999) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X + 1, y - 2).particle_Index <> 317 Then
                MapData(X + 1, y - 2).particle_Index = 317
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X + 1 & ", " & y - 2 & " :::: : 317"
                MapInfo.Changed = 1

            End If

            If MapData(X - 2, y - 2).particle_Index <> 318 Then
                MapData(X - 2, y - 2).particle_Index = 318
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 2 & ", " & y - 2 & " :::: : 318"
                MapInfo.Changed = 1

            End If

            If MapData(X - 2, y + 1).particle_Index <> 313 Then
                MapData(X - 2, y + 1).particle_Index = 313
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 2 & ", " & y + 1 & " :::: : 313"
                MapInfo.Changed = 1

            End If

            If MapData(X + 1, y).luz.Rango = 0 Or MapData(X - 2, y).luz.Rango = 0 Then

                With MapData(X + 1, y).luz
                    .Rango = 101
                    .color = 16777215

                End With

                With MapData(X - 2, y).luz
                    .Rango = 101
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 101"

            End If

            If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                MapData(X - 1, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y & "y en " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X + 1, y - 2).particle_Index <> 317 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X + 1 & ", " & y - 2 & " :::: : 317"

            End If

            If MapData(X - 2, y + 1).particle_Index <> 313 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 2 & ", " & y + 1 & " :::: : 313"

            End If

            If MapData(X - 2, y - 2).particle_Index <> 318 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 2 & ", " & y - 2 & " :::: : 319"

            End If

            If MapData(X + 1, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X + 1 & ", " & y & " :::: Rango de: 101"

            End If

            If MapData(X - 2, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X - 2 & ", " & y & " :::: Rango de: 101"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

            If MapData(X - 1, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

            End If

        End If

    End If

    '**********************************
    '************28085*************
    If (MapData(X, y).Graphic(3).grhindex = 28085) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X - 1, y - 2).particle_Index <> 311 Or MapData(X, y - 3).particle_Index <> 303 Then
                MapData(X - 1, y - 2).particle_Index = 311
                MapData(X + 1, y - 2).particle_Index = 310
                MapData(X, y - 3).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 311"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X - 1, y - 2).particle_Index <> 311 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 311"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

        End If

    End If

    '**********************************
    '************4603*************
    If (MapData(X, y).Graphic(3).grhindex = 4603) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 309 Or MapData(X, y - 3).particle_Index <> 303 Then
                MapData(X, y - 2).particle_Index = 309
                MapData(X, y - 3).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 309"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 309 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 309"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

        End If

    End If

    '**********************************
    '************4602*************
    If (MapData(X, y).Graphic(3).grhindex = 4602) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 309 Or MapData(X, y - 3).particle_Index <> 303 Then
                MapData(X, y - 2).particle_Index = 309
                MapData(X, y - 3).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 309"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 309 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 309"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

        End If

    End If

    '**********************************
    '************5627*************
    If (MapData(X, y).Graphic(3).grhindex = 5627) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 236 Or MapData(X, y).particle_Index <> 303 Then
                MapData(X, y - 1).particle_Index = 236
                MapData(X, y).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 236"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 236 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 236"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

        End If

    End If

    '**********************************
    '************5624*************
    If (MapData(X, y).Graphic(3).grhindex = 5624) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X - 1, y - 2).particle_Index <> 235 Or MapData(X - 1, y - 1).particle_Index <> 303 Then
                MapData(X - 1, y - 2).particle_Index = 235
                MapData(X - 1, y - 1).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 235"
                MapInfo.Changed = 1

            End If

            If MapData(X + 1, y).luz.Rango = 0 Then

                With MapData(X + 1, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
            If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
            If FrmRender.IsEste(X + 2, y) Then iz = iz + 8
            If FrmRender.IsNorte(X, y - 1) Then de = de + 4
            If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
            If FrmRender.IsOeste(X - 1, y) Then de = de + 2
            If MapData(X, y).Blocked <> 8 + de Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y
                MapData(X, y).Blocked = 8 + de
                MapInfo.Changed = 1

            End If

            If MapData(X + 1, y).Blocked <> 2 + iz Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X + 1 & ", " & y
                MapData(X + 1, y).Blocked = 2 + iz
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X - 1, y - 2).particle_Index <> 235 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 235"

            End If

            If MapData(X + 1, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
            If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
            If FrmRender.IsEste(X + 2, y) Then iz = iz + 8
            If FrmRender.IsNorte(X, y - 1) Then de = de + 4
            If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
            If FrmRender.IsOeste(X - 1, y) Then de = de + 2
            If MapData(X, y).Blocked <> 8 + de Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

            If MapData(X + 1, y).Blocked <> 2 + iz Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X + 1 & ", " & y

            End If

        End If

    End If

    '**********************************
    '************5625*************
    If (MapData(X, y).Graphic(3).grhindex = 5625) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X + 1, y - 2).particle_Index <> 234 Or MapData(X, y - 1).particle_Index <> 303 Then
                MapData(X + 1, y - 2).particle_Index = 234
                MapData(X, y - 1).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 234"
                MapInfo.Changed = 1

            End If

            If MapData(X + 1, y).luz.Rango = 0 Then

                With MapData(X + 1, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
            If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
            If FrmRender.IsEste(X + 1, y) Then iz = iz + 8
            If FrmRender.IsNorte(X - 1, y - 1) Then de = de + 4
            If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
            If FrmRender.IsOeste(X - 2, y) Then de = de + 2
            If MapData(X, y).Blocked <> 2 + iz Then
                MapData(X, y).Blocked = 2 + iz
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y
                MapInfo.Changed = 1

            End If

            If MapData(X - 1, y).Blocked <> 8 + de Then
                MapData(X - 1, y).Blocked = 8 + de
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
            If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
            If FrmRender.IsEste(X + 1, y) Then iz = iz + 8
            If FrmRender.IsNorte(X - 1, y - 1) Then de = de + 4
            If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
            If FrmRender.IsOeste(X - 2, y) Then de = de + 2
            If MapData(X + 1, y - 2).particle_Index <> 234 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 234"

            End If

            If MapData(X + 1, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 2 + iz Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

            If MapData(X - 1, y).Blocked <> 8 + de Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

            End If

        End If

    End If

    '**********************************
    '************5626*************
    If (MapData(X, y).Graphic(3).grhindex = 5626) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 237 Or MapData(X, y - 1).particle_Index <> 303 Then
                MapData(X, y - 2).particle_Index = 237
                MapData(X, y - 1).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 237"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 237 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 237"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

        End If

    End If

    '**********************************
    '************12748*************
    If (MapData(X, y).Graphic(3).grhindex = 12748) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 272 Or MapData(X, y).particle_Index <> 303 Then
                MapData(X, y - 1).particle_Index = 272
                MapData(X, y).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 272"
                MapInfo.Changed = 1

            End If

            If MapData(X, y + 1).luz.Rango = 0 Then

                With MapData(X, y + 1).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 272 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 272"

            End If

            If MapData(X, y + 1).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

        End If

    End If

    '**********************************
    '************30904*************
    If (MapData(X, y).Graphic(3).grhindex = 30904) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 247 Or MapData(X, y).particle_Index <> 303 Then
                MapData(X, y - 1).particle_Index = 247
                MapData(X, y).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 247"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 247 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 247"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

        End If

    End If

    '**********************************
    '************30905*************
    If (MapData(X, y).Graphic(3).grhindex = 30905) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 247 Or MapData(X, y).particle_Index <> 303 Then
                MapData(X, y - 1).particle_Index = 247
                MapData(X, y).particle_Index = 303
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 247"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 247 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 247"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

        End If

    End If

    '**********************************
    '************953*************
    If (MapData(X, y).Graphic(3).grhindex = 953) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X + 1, y - 2).particle_Index <> 315 Or MapData(X - 1, y - 1).particle_Index <> 313 Then
                MapData(X + 1, y - 2).particle_Index = 315
                MapData(X - 1, y - 1).particle_Index = 313
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 315"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
                MapData(X, y).Blocked = 2
                MapData(X - 1, y).Blocked = 8
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X + 1, y - 2).particle_Index <> 315 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 315"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

            End If

        End If

    End If

    '**********************************
    '************952*************
    If (MapData(X, y).Graphic(3).grhindex = 952) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 314 Or MapData(X - 2, y - 1).particle_Index <> 313 Then
                MapData(X, y - 2).particle_Index = 314
                MapData(X - 2, y - 1).particle_Index = 313
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 314"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
                MapData(X, y).Blocked = 2
                MapData(X - 1, y).Blocked = 8
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 314 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 314"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

            End If

        End If

    End If

    '**********************************
    '************951*************
    If (MapData(X, y).Graphic(3).grhindex = 951) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X - 1, y - 2).particle_Index <> 312 Or MapData(X - 2, y - 1).particle_Index <> 313 Then
                MapData(X - 1, y - 2).particle_Index = 312
                MapData(X - 2, y - 1).particle_Index = 313
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 312"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
                MapData(X, y).Blocked = 2
                MapData(X - 1, y).Blocked = 8
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X - 1, y - 2).particle_Index <> 312 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 312"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

            End If

        End If

    End If

    '**********************************
    '************12750*************
    If (MapData(X, y).Graphic(3).grhindex = 12750) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 274 Or MapData(X - 2, y - 1).particle_Index <> 313 Then
                MapData(X, y - 2).particle_Index = 274
                MapData(X - 2, y - 1).particle_Index = 313
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 274"
                MapInfo.Changed = 1

            End If

            If MapData(X, y).luz.Rango = 0 Then

                With MapData(X, y).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X + 1, y).Blocked <> 15 Then
                MapData(X + 1, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 274 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 274"

            End If

            If MapData(X, y).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X + 1, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

            End If

        End If

    End If

    '**********************************
    '************12749*************
    If (MapData(X, y).Graphic(3).grhindex = 12749) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 273 Or MapData(X - 1, y - 1).particle_Index <> 313 Then
                MapData(X, y - 2).particle_Index = 273
                MapData(X - 1, y - 1).particle_Index = 313
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 273"
                MapInfo.Changed = 1

            End If

            If MapData(X, y - 1).luz.Rango = 0 Then

                With MapData(X, y - 1).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X - 1, y).Blocked <> 15 Then
                MapData(X - 1, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 273 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 273"

            End If

            If MapData(X, y - 1).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X - 1, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

            End If

        End If

    End If

    '**********************************
    '************12747*************
    If (MapData(X, y).Graphic(3).grhindex = 12747) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 3).particle_Index <> 271 Or MapData(X - 1, y - 2).particle_Index <> 313 Then
                MapData(X, y - 3).particle_Index = 271
                MapData(X - 1, y - 2).particle_Index = 313
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 271"
                MapInfo.Changed = 1

            End If

            If MapData(X, y - 1).luz.Rango = 0 Then

                With MapData(X, y - 1).luz
                    .Rango = 103
                    .color = 16777215

                End With

                MapInfo.Changed = 1
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 3).particle_Index <> 271 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 271"

            End If

            If MapData(X, y).Blocked <> 15 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

            End If

            If MapData(X, y - 1).luz.Rango = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

            End If

        End If

    End If

    '**********************************
    '******************2913****************
    If MapData(X, y).Graphic(3).grhindex = 2913 Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y).particle_Index <> 249 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 249"
                MapData(X, y).particle_Index = 249
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y).particle_Index <> 249 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: FALTA la Particula = 249"

            End If

        End If

    End If

    '*************************************************
    '******************2909****************
    If MapData(X, y).Graphic(3).grhindex = 2909 Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y).particle_Index <> 249 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 249"
                MapData(X, y).particle_Index = 249
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y).particle_Index <> 249 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: FALTA la Particula = 249"

            End If

        End If

    End If

    '*************************************************
    '******************2917****************
    If MapData(X, y).Graphic(3).grhindex = 2917 Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y).particle_Index <> 249 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 249"
                MapData(X, y).particle_Index = 249
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y).particle_Index <> 249 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: FALTA la Particula = 249"

            End If

        End If

    End If

    '*************************************************
    '*********************************************************************
    'Candelabros Iglesia 49407 183 By ReyarB
    '*********************************************************************
    If (MapData(X, y).Graphic(3).grhindex = 49407) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y).particle_Index <> 239 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 239"
                MapData(X, y).particle_Index = 239
                MapInfo.Changed = 1

            End If

            If MapData(X - 1, y).particle_Index <> 240 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 1 & " :::: Se puso la Particula = 240"
                MapData(X - 1, y).particle_Index = 240
                MapInfo.Changed = 1

            End If

            If MapData(X + 1, y - 1).particle_Index <> 241 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X + 1 & ", " & y - 2 & " :::: Se puso la Particula = 241"
                MapData(X + 1, y - 1).particle_Index = 241
                MapInfo.Changed = 1

            End If

            If MapData(X - 1, y - 1).particle_Index <> 240 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 2 & " :::: Se puso la Particula = 240"
                MapData(X - 1, y - 1).particle_Index = 240
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y).particle_Index <> 239 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 239"

            End If

            If MapData(X - 1, y).particle_Index <> 240 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 1 & " :::: Falta la Particula = 240"

            End If

            If MapData(X + 1, y - 1).particle_Index <> 241 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X + 1 & ", " & y - 2 & " :::: Falta la Particula = 241"

            End If

            If MapData(X - 1, y - 1).particle_Index <> 240 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 2 & " :::: Falta la Particula = 240"

            End If

        End If

    End If

    '**************************************************
    '*********************************************************************
    'Candelabros Iglesia 12716 By ReyarB
    '*********************************************************************
    If (MapData(X, y).Graphic(3).grhindex = 12716) Or (MapData(X, y).Graphic(4).grhindex = 12716) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 239 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 239"
                MapData(X, y - 1).particle_Index = 239
                MapInfo.Changed = 1

            End If

            If MapData(X - 1, y - 1).particle_Index <> 240 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 1 & " :::: Se puso la Particula = 240"
                MapData(X - 1, y - 1).particle_Index = 240
                MapInfo.Changed = 1

            End If

            If MapData(X + 1, y - 2).particle_Index <> 241 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X + 1 & ", " & y - 2 & " :::: Se puso la Particula = 241"
                MapData(X + 1, y - 2).particle_Index = 241
                MapInfo.Changed = 1

            End If

            If MapData(X - 1, y - 2).particle_Index <> 240 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 2 & " :::: Se puso la Particula = 240"
                MapData(X - 1, y - 2).particle_Index = 240
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 239 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 239"

            End If

            If MapData(X - 1, y - 1).particle_Index <> 240 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 1 & " :::: Falta la Particula = 240"

            End If

            If MapData(X + 1, y - 2).particle_Index <> 241 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X + 1 & ", " & y - 2 & " :::: Falta la Particula = 241"

            End If

            If MapData(X - 1, y - 2).particle_Index <> 240 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 2 & " :::: Falta la Particula = 240"

            End If

        End If

    End If

    '**************************************************
    '*********************************************************************
    'Candelabros Iglesia 4242 4243 183 By ReyarB
    '*********************************************************************
    If (MapData(X, y).Graphic(3).grhindex = 4243) Or (MapData(X, y).Graphic(4).grhindex = 4243) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 255 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 255"
                MapData(X, y - 1).particle_Index = 255
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 255 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 255"

            End If

        End If

    End If

    If (MapData(X, y).Graphic(3).grhindex = 4242) Or (MapData(X, y).Graphic(4).grhindex = 4242) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 256 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1&; " :::: Se puso la Particula = 256"
                MapData(X, y - 1).particle_Index = 256
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 256 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1&; " :::: Falta la Particula = 256"

            End If

        End If

    End If

    '*********************************************************************
    'Candelabros 3 velas Iglesia 49390 257 258 259 By ReyarB
    '*********************************************************************
    If (MapData(X, y).Graphic(3).grhindex = 49390) Or (MapData(X, y).Graphic(4).grhindex = 49390) Or (MapData(X, y).Graphic(3).grhindex = 49395) Or (MapData(X, y).Graphic( _
            4).grhindex = 49395) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 258 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 258"
                MapData(X, y - 2).particle_Index = 258
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 258 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 258"

            End If

        End If

        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 3).particle_Index <> 259 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 259"
                MapData(X, y - 3).particle_Index = 259
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 3).particle_Index <> 259 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 259"

            End If

        End If

        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 257 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 257"
                MapData(X, y - 1).particle_Index = 257
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 257 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 257"

            End If

        End If

    End If

    '*********************************************************************
    'Candelabros 3 velas Iglesia 49390 257 258 259 By ReyarB
    '*********************************************************************
    If (MapData(X, y).Graphic(3).grhindex = 50806) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 260 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 2 & " :::: Se puso la Particula = 260"
                MapData(X, y - 2).particle_Index = 260
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 260 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 2 & " :::: Falta la Particula = 260"

            End If

        End If

        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 3).particle_Index <> 261 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Se puso la Particula = 261"
                MapData(X, y - 3).particle_Index = 261
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 3).particle_Index <> 261 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Falta la Particula = 261"

            End If

        End If

        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 262 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 262"
                MapData(X, y - 1).particle_Index = 262
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 262 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 262"

            End If

        End If

    End If

    '*********************************************************************
    'Candelabros 3 velas Iglesia 50808 263 264 265 By ReyarB
    '*********************************************************************
    If (MapData(X, y).Graphic(3).grhindex = 50808) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 2).particle_Index <> 263 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 2 & " :::: Se puso la Particula = 263"
                MapData(X, y - 2).particle_Index = 263
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 2).particle_Index <> 263 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 2 & " :::: Falta la Particula = 263"

            End If

        End If

        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 264 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 264"
                MapData(X, y - 1).particle_Index = 264
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 264 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 264"

            End If

        End If

        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 3).particle_Index <> 265 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Se puso la Particula = 265"
                MapData(X, y - 3).particle_Index = 265
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 3).particle_Index <> 265 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Falta la Particula = 265"

            End If

        End If

    End If

    '*********************************************************************
    'Candelabros 3 velas Iglesia 49404 49405  By ReyarB
    '*********************************************************************
    If (MapData(X, y).Graphic(3).grhindex = 49405) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y).particle_Index <> 266 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 266"
                MapData(X, y).particle_Index = 266
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y).particle_Index <> 266 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 266"

            End If

        End If

    End If

    If (MapData(X, y).Graphic(3).grhindex = 49404) Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y).particle_Index <> 268 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 268"
                MapData(X, y).particle_Index = 268
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y).particle_Index <> 268 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 268"

            End If

        End If

    End If

    '*********************************************************************
    'Farol Bander 2640 by ReyarB
    '*********************************************************************
    If MapData(X, y).Graphic(3).grhindex = 2460 Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 3).particle_Index <> 269 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Se puso la Particula = 269"
                MapData(X, y - 3).particle_Index = 269
                MapInfo.Changed = 1

            End If

            If MapData(X - 1, y - 3).particle_Index <> 270 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 3 & " :::: Se puso la Particula = 270"
                MapData(X - 1, y - 3).particle_Index = 270
                MapInfo.Changed = 1

            End If

            If MapData(X, y).Blocked <> 15 Then
                MapData(X, y).Blocked = 15
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 3).particle_Index <> 269 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Falta la Particula = 269"

            End If

            If MapData(X - 1, y - 3).particle_Index <> 270 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 3 & " :::: Falta la Particula = 270"

            End If

        End If

    End If

    '*********************************************************************
    'Gas de Pociones 2093 by ReyarB
    '*********************************************************************
    If MapData(X, y).Graphic(3).grhindex = 2093 Or MapData(X, y).Graphic(3).grhindex = 28223 Then
        If FrmRender.chkFaroles.Value = 1 Then
            If MapData(X, y - 1).particle_Index <> 275 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 275"
                MapData(X, y - 1).particle_Index = 275
                MapInfo.Changed = 1

            End If

            If MapData(X, y).particle_Index <> 276 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 276"
                MapData(X, y).particle_Index = 276
                MapInfo.Changed = 1

            End If

        Else

            If MapData(X, y - 1).particle_Index <> 275 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 275"

            End If

        End If

    End If

    '<EhFooter>
    Exit Sub
Particulas_Err:
    MsgBox Err.Description & vbCrLf & "in WorldEditor.modBloqEspecial.Particulas " & "at line " & Erl, vbExclamation + vbOKOnly, "Application Error"

    Resume Next

    '</EhFooter>
End Sub
