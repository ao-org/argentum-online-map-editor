Attribute VB_Name = "ModCasas"
Option Explicit

Public Sub FixCasas(ByVal X As Integer, ByVal Y As Integer, ByVal handle As Integer, ByVal Norte As Integer, ByVal Sur As Integer, ByVal Este As Integer, ByVal Oeste As Integer)

        Dim BordeX As Integer, BordeY As Integer

        Dim iz     As Integer

        Dim de     As Integer

        Dim ar     As Integer

        Dim ab     As Integer

100     BordeX = 11
102     BordeY = 8

        '        Dim grhIndex As Integer
        '        grhIndex = MapData(X, y).Graphic(3).grhIndex
104     If (MapData(X, Y).Graphic(3).grhindex >= 12747 And MapData(X, Y).Graphic(3).grhindex <= 12750) Or (MapData(X, Y).Graphic(3).grhindex >= 5624 And MapData(X, Y).Graphic( _
                3).grhindex <= 5627) Or (MapData(X, Y).Graphic(3).grhindex >= 50815 And MapData(X, Y).Graphic(3).grhindex <= 50876) Or (MapData(X, Y).Graphic(3).grhindex >= 47629 _
                And MapData(X, Y).Graphic(3).grhindex <= 47692) Or MapData(X, Y).Graphic(3).grhindex = 12286 Or MapData(X, Y).Graphic(3).grhindex = 4602 Or MapData(X, Y).Graphic( _
                3).grhindex = 4603 Or MapData(X, Y).Graphic(3).grhindex = 49546 Or MapData(X, Y).Graphic(3).grhindex = 28223 Or MapData(X, Y).Graphic(3).grhindex = 2093 Or MapData( _
                X, Y).Graphic(3).grhindex = 2460 Or MapData(X, Y).Graphic(3).grhindex = 2407 Or MapData(X, Y).Graphic(3).grhindex = 2408 Or MapData(X, Y).Graphic(3).grhindex = 12213 _
                Or MapData(X, Y).Graphic(3).grhindex = 12137 Or MapData(X, Y).Graphic(3).grhindex = 9217 Or MapData(X, Y).Graphic(3).grhindex = 9218 Or MapData(X, Y).Graphic( _
                3).grhindex = 49550 Or MapData(X, Y).Graphic(3).grhindex = 28085 Or MapData(X, Y).Graphic(3).grhindex = 49549 Or MapData(X, Y).Graphic(3).grhindex = 12198 Or MapData( _
                X, Y).Graphic(3).grhindex = 12199 Or MapData(X, Y).Graphic(3).grhindex = 12122 Or MapData(X, Y).Graphic(3).grhindex = 12123 Or MapData(X, Y).Graphic(3).grhindex = _
                49547 Or MapData(X, Y).Graphic(3).grhindex = 9206 Or MapData(X, Y).Graphic(3).grhindex = 12120 Or MapData(X, Y).Graphic(3).grhindex = 12196 Or MapData(X, Y).Graphic( _
                3).grhindex = 9205 Or MapData(X, Y).Graphic(3).grhindex = 12213 Or MapData(X, Y).Graphic(3).grhindex = 12137 Then

            ' agregar particulas
            Dim Costado As Integer

            Dim i       As Integer

            '***************************************************************************************
            'Bloqeos casas atras
            '***************************************************************************************
106         If MapData(X, Y).Graphic(3).grhindex = 9205 Or MapData(X, Y).Graphic(3).grhindex = 49546 Or MapData(X, Y).Graphic(3).grhindex = 12213 Or MapData(X, Y).Graphic( _
                    3).grhindex = 12137 And MapData(X, Y + 1).Trigger < 50 Then
108             If FrmRender.chkCasas.value = 1 Then

110                 For i = 1 To 8
112                     iz = 0

114                     If FrmRender.IsNorte(X + 4 - i, Y - 1) Then iz = iz + Norte
116                     If FrmRender.IsEste(X + 5 - i, Y) Then iz = iz + Este
118                     If FrmRender.IsOeste(X + 3 - i, Y) Then iz = iz + Oeste
120                     If MapData(X + 4 - i, Y).Blocked <> (1 + iz) And Not MapData(X + 4 - i, Y).Blocked = 15 Then
122                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y & _
                                    " ::::  SE PUEDE SALIR POR ATRAS. Falta bloqueo atras de la casa."
124                         MapData(X + 4 - i, Y).Blocked = (1 + iz)
126                         MapInfo.Changed = 1

                        End If

128                     iz = 0

130                     If FrmRender.IsSur(X + 4 - i, Y + 2) Then iz = iz + Sur
132                     If FrmRender.IsEste(X + 5 - i, Y + 1) Then iz = iz + Este
134                     If FrmRender.IsOeste(X + 3 - i, Y + 1) Then iz = iz + Oeste
136                     If MapData(X + 4 - i, Y + 1).Blocked <> (4 + iz) And Not MapData(X + 4 - i, Y + 1).Blocked = 15 Then
138                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y + 1 & _
                                    " ::::  SE PUEDE ENTRAR POR ATRAS. Falta bloqueo dentro de la casa."
140                         MapData(X + 4 - i, Y + 1).Blocked = 4 + iz
142                         MapInfo.Changed = 1

                        End If

144                     iz = 0
146                 Next i

                Else

148                 For i = 1 To 8
150                     iz = 0

152                     If FrmRender.IsNorte(X + 4 - i, Y - 1) Then iz = iz + Norte
154                     If FrmRender.IsEste(X + 5 - i, Y) Then iz = iz + Este
156                     If FrmRender.IsOeste(X + 3 - i, Y) Then iz = iz + Oeste
158                     If MapData(X + 4 - i, Y).Blocked <> (1 + iz) And Not MapData(X + 4 - i, Y).Blocked = 15 Then
160                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y & _
                                    " ::::  SE PUEDE SALIR POR ATRAS. Falta bloqueo atras de la casa."

                        End If

162                     iz = 0

164                     If FrmRender.IsSur(X + 4 - i, Y + 2) Then iz = iz + Sur
166                     If FrmRender.IsEste(X + 5 - i, Y + 1) Then iz = iz + Este
168                     If FrmRender.IsOeste(X + 3 - i, Y + 1) Then iz = iz + Oeste
170                     If MapData(X + 4 - i, Y + 1).Blocked <> (4 + iz) And Not MapData(X + 4 - i, Y + 1).Blocked = 15 And Not MapData(X + 4 - i, Y + 1).Blocked = 12 And Not _
                                MapData(X + 4 - i, Y + 1).Blocked = 6 Then
172                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y + 1 & _
                                    " ::::  SE PUEDE ENTRAR POR ATRAS. Falta bloqueo dentro de la casa."

                        End If

174                     iz = 0
176                 Next i

                End If

            End If

            '***************************************************************************************
            'Bloqeos casas Paredes DER by ReyarB
            '***************************************************************************************
178         If MapData(X, Y).Graphic(3).grhindex = 9218 Or MapData(X, Y).Graphic(3).grhindex = 49550 Or MapData(X, Y).Graphic(3).grhindex = 12199 Or MapData(X, Y).Graphic( _
                    3).grhindex = 12123 Then
180             If FrmRender.chkCasas.value = 1 Then
182                 iz = 0

184                 For i = 1 To 6

186                     If FrmRender.IsNorte(X, Y + 3 - i) Then iz = iz + Norte
188                     If FrmRender.IsSur(X, Y + 5 - i) Then iz = iz + Sur
190                     If FrmRender.IsEste(X + 1, Y + 4 - i) Then iz = iz + Este
192                     If iz = 16 Then iz = 0
194                     If MapData(X, Y + 4 - i).Blocked <> (2 + iz) And Not MapData(X, Y + 4 - i).Blocked = 15 Then
196                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & Y + 4 - i & _
                                    " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
198                         MapData(X, Y + 4 - i).Blocked = (2 + iz)
200                         MapInfo.Changed = 1

                        End If

202                     iz = 0
                    Next
204                 iz = 0

206                 For i = 1 To 5

208                     If FrmRender.IsNorte(X - 1, Y + 2 - i) Then iz = iz + Norte
210                     If FrmRender.IsSur(X - 1, Y + 4 - i) Then iz = iz + Sur
212                     If FrmRender.IsOeste(X - 2, Y + 3 - i) Then iz = iz + Oeste
214                     If iz = 16 Then iz = 0
216                     If MapData(X - 1, Y + 3 - i).Blocked <> (8 + iz) And Not MapData(X - 1, Y + 3 - i).Blocked = 15 Then
218                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & Y + 3 - i & _
                                    " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
220                         MapData(X - 1, Y + 3 - i).Blocked = 8 + iz
222                         MapInfo.Changed = 1

                        End If

224                     iz = 0
                    Next
                Else
226                 iz = 0

228                 For i = 1 To 6

230                     If FrmRender.IsNorte(X, Y + 3 - i) Then iz = iz + Norte
232                     If FrmRender.IsSur(X, Y + 5 - i) Then iz = iz + Sur
234                     If FrmRender.IsEste(X + 1, Y + 4 - i) Then iz = iz + Este
236                     If iz = 16 Then iz = 0
238                     If MapData(X, Y + 4 - i).Blocked <> (2 + iz) Then
240                         If MapData(X, Y + 4 - i).Blocked = 15 Then Exit Sub
242                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & Y + 4 - i & _
                                    " ::::  SE Puede entrar faltaba bloqueo en la Pared de la casa."

                        End If

244                     iz = 0
                    Next
246                 iz = 0

248                 For i = 1 To 5

250                     If FrmRender.IsNorte(X - 1, Y + 2 - i) Then iz = iz + Norte
252                     If FrmRender.IsSur(X - 1, Y + 4 - i) Then iz = iz + Sur
254                     If FrmRender.IsOeste(X - 2, Y + 3 - i) Then iz = iz + Oeste
256                     If iz = 16 Then iz = 0
258                     If MapData(X - 1, Y + 3 - i).Blocked <> (8 + iz) Then
260                         If MapData(X - 1, Y + 3 - i).Blocked <> 15 Then
262                             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & Y + 3 - i & _
                                        " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

                            End If

                        End If

264                     iz = 0
                    Next

                End If

            End If

            '***************************************************************************************
            'Bloqeos casas Paredes IZQ by ReyarB
            '***************************************************************************************
266         If MapData(X, Y).Graphic(3).grhindex = 9217 Or MapData(X, Y).Graphic(3).grhindex = 49549 Or MapData(X, Y).Graphic(3).grhindex = 12198 Or MapData(X, Y).Graphic( _
                    3).grhindex = 12122 Then
268             If FrmRender.chkCasas.value = 1 Then
270                 iz = 0

272                 For i = 1 To 6

274                     If FrmRender.IsNorte(X, Y + 3 - i) Then iz = iz + Norte
276                     If FrmRender.IsSur(X, Y + 5 - i) Then iz = iz + Sur
278                     If FrmRender.IsOeste(X - 1, Y + 4 - i) Then iz = iz + Oeste
280                     If iz = 16 Then iz = 0
282                     If MapData(X, Y + 4 - i).Blocked <> (8 + iz) And Not MapData(X, Y + 4 - i).Blocked = 15 Then
284                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & Y + 4 - i & _
                                    " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."
286                         MapData(X, Y + 4 - i).Blocked = 8 + iz
288                         MapInfo.Changed = 1

                        End If

290                     iz = 0
                    Next
292                 iz = 0

294                 For i = 1 To 5

296                     If FrmRender.IsNorte(X + 1, Y + 2 - i) Then iz = iz + Norte
298                     If FrmRender.IsSur(X + 1, Y + 4 - i) Then iz = iz + Sur
300                     If FrmRender.IsEste(X + 2, Y + 3 - i) Then iz = iz + Este
302                     If MapData(X + 1, Y + 3 - i).Blocked <> (2 + iz) And Not MapData(X + 1, Y + 3 - i).Blocked = 15 Then
304                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & Y + 3 - i & _
                                    " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."
306                         MapData(X + 1, Y + 3 - i).Blocked = 2 + iz
308                         MapInfo.Changed = 1

                        End If

310                     iz = 0
                    Next
                Else
312                 iz = 0

314                 For i = 1 To 6

316                     If FrmRender.IsNorte(X, Y + 3 - i) Then iz = iz + Norte
318                     If FrmRender.IsSur(X, Y + 5 - i) Then iz = iz + Sur
320                     If FrmRender.IsOeste(X - 1, Y + 4 - i) Then iz = iz + Oeste
322                     If iz = 16 Then iz = 0
324                     If MapData(X, Y + 4 - i).Blocked <> (8 + iz) And Not MapData(X, Y + 4 - i).Blocked = 15 And Not MapData(X, Y + 4 - i).Blocked > 8 Then
326                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & Y + 4 - i & _
                                    " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."

                        End If

328                     iz = 0
                    Next
330                 iz = 0

332                 For i = 1 To 5

334                     If FrmRender.IsSur(X + 1, Y + 4 - i) Then iz = iz + Sur
336                     If FrmRender.IsEste(X + 2, Y + 3 - i) Then iz = iz + Este
338                     If FrmRender.IsNorte(X + 1, Y + 2 - i) Then iz = iz + Norte
340                     If MapData(X + 1, Y + 3 - i).Blocked <> (2 + iz) And Not MapData(X + 1, Y + 3 - i).Blocked = 15 Then
342                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & Y + 3 - i & _
                                    " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."

                        End If

344                     iz = 0
                    Next

                End If

            End If

            '********************************************************************************************
            'Bloqeos casas Frente   49547 9206 12120 12196
            '*******************************************************************************************
346         If MapData(X, Y).Graphic(3).grhindex = 49547 Or MapData(X, Y).Graphic(3).grhindex = 9206 Or MapData(X, Y).Graphic(3).grhindex = 12120 Or MapData(X, Y).Graphic( _
                    3).grhindex = 12196 Then

                Dim BloqAbajo As Integer

348             i = 0

350             If FrmRender.chkCasas.value = 1 Then

352                 For i = 1 To 8

354                     If i = 1 Then BloqAbajo = 15
356                     If i = 2 Then BloqAbajo = 12
358                     If i = 3 Then BloqAbajo = 6
360                     If i = 4 Then BloqAbajo = 12
362                     If i = 5 Then BloqAbajo = 4
364                     If i = 6 Then BloqAbajo = 4
366                     If i = 7 Then BloqAbajo = 4
368                     If i = 8 Then BloqAbajo = 4

                        If FaltaBloqueoCasa(X + 4 - i, Y + 1, BloqAbajo) Then
                            If ObjData(MapData(X + 2, Y).OBJInfo.objindex).Cerrada = 1 Or Not (i = 2 Or i = 3) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y + 1 & _
                                            " :::: SE AGREGA BLOQUEO FALTANTE ADELANTE DE LA CASA."
                                Call AgregarBloqueoCasa(X + 4 - i, Y + 1, BloqAbajo)
                                MapInfo.Changed = 1
                            End If
                        End If

370                     If MapData(X + 4 - i, Y + 1).Blocked <> BloqAbajo Then
372                         If MapData(X + 4 - i, Y + 1).Blocked >= 15 Then
374                             iz = 15 - BloqAbajo
                            Else
376                             iz = MapData(X + 4 - i, Y + 1).Blocked

                            End If

378                         If (MapData(X + 4 - i, Y + 1).Blocked = 4 Or MapData(X + 4 - i, Y + 1).Blocked = 5 Or MapData(X + 4 - i, Y + 1).Blocked = 6 Or MapData(X + 4 - i, Y + _
                                    1).Blocked = 7 Or MapData(X + 4 - i, Y + 1).Blocked = 12 Or MapData(X + 4 - i, Y + 1).Blocked = 13 Or MapData(X + 4 - i, Y + 1).Blocked = 14 Or _
                                    MapData(X + 4 - i, Y + 1).Blocked = 15) Then
380                             iz = MapData(X + 4 - i, Y + 1).Blocked - BloqAbajo

                            End If

382                         If Not (MapData(X + 4 - i, Y + 1).Blocked = 4 Or MapData(X + 4 - i, Y + 1).Blocked = 5 Or MapData(X + 4 - i, Y + 1).Blocked = 6 Or MapData(X + 4 - i, Y + _
                                    1).Blocked = 7 Or MapData(X + 4 - i, Y + 1).Blocked = 12 Or MapData(X + 4 - i, Y + 1).Blocked = 13 Or MapData(X + 4 - i, Y + 1).Blocked = 14 Or _
                                    MapData(X + 4 - i, Y + 1).Blocked = 15) Then
384                             If (ObjData(MapData(X + 2, Y).OBJInfo.objindex).Cerrada = 1 And (i <> 2 Or i <> 3)) Then
386                                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y + 1 & _
                                            " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."
388                                 Call AgregarBloqueoCasa(X + 4 - i, Y + 1, BloqAbajo)
390                                 MapInfo.Changed = 1
                                Else

392                                 If Not (i = 2 Or i = 3) Then Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y + 1 & _
                                            " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."
394                                 If Not (i = 2 Or i = 3) Then
396                                     Call AgregarBloqueoCasa(X + 4 - i, Y + 1, BloqAbajo)
398                                     MapInfo.Changed = 1

                                    End If

                                End If

                            End If

                        End If

400                     If i = 1 Then BloqAbajo = 9
402                     If i = 8 Then BloqAbajo = 3
404                     If i >= 2 And i <= 7 Then BloqAbajo = 1

                        If FaltaBloqueoCasa(X + 4 - i, Y, BloqAbajo) Then
                            If Not (ObjData(MapData(X + 2, Y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y & _
                                            " :::: SE AGREGA BLOQUEO FALTANTE DENTRO DE LA CASA."
                                Call AgregarBloqueoCasa(X + 4 - i, Y, BloqAbajo)
                                MapInfo.Changed = 1
                            End If
                        End If

406                     If MapData(X + 4 - i, Y).Blocked <> BloqAbajo Then
408                         If MapData(X + 4 - i, Y).Blocked >= 15 Then
410                             iz = 15 - BloqAbajo
                            Else

412                             If i = 7 Then
414                                 Debug.Print " es 7"
416                                 iz = MapData(X + 4 - i, Y).Blocked - 1

                                End If

418                             If i = 6 Then
420                                 Debug.Print " es 6"
422                                 iz = MapData(X + 4 - i, Y).Blocked

                                End If

                            End If

424                         If Not ((ObjData(MapData(X + 2, Y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Or MapData(X + 4 - i, Y).Blocked = 4 Or MapData(X + 4 - i, _
                                    Y).Blocked = 3 Or MapData(X + 4 - i, Y + 1).Blocked = 5 Or MapData(X + 4 - i, Y).Blocked = 6 Or MapData(X + 4 - i, Y + 1).Blocked = 4 Or MapData( _
                                    X + 4 - i, Y + 1).Blocked = 7 Or MapData(X + 4 - i, Y + 1).Blocked = 12 Or MapData(X + 4 - i, Y + 1).Blocked = 13 Or MapData(X + 4 - i, Y + _
                                    1).Blocked = 14 Or MapData(X + 4 - i, Y + 1).Blocked = 15) Then
426                             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y & _
                                        " ::::  SE PUEDE ENTRAR POR ADELANTE. Se coloca bloqueo "
428                             MapInfo.Changed = 1
430                             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y & _
                                        " ::::  SE PUEDE ENTRAR POR ADELANTE. Se coloca bloqueo "
                            Else

432                             If Not (i = 2 Or i = 3) Then
434                                 Call AgregarBloqueoCasa(X + 4 - i, Y, BloqAbajo)
436                                 MapInfo.Changed = 1

                                End If

438                             If Not ((ObjData(MapData(X + 2, Y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Or MapData(X + 4 - i, Y).Blocked = 4 Or MapData(X + 4 - i, _
                                        Y).Blocked = 3 Or MapData(X + 4 - i, Y + 1).Blocked = 5 Or MapData(X + 4 - i, Y).Blocked = 6 Or MapData(X + 4 - i, Y + 1).Blocked = 4 Or _
                                        MapData(X + 4 - i, Y + 1).Blocked = 7 Or MapData(X + 4 - i, Y + 1).Blocked = 12 Or MapData(X + 4 - i, Y + 1).Blocked = 13 Or MapData(X + 4 - _
                                        i, Y + 1).Blocked = 14 Or MapData(X + 4 - i, Y + 1).Blocked = 15) Then
440                                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y & _
                                            " ::::  SE PUEDE ENTRAR POR ADELANTE. Falta bloqueo dentro de la casa."

                                End If

                            End If

                        End If

442                 Next i

                Else

444                 For i = 1 To 8

446                     If i = 1 Then BloqAbajo = 15
448                     If i = 2 Then BloqAbajo = 12
450                     If i = 3 Then BloqAbajo = 6
452                     If i = 4 Then BloqAbajo = 12
454                     If i = 5 Then BloqAbajo = 4
456                     If i = 6 Then BloqAbajo = 4
458                     If i = 7 Then BloqAbajo = 4
460                     If i = 8 Then BloqAbajo = 4
462                     If MapData(X + 4 - i, Y + 1).Blocked <> BloqAbajo Then
464                         If MapData(X + 4 - i, Y + 1).Blocked >= 15 Then
466                             iz = 15 - BloqAbajo
                            Else
468                             iz = MapData(X + 4 - i, Y + 1).Blocked

                            End If

470                         If (MapData(X + 4 - i, Y + 1).Blocked = 4 Or MapData(X + 4 - i, Y + 1).Blocked = 5 Or MapData(X + 4 - i, Y + 1).Blocked = 6 Or MapData(X + 4 - i, Y + _
                                    1).Blocked = 7 Or MapData(X + 4 - i, Y + 1).Blocked = 12 Or MapData(X + 4 - i, Y + 1).Blocked = 13 Or MapData(X + 4 - i, Y + 1).Blocked = 14 Or _
                                    MapData(X + 4 - i, Y + 1).Blocked = 15) Then
472                             iz = MapData(X + 4 - i, Y + 1).Blocked - BloqAbajo

                            End If

474                         If Not (MapData(X + 4 - i, Y + 1).Blocked = 4 Or MapData(X + 4 - i, Y + 1).Blocked = 5 Or MapData(X + 4 - i, Y + 1).Blocked = 6 Or MapData(X + 4 - i, Y + _
                                    1).Blocked = 7 Or MapData(X + 4 - i, Y + 1).Blocked = 12 Or MapData(X + 4 - i, Y + 1).Blocked = 13 Or MapData(X + 4 - i, Y + 1).Blocked = 14 Or _
                                    MapData(X + 4 - i, Y + 1).Blocked = 15) Then
476                             If (ObjData(MapData(X + 2, Y).OBJInfo.objindex).Cerrada = 1 And (i <> 2 Or i <> 3)) Then
478                                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y + 1 & _
                                            " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."
                                Else

480                                 If Not (i = 2 Or i = 3) Then Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y + 1 & _
                                            " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."

                                End If

                            End If

                        End If

482                     If i = 1 Then BloqAbajo = 9
484                     If i = 8 Then BloqAbajo = 3
486                     If i >= 2 And i <= 7 Then BloqAbajo = 1
488                     If MapData(X + 4 - i, Y).Blocked <> BloqAbajo Then
490                         If MapData(X + 4 - i, Y).Blocked >= 15 Then
492                             iz = 15 - BloqAbajo
                            Else
494                             iz = MapData(X + 4 - i, Y).Blocked

                            End If

496                         If Not ((ObjData(MapData(X + 2, Y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Or MapData(X + 4 - i, Y).Blocked = 4 Or MapData(X + 4 - i, _
                                    Y).Blocked = 3 Or MapData(X + 4 - i, Y + 1).Blocked = 5 Or MapData(X + 4 - i, Y).Blocked = 6 Or MapData(X + 4 - i, Y + 1).Blocked = 4 Or MapData( _
                                    X + 4 - i, Y + 1).Blocked = 7 Or MapData(X + 4 - i, Y + 1).Blocked = 12 Or MapData(X + 4 - i, Y + 1).Blocked = 13 Or MapData(X + 4 - i, Y + _
                                    1).Blocked = 14 Or MapData(X + 4 - i, Y + 1).Blocked = 15) Then
498                             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & Y & _
                                        " ::::  SE PUEDE ENTRAR POR ADELANTE. Falta bloqueo dentro de la casa."

                            End If

                        End If

500                 Next i

                End If

            End If

            '*********************************************************************
            'Hogar a leña de casas grh 49546,12213 by ReyarB
            '*********************************************************************
502         If ((MapData(X, Y).Graphic(3).grhindex = 49546 Or MapData(X, Y).Graphic(3).grhindex = 9205 Or MapData(X, Y).Graphic(3).grhindex = 12213 Or MapData(X, Y).Graphic( _
                    3).grhindex = 12137) And MapData(X, Y + 1).Trigger < 50) Then
504             If FrmRender.chkCasas.value = 1 Then
506                 If MapData(X - 3, Y).particle_Index <> 250 Then
508                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Particula: " & X - 3 & ", " & Y & " :::: Se puso la Particula = 250"
510                     MapData(X - 3, Y).particle_Index = 250
512                     MapInfo.Changed = 1

                    End If

514                 If MapData(X - 3, Y - 2).particle_Index <> 180 Then
                Call FrmRender.HogarLena(X, Y, MapData(X, Y).Graphic(3).grhindex, MapData(X, Y).particle_Index)
518                     MapData(X - 3, Y - 2).particle_Index = 180
520                     MapInfo.Changed = 1

                    End If

                Else

522                 If MapData(X - 3, Y).particle_Index <> 250 Then
524                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Particula: " & X - 3 & ", " & Y & " :::: FALTA la Particula = 250"

                    End If

526                 If MapData(X - 3, Y - 2).particle_Index <> 180 Then
528                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Particula: " & X - 3 & ", " & Y - 2 & " :::: FALTA la Particula = 180"

                    End If

                End If

            End If

530         If ((MapData(X, Y).Graphic(3).grhindex = 2407 Or MapData(X, Y).Graphic(3).grhindex = 2408) And MapData(X, Y).Trigger < 50) Then
                Call FrmRender.HogarLena(X, Y, MapData(X, Y).Graphic(3).grhindex, MapData(X, Y).particle_Index)

            End If

            '***************************************************************************************
            'Carteles de casas by ReyarB bloq parcial en X,Y X,Y-1
            '***************************************************************************************
534         If (MapData(X, Y).Graphic(3).grhindex >= 50815 And MapData(X, Y).Graphic(3).grhindex <= 50876) Or (MapData(X, Y).Graphic(3).grhindex >= 47629 And MapData(X, Y).Graphic( _
                    3).grhindex <= 47692) Then
536             If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
538                 If FrmRender.chkCarteles.value = 1 Then
540                     iz = 0

542                     If FrmRender.IsNorte(X, Y - 1) Then iz = iz + Norte
544                     If FrmRender.IsEste(X + 1, Y) Then iz = iz + Este
546                     If FrmRender.IsOeste(X - 1, Y) Then iz = iz + Oeste
548                     If (MapData(X, Y).Blocked <> 1 + iz) Then
550                         MapData(X, Y).Blocked = 1 + iz
552                         MapInfo.Changed = 1
554                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Cartel: " & X & ", " & Y & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic(3).grhindex & _
                                    " ya fue puesto."

                        End If

556                     iz = 0

558                     If FrmRender.IsSur(X, Y + 2) Then iz = iz + Sur
560                     If FrmRender.IsOeste(X - 1, Y + 1) Then iz = iz + Oeste
562                     If FrmRender.IsEste(X + 1, Y + 1) Then iz = iz + Este
564                     If (MapData(X, Y + 1).Blocked <> 4 + iz) Then
566                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Cartel: " & X & ", " & Y + 1 & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic( _
                                    3).grhindex & " ya fue puesto."
568                         MapData(X, Y + 1).Blocked = 4 + iz
570                         MapInfo.Changed = 1

                        End If

                    Else
572                     iz = 0

574                     If FrmRender.IsNorte(X, Y - 1) Then iz = iz + Norte
576                     If FrmRender.IsEste(X + 1, Y) Then iz = iz + Este
578                     If FrmRender.IsOeste(X - 1, Y) Then iz = iz + Oeste
580                     If (MapData(X, Y).Blocked <> 1 + iz) Then
582                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Cartel: " & X & ", " & Y & " :::: Falta Bloqueo " & MapData(X, Y).Graphic(3).grhindex

                        End If

584                     iz = 0

586                     If FrmRender.IsSur(X, Y + 2) Then iz = iz + Sur
588                     If FrmRender.IsOeste(X - 1, Y + 1) Then iz = iz + Oeste
590                     If FrmRender.IsEste(X + 1, Y + 1) Then iz = iz + Este
592                     If (MapData(X, Y + 1).Blocked <> 4 + iz) Then
594                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Cartel: " & X & ", " & Y + 1 & " :::: Falta Bloqueo " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

596         iz = 0
598         de = 0
600         ar = 0
602         ab = 0

        End If

604     If MapData(X, Y).Graphic(2).grhindex = 14294 Then

            '            Print #handle, FrmMain.MapPest(4).Caption & ",  Sotano de casas, " & MapData(X - 1, y).TileExit.Map
606         If FrmRender.chkCasas = 1 Then 'ReyarB Casas Escalera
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
608             MapData(X + 1, Y).Blocked = 2
610             MapData(X + 1, Y - 1).Blocked = 2
612             MapData(X + 1, Y - 2).Blocked = 2
614             MapData(X + 1, Y - 3).Blocked = 2
616             MapData(X, Y).Blocked = 8
618             MapData(X, Y - 1).Blocked = 8
620             MapData(X, Y - 2).Blocked = 8
622             MapData(X, Y - 3).Blocked = 8
624             MapData(X - 1, Y).Blocked = 3
626             MapData(X - 1, Y - 1).Blocked = 2
628             MapData(X - 1, Y - 2).Blocked = 2
630             MapData(X - 1, Y - 3).Blocked = 2
632             MapData(X, Y).Blocked = 9
634             MapInfo.Changed = 1
            Else

                'informe de traslados de sotanos
636             If FrmRender.InfoTrasladoSotano.value = True Then
638                 Print #handle, FrmMain.MapPest(4).Caption & ",  Sotano de casas, " & MapData(X - 1, Y).TileExit.Map & " X=" & MapData(X - 1, Y).TileExit.X & " X=" & MapData(X - _
                            1, Y).TileExit.Y

                End If

            End If

        End If

End Sub


Private Sub AgregarBloqueoCasa(ByVal X As Long, ByVal Y As Long, ByVal blockMask As Integer)

    MapData(X, Y).Blocked = (MapData(X, Y).Blocked Or blockMask) And &HF

    If MapData(X, Y).Blocked = 0 Then MapData(X, Y).Blocked = blockMask And &HF

End Sub

Private Function FaltaBloqueoCasa(ByVal X As Long, ByVal Y As Long, ByVal blockMask As Integer) As Boolean

    FaltaBloqueoCasa = ((MapData(X, Y).Blocked And blockMask) <> (blockMask And &HF))

End Function
