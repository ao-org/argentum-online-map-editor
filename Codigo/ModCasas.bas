Attribute VB_Name = "ModCasas"
Option Explicit

Public Sub FixCasas(ByVal X As Integer, _
                    ByVal y As Integer, _
                    ByVal handle As Integer, _
                    ByVal Norte As Integer, _
                    ByVal Sur As Integer, _
                    ByVal Este As Integer, _
                    ByVal Oeste As Integer)
        Dim BordeX As Integer, BordeY As Integer
        Dim iz     As Integer
        Dim de     As Integer
        Dim ar     As Integer
        Dim ab     As Integer
100     BordeX = 11
102     BordeY = 8
        '        Dim grhIndex As Integer
        '        grhIndex = MapData(X, y).Graphic(3).grhIndex


104     If (MapData(X, y).Graphic(3).grhindex >= 12747 And MapData(X, y).Graphic(3).grhindex <= 12750) Or (MapData(X, y).Graphic(3).grhindex >= 5624 And MapData(X, y).Graphic(3).grhindex <= 5627) Or (MapData(X, y).Graphic(3).grhindex >= 50815 And MapData(X, y).Graphic(3).grhindex <= 50876) Or (MapData(X, y).Graphic(3).grhindex >= 47629 And MapData(X, y).Graphic(3).grhindex <= 47692) Or _
           MapData(X, y).Graphic(3).grhindex = 12286 Or MapData(X, y).Graphic(3).grhindex = 4602 Or MapData(X, y).Graphic(3).grhindex = 4603 Or MapData(X, y).Graphic(3).grhindex = 49546 Or MapData(X, y).Graphic(3).grhindex = 28223 Or _
           MapData(X, y).Graphic(3).grhindex = 2093 Or MapData(X, y).Graphic(3).grhindex = 2460 Or MapData(X, y).Graphic(3).grhindex = 2407 Or MapData(X, y).Graphic(3).grhindex = 2408 Or MapData(X, y).Graphic(3).grhindex = 12213 Or MapData(X, y).Graphic(3).grhindex = 12137 Or _
           MapData(X, y).Graphic(3).grhindex = 9217 Or MapData(X, y).Graphic(3).grhindex = 9218 Or MapData(X, y).Graphic(3).grhindex = 49550 Or _
           MapData(X, y).Graphic(3).grhindex = 28085 Or MapData(X, y).Graphic(3).grhindex = 49549 Or MapData(X, y).Graphic(3).grhindex = 12198 Or _
           MapData(X, y).Graphic(3).grhindex = 12199 Or MapData(X, y).Graphic(3).grhindex = 12122 Or MapData(X, y).Graphic(3).grhindex = 12123 Or _
           MapData(X, y).Graphic(3).grhindex = 49547 Or MapData(X, y).Graphic(3).grhindex = 9206 Or MapData(X, y).Graphic(3).grhindex = 12120 Or _
           MapData(X, y).Graphic(3).grhindex = 12196 Or MapData(X, y).Graphic(3).grhindex = 9205 Or MapData(X, y).Graphic(3).grhindex = 12213 Or _
           MapData(X, y).Graphic(3).grhindex = 12137 Then
            ' agregar particulas
            Dim Costado As Integer
            Dim i       As Integer

            '***************************************************************************************
            'Bloqeos casas atras
            '***************************************************************************************
106         If MapData(X, y).Graphic(3).grhindex = 9205 Or MapData(X, y).Graphic(3).grhindex = 49546 Or MapData(X, y).Graphic(3).grhindex = 12213 Or MapData(X, y).Graphic(3).grhindex = 12137 And MapData(X, y + 1).Trigger < 50 Then
108             If FrmRender.chkCasas.Value = 1 Then

110                 For i = 1 To 8
112                     iz = 0

114                     If FrmRender.IsNorte(X + 4 - i, y - 1) Then iz = iz + Norte
116                     If FrmRender.IsEste(X + 5 - i, y) Then iz = iz + Este
118                     If FrmRender.IsOeste(X + 3 - i, y) Then iz = iz + Oeste
120                     If MapData(X + 4 - i, y).Blocked <> (1 + iz) And Not MapData(X + 4 - i, y).Blocked = 15 Then
122                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & " ::::  SE PUEDE SALIR POR ATRAS. Falta bloqueo atras de la casa."
124                         MapData(X + 4 - i, y).Blocked = (1 + iz)
126                         MapInfo.Changed = 1

                        End If

128                     iz = 0

130                     If FrmRender.IsSur(X + 4 - i, y + 2) Then iz = iz + Sur
132                     If FrmRender.IsEste(X + 5 - i, y + 1) Then iz = iz + Este
134                     If FrmRender.IsOeste(X + 3 - i, y + 1) Then iz = iz + Oeste
136                     If MapData(X + 4 - i, y + 1).Blocked <> (4 + iz) And Not MapData(X + 4 - i, y + 1).Blocked = 15 Then
138                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & " ::::  SE PUEDE ENTRAR POR ATRAS. Falta bloqueo dentro de la casa."
140                         MapData(X + 4 - i, y + 1).Blocked = 4 + iz
142                         MapInfo.Changed = 1

                        End If

144                     iz = 0
146                 Next i

                Else

148                 For i = 1 To 8
150                     iz = 0

152                     If FrmRender.IsNorte(X + 4 - i, y - 1) Then iz = iz + Norte
154                     If FrmRender.IsEste(X + 5 - i, y) Then iz = iz + Este
156                     If FrmRender.IsOeste(X + 3 - i, y) Then iz = iz + Oeste
158                     If MapData(X + 4 - i, y).Blocked <> (1 + iz) And Not MapData(X + 4 - i, y).Blocked = 15 Then
160                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & " ::::  SE PUEDE SALIR POR ATRAS. Falta bloqueo atras de la casa."

                        End If

162                     iz = 0

164                     If FrmRender.IsSur(X + 4 - i, y + 2) Then iz = iz + Sur
166                     If FrmRender.IsEste(X + 5 - i, y + 1) Then iz = iz + Este
168                     If FrmRender.IsOeste(X + 3 - i, y + 1) Then iz = iz + Oeste
170                     If MapData(X + 4 - i, y + 1).Blocked <> (4 + iz) And Not MapData(X + 4 - i, y + 1).Blocked = 15 And Not MapData(X + 4 - i, y + 1).Blocked = 12 And Not MapData(X + 4 - i, y + 1).Blocked = 6 Then
172                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & " ::::  SE PUEDE ENTRAR POR ATRAS. Falta bloqueo dentro de la casa."

                        End If

174                     iz = 0
176                 Next i

                End If

            End If

            '***************************************************************************************
            'Bloqeos casas Paredes DER by ReyarB
            '***************************************************************************************
178         If MapData(X, y).Graphic(3).grhindex = 9218 Or MapData(X, y).Graphic(3).grhindex = 49550 Or MapData(X, y).Graphic(3).grhindex = 12199 Or MapData(X, y).Graphic(3).grhindex = 12123 Then
180             If FrmRender.chkCasas.Value = 1 Then
182                 iz = 0

184                 For i = 1 To 6

186                     If FrmRender.IsNorte(X, y + 3 - i) Then iz = iz + Norte
188                     If FrmRender.IsSur(X, y + 5 - i) Then iz = iz + Sur
190                     If FrmRender.IsEste(X + 1, y + 4 - i) Then iz = iz + Este
192                     If iz = 16 Then iz = 0
194                     If MapData(X, y + 4 - i).Blocked <> (2 + iz) And Not MapData(X, y + 4 - i).Blocked = 15 Then
196                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y + 4 - i & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
198                         MapData(X, y + 4 - i).Blocked = (2 + iz)
200                         MapInfo.Changed = 1

                        End If

202                     iz = 0
                    Next
204                 iz = 0

206                 For i = 1 To 5

208                     If FrmRender.IsNorte(X - 1, y + 2 - i) Then iz = iz + Norte
210                     If FrmRender.IsSur(X - 1, y + 4 - i) Then iz = iz + Sur
212                     If FrmRender.IsOeste(X - 2, y + 3 - i) Then iz = iz + Oeste
214                     If iz = 16 Then iz = 0
216                     If MapData(X - 1, y + 3 - i).Blocked <> (8 + iz) And Not MapData(X - 1, y + 3 - i).Blocked = 15 Then
218                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & y + 3 - i & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
220                         MapData(X - 1, y + 3 - i).Blocked = 8 + iz
222                         MapInfo.Changed = 1

                        End If

224                     iz = 0
                    Next
                Else
226                 iz = 0

228                 For i = 1 To 6

230                     If FrmRender.IsNorte(X, y + 3 - i) Then iz = iz + Norte
232                     If FrmRender.IsSur(X, y + 5 - i) Then iz = iz + Sur
234                     If FrmRender.IsEste(X + 1, y + 4 - i) Then iz = iz + Este
236                     If iz = 16 Then iz = 0
238                     If MapData(X, y + 4 - i).Blocked <> (2 + iz) Then
240                         If MapData(X, y + 4 - i).Blocked = 15 Then Exit Sub
242                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y + 4 - i & " ::::  SE Puede entrar faltaba bloqueo en la Pared de la casa."

                        End If

244                     iz = 0
                    Next
246                 iz = 0

248                 For i = 1 To 5

250                     If FrmRender.IsNorte(X - 1, y + 2 - i) Then iz = iz + Norte
252                     If FrmRender.IsSur(X - 1, y + 4 - i) Then iz = iz + Sur
254                     If FrmRender.IsOeste(X - 2, y + 3 - i) Then iz = iz + Oeste
256                     If iz = 16 Then iz = 0
258                     If MapData(X - 1, y + 3 - i).Blocked <> (8 + iz) Then
260                         If MapData(X - 1, y + 3 - i).Blocked <> 15 Then
262                             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & y + 3 - i & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

                            End If

                        End If

264                     iz = 0
                    Next

                End If

            End If

            '***************************************************************************************
            'Bloqeos casas Paredes IZQ by ReyarB
            '***************************************************************************************
266         If MapData(X, y).Graphic(3).grhindex = 9217 Or MapData(X, y).Graphic(3).grhindex = 49549 Or MapData(X, y).Graphic(3).grhindex = 12198 Or MapData(X, y).Graphic(3).grhindex = 12122 Then
268             If FrmRender.chkCasas.Value = 1 Then
270                 iz = 0

272                 For i = 1 To 6

274                     If FrmRender.IsNorte(X, y + 3 - i) Then iz = iz + Norte
276                     If FrmRender.IsSur(X, y + 5 - i) Then iz = iz + Sur
278                     If FrmRender.IsOeste(X - 1, y + 4 - i) Then iz = iz + Oeste
280                     If iz = 16 Then iz = 0
282                     If MapData(X, y + 4 - i).Blocked <> (8 + iz) And Not MapData(X, y + 4 - i).Blocked = 15 Then
284                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y + 4 - i & " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."
286                         MapData(X, y + 4 - i).Blocked = 8 + iz
288                         MapInfo.Changed = 1

                        End If

290                     iz = 0
                    Next
292                 iz = 0

294                 For i = 1 To 5

296                     If FrmRender.IsNorte(X + 1, y + 2 - i) Then iz = iz + Norte
298                     If FrmRender.IsSur(X + 1, y + 4 - i) Then iz = iz + Sur
300                     If FrmRender.IsEste(X + 2, y + 3 - i) Then iz = iz + Este
302                     If MapData(X + 1, y + 3 - i).Blocked <> (2 + iz) And Not MapData(X + 1, y + 3 - i).Blocked = 15 Then
304                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & y + 3 - i & " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."
306                         MapData(X + 1, y + 3 - i).Blocked = 2 + iz
308                         MapInfo.Changed = 1

                        End If

310                     iz = 0
                    Next
                Else
312                 iz = 0

314                 For i = 1 To 6

316                     If FrmRender.IsNorte(X, y + 3 - i) Then iz = iz + Norte
318                     If FrmRender.IsSur(X, y + 5 - i) Then iz = iz + Sur
320                     If FrmRender.IsOeste(X - 1, y + 4 - i) Then iz = iz + Oeste
322                     If iz = 16 Then iz = 0
324                     If MapData(X, y + 4 - i).Blocked <> (8 + iz) And Not MapData(X, y + 4 - i).Blocked = 15 And Not MapData(X, y + 4 - i).Blocked > 8 Then
326                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y + 4 - i & " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."

                        End If

328                     iz = 0
                    Next
330                 iz = 0

332                 For i = 1 To 5

334                     If FrmRender.IsSur(X + 1, y + 4 - i) Then iz = iz + Sur
336                     If FrmRender.IsEste(X + 2, y + 3 - i) Then iz = iz + Este
338                     If FrmRender.IsNorte(X + 1, y + 2 - i) Then iz = iz + Norte
340                     If MapData(X + 1, y + 3 - i).Blocked <> (2 + iz) And Not MapData(X + 1, y + 3 - i).Blocked = 15 Then
342                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & y + 3 - i & " ::::  SE PUEDE Entrar Falta bloqueo en la Pared de la casa."

                        End If

344                     iz = 0
                    Next

                End If

            End If

            '********************************************************************************************
            'Bloqeos casas Frente   49547 9206 12120 12196
            '*******************************************************************************************
346         If MapData(X, y).Graphic(3).grhindex = 49547 Or MapData(X, y).Graphic(3).grhindex = 9206 Or MapData(X, y).Graphic(3).grhindex = 12120 Or MapData(X, y).Graphic(3).grhindex = 12196 Then
                Dim BloqAbajo As Integer
348             i = 0

350             If FrmRender.chkCasas.Value = 1 Then

352                 For i = 1 To 8

354                     If i = 1 Then BloqAbajo = 15
356                     If i = 2 Then BloqAbajo = 12
358                     If i = 3 Then BloqAbajo = 6
360                     If i = 4 Then BloqAbajo = 12
362                     If i = 5 Then BloqAbajo = 4
364                     If i = 6 Then BloqAbajo = 4
366                     If i = 7 Then BloqAbajo = 4
368                     If i = 8 Then BloqAbajo = 4
370                     If MapData(X + 4 - i, y + 1).Blocked <> BloqAbajo Then
372                         If MapData(X + 4 - i, y + 1).Blocked >= 15 Then
374                             iz = 15 - BloqAbajo
                            Else
376                             iz = MapData(X + 4 - i, y + 1).Blocked

                            End If

378                         If (MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y + 1).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
380                             iz = MapData(X + 4 - i, y + 1).Blocked - BloqAbajo

                            End If

382                         If Not (MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y + 1).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
384                             If (ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 1 And (i <> 2 Or i <> 3)) Then
386                                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."
388                                 MapData(X + 4 - i, y + 1).Blocked = (BloqAbajo + iz)
390                                 MapInfo.Changed = 1
                                Else

392                                 If Not (i = 2 Or i = 3) Then Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."
394                                 If Not (i = 2 Or i = 3) Then
396                                     MapData(X + 4 - i, y + 1).Blocked = (BloqAbajo + iz)
398                                     MapInfo.Changed = 1

                                    End If

                                End If

                            End If

                        End If

400                     If i = 1 Then BloqAbajo = 9
402                     If i = 8 Then BloqAbajo = 3
404                     If i >= 2 And i <= 7 Then BloqAbajo = 1
406                     If MapData(X + 4 - i, y).Blocked <> BloqAbajo Then
408                         If MapData(X + 4 - i, y).Blocked >= 15 Then
410                             iz = 15 - BloqAbajo
                            Else
412                             iz = MapData(X + 4 - i, y).Blocked

                            End If

414                         If Not ((ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Or MapData(X + 4 - i, y).Blocked = 4 Or MapData(X + 4 - i, y).Blocked = 3 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
416                             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & " ::::  SE PUEDE ENTRAR POR ADELANTE. Se coloca bloqueo "
418                             MapInfo.Changed = 1
420                             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & " ::::  SE PUEDE ENTRAR POR ADELANTE. Se coloca bloqueo "
                            Else

422                             If Not (i = 2 Or i = 3) Then
424                                 MapData(X + 4 - i, y).Blocked = (BloqAbajo + iz)
426                                 MapInfo.Changed = 1

                                End If

428                             If Not ((ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Or MapData(X + 4 - i, y).Blocked = 4 Or MapData(X + 4 - i, y).Blocked = 3 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
430                                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & " ::::  SE PUEDE ENTRAR POR ADELANTE. Falta bloqueo dentro de la casa."

                                End If

                            End If

                        End If

432                 Next i

                Else

434                 For i = 1 To 8

436                     If i = 1 Then BloqAbajo = 15
438                     If i = 2 Then BloqAbajo = 12
440                     If i = 3 Then BloqAbajo = 6
442                     If i = 4 Then BloqAbajo = 12
444                     If i = 5 Then BloqAbajo = 4
446                     If i = 6 Then BloqAbajo = 4
448                     If i = 7 Then BloqAbajo = 4
450                     If i = 8 Then BloqAbajo = 4
452                     If MapData(X + 4 - i, y + 1).Blocked <> BloqAbajo Then
454                         If MapData(X + 4 - i, y + 1).Blocked >= 15 Then
456                             iz = 15 - BloqAbajo
                            Else
458                             iz = MapData(X + 4 - i, y + 1).Blocked

                            End If

460                         If (MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y + 1).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
462                             iz = MapData(X + 4 - i, y + 1).Blocked - BloqAbajo

                            End If

464                         If Not (MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y + 1).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
466                             If (ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 1 And (i <> 2 Or i <> 3)) Then
468                                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."
                                Else

470                                 If Not (i = 2 Or i = 3) Then Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y + 1 & " ::::  SE PUEDE SALIR. Falta bloqueo adelante de la casa."

                                End If

                            End If

                        End If

472                     If i = 1 Then BloqAbajo = 9
474                     If i = 8 Then BloqAbajo = 3
476                     If i >= 2 And i <= 7 Then BloqAbajo = 1
478                     If MapData(X + 4 - i, y).Blocked <> BloqAbajo Then
480                         If MapData(X + 4 - i, y).Blocked >= 15 Then
482                             iz = 15 - BloqAbajo
                            Else
484                             iz = MapData(X + 4 - i, y).Blocked

                            End If

486                         If Not ((ObjData(MapData(X + 2, y).OBJInfo.objindex).Cerrada = 0 And (i = 2 Or i = 3)) Or MapData(X + 4 - i, y).Blocked = 4 Or MapData(X + 4 - i, y).Blocked = 3 Or MapData(X + 4 - i, y + 1).Blocked = 5 Or MapData(X + 4 - i, y).Blocked = 6 Or MapData(X + 4 - i, y + 1).Blocked = 4 Or MapData(X + 4 - i, y + 1).Blocked = 7 Or MapData(X + 4 - i, y + 1).Blocked = 12 Or MapData(X + 4 - i, y + 1).Blocked = 13 Or MapData(X + 4 - i, y + 1).Blocked = 14 Or MapData(X + 4 - i, y + 1).Blocked = 15) Then
488                             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 4 - i & ", " & y & " ::::  SE PUEDE ENTRAR POR ADELANTE. Falta bloqueo dentro de la casa."

                            End If

                        End If

490                 Next i

                End If

            End If

            '*********************************************************************
            'Hogar a leña de casas grh 49546,12213 by ReyarB
            '*********************************************************************
492         If ((MapData(X, y).Graphic(3).grhindex = 49546 Or MapData(X, y).Graphic(3).grhindex = 9205 Or MapData(X, y).Graphic(3).grhindex = 12213 Or MapData(X, y).Graphic(3).grhindex = 12137) And MapData(X, y + 1).Trigger < 50) Then
494             If FrmRender.chkCasas.Value = 1 Then
496                 If MapData(X - 3, y).particle_Index <> 250 Then
498                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 3 & ", " & y & " :::: Se puso la Particula = 250"
500                     MapData(X - 3, y).particle_Index = 250
502                     MapInfo.Changed = 1

                    End If

504                 If MapData(X - 3, y - 2).particle_Index <> 180 Then
506                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 3 & ", " & y - 2 & " :::: Se puso la Particula = 180"
508                     MapData(X - 3, y - 2).particle_Index = 180
510                     MapInfo.Changed = 1

                    End If

                Else

512                 If MapData(X - 3, y).particle_Index <> 250 Then
514                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 3 & ", " & y & " :::: FALTA la Particula = 250"

                    End If

516                 If MapData(X - 3, y - 2).particle_Index <> 180 Then
518                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 3 & ", " & y - 2 & " :::: FALTA la Particula = 180"

                    End If

                End If

            End If

520         If ((MapData(X, y).Graphic(3).grhindex = 2407 Or MapData(X, y).Graphic(3).grhindex = 2408) And MapData(X, y).Trigger < 50) Then
522             Call FrmRender.HogarLeña(X, y, MapData(X, y).Graphic(3).grhindex, MapData(X, y).particle_Index)

            End If

            '***************************************************************************************
            'Carteles de casas by ReyarB bloq parcial en X,Y X,Y-1
            '***************************************************************************************
524         If (MapData(X, y).Graphic(3).grhindex >= 50815 And MapData(X, y).Graphic(3).grhindex <= 50876) Or (MapData(X, y).Graphic(3).grhindex >= 47629 And MapData(X, y).Graphic(3).grhindex <= 47692) Then
526             If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
528                 If FrmRender.chkCarteles.Value = 1 Then
530                     iz = 0

532                     If FrmRender.IsNorte(X, y - 1) Then iz = iz + Norte
534                     If FrmRender.IsEste(X + 1, y) Then iz = iz + Este
536                     If FrmRender.IsOeste(X - 1, y) Then iz = iz + Oeste
538                     If (MapData(X, y).Blocked <> 1 + iz) Then
540                         MapData(X, y).Blocked = 1 + iz
542                         MapInfo.Changed = 1
544                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."

                        End If

546                     iz = 0

548                     If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
550                     If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
552                     If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este
554                     If (MapData(X, y + 1).Blocked <> 4 + iz) Then
556                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y + 1 & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
558                         MapData(X, y + 1).Blocked = 4 + iz
560                         MapInfo.Changed = 1

                        End If

                    Else
562                     iz = 0

564                     If FrmRender.IsNorte(X, y - 1) Then iz = iz + Norte
566                     If FrmRender.IsEste(X + 1, y) Then iz = iz + Este
568                     If FrmRender.IsOeste(X - 1, y) Then iz = iz + Oeste
570                     If (MapData(X, y).Blocked <> 1 + iz) Then
572                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y & " :::: Falta Bloqueo " & MapData(X, y).Graphic(3).grhindex

                        End If

574                     iz = 0

576                     If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
578                     If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
580                     If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este
582                     If (MapData(X, y + 1).Blocked <> 4 + iz) Then
584                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y + 1 & " :::: Falta Bloqueo " & MapData(X, y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

586         iz = 0
588         de = 0
590         ar = 0
592         ab = 0

        End If

594     If MapData(X, y).Graphic(2).grhindex = 14294 Then

            '            Print #handle, FrmMain.MapPest(4).Caption & ",  Sotano de casas, " & MapData(X - 1, y).TileExit.Map
596         If FrmRender.chkCasas = 1 Then 'ReyarB Casas Escalera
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
598             MapData(X + 1, y).Blocked = 2
600             MapData(X + 1, y - 1).Blocked = 2
602             MapData(X + 1, y - 2).Blocked = 2
604             MapData(X + 1, y - 3).Blocked = 2
606             MapData(X, y).Blocked = 8
608             MapData(X, y - 1).Blocked = 8
610             MapData(X, y - 2).Blocked = 8
612             MapData(X, y - 3).Blocked = 8
614             MapData(X - 1, y).Blocked = 3
616             MapData(X - 1, y - 1).Blocked = 2
618             MapData(X - 1, y - 2).Blocked = 2
620             MapData(X - 1, y - 3).Blocked = 2

622             MapInfo.Changed = 1
            Else

                'informe de traslados de sotanos
624             If FrmRender.InfoTrasladoSotano.Value = True Then
626                 Print #handle, FrmMain.MapPest(4).Caption & ",  Sotano de casas, " & MapData(X - 1, y).TileExit.Map & " X=" & MapData(X - 1, y).TileExit.X & " X=" & MapData(X - 1, y).TileExit.y

                End If

            End If

        End If

End Sub
