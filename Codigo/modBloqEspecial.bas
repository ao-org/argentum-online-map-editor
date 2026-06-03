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
        'PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: encontre el grafico " & MapData(X, y).Graphic(3).grhindex & " en : " & X & ", " & y
        '************32001*************
100     If (MapData(X, y).Graphic(3).grhIndex = 32001) Then
102         If FrmRender.chkFaroles.Value = 1 Then
104             If MapData(X - 1, y - 2).particle_Index <> 319 Then
106                 MapData(X - 1, y - 2).particle_Index = 319
108                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X - 1 & ", " & y - 2 & " :::: : 319"
110                 MapInfo.Changed = 1

                End If

112             If MapData(X - 1, y - 1).particle_Index <> 320 Then
114                 MapData(X - 1, y - 1).particle_Index = 320
116                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X - 1 & ", " & y - 1 & " :::: : 320"
118                 MapInfo.Changed = 1

                End If

120             If MapData(X, y + 1).particle_Index <> 313 Then
122                 MapData(X, y + 1).particle_Index = 313
124                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X + 2 & ", " & y + 1 & " :::: : 313"
126                 MapInfo.Changed = 1

                End If

128             If MapData(X + 1, y).luz.Rango = 0 Or MapData(X - 2, y).luz.Rango = 0 Then

130                 With MapData(X + 1, y).luz
132                     .Rango = 101
134                     .color = 16777215

                    End With

136                 With MapData(X - 2, y).luz
138                     .Rango = 101
140                     .color = 16777215

                    End With

142                 MapInfo.Changed = 1
144                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 101"

                End If

146             If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
148                 MapData(X, y).Blocked = 15
150                 MapData(X - 1, y).Blocked = 15
152                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y & "y en " & X - 1 & ", " & y
154                 MapInfo.Changed = 1

                End If

            Else

156             If MapData(X - 1, y - 2).particle_Index <> 319 Then
158                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X - 1 & ", " & y - 2 & " :::: : 319"

                End If

160             If MapData(X, y + 1).particle_Index <> 313 Then
162                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y + 1 & " :::: : 313"

                End If

164             If MapData(X - 1, y - 1).particle_Index <> 320 Then
166                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X - 1 & ", " & y - 1 & " :::: : 320"

                End If

168             If MapData(X + 1, y).luz.Rango = 0 Then
170                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X + 1 & ", " & y & " :::: Rango de: 101"

                End If

172             If MapData(X - 2, y).luz.Rango = 0 Then
174                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X - 2 & ", " & y & " :::: Rango de: 101"

                End If

176             If MapData(X, y).Blocked <> 15 Then
178                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

180             If MapData(X - 1, y).Blocked <> 15 Then
182                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '************32000*************
184     If (MapData(X, y).Graphic(3).grhIndex = 32000) Then
186         If FrmRender.chkFaroles.Value = 1 Then
188             If MapData(X, y - 2).particle_Index <> 319 Then
190                 MapData(X, y - 2).particle_Index = 319
192                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 2 & " :::: : 319"
194                 MapInfo.Changed = 1

                End If

196             If MapData(X, y - 1).particle_Index <> 320 Then
198                 MapData(X, y - 1).particle_Index = 320
200                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 320"
202                 MapInfo.Changed = 1

                End If

204             If MapData(X - 2, y + 1).particle_Index <> 313 Then
206                 MapData(X - 2, y + 1).particle_Index = 313
208                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X - 2 & ", " & y + 1 & " :::: : 313"
210                 MapInfo.Changed = 1

                End If

212             If MapData(X + 1, y).luz.Rango = 0 Or MapData(X - 2, y).luz.Rango = 0 Then

214                 With MapData(X + 1, y).luz
216                     .Rango = 101
218                     .color = 16777215

                    End With

220                 With MapData(X - 2, y).luz
222                     .Rango = 101
224                     .color = 16777215

                    End With

226                 MapInfo.Changed = 1
228                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 101"

                End If

230             If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
232                 MapData(X, y).Blocked = 15
234                 MapData(X - 1, y).Blocked = 15
236                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y & "y en " & X - 1 & ", " & y
238                 MapInfo.Changed = 1

                End If

            Else

240             If MapData(X, y - 2).particle_Index <> 319 Then
242                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 2 & " :::: : 319"

                End If

244             If MapData(X - 2, y + 1).particle_Index <> 313 Then
246                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X - 2 & ", " & y + 1 & " :::: : 313"

                End If

248             If MapData(X, y - 1).particle_Index <> 320 Then
250                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 320"

                End If

252             If MapData(X + 1, y).luz.Rango = 0 Then
254                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X + 1 & ", " & y & " :::: Rango de: 101"

                End If

256             If MapData(X - 2, y).luz.Rango = 0 Then
258                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X - 2 & ", " & y & " :::: Rango de: 101"

                End If

260             If MapData(X, y).Blocked <> 15 Then
262                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

264             If MapData(X - 1, y).Blocked <> 15 Then
266                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************31999*************
268     If (MapData(X, y).Graphic(3).grhIndex = 31999) Then
270         If FrmRender.chkFaroles.Value = 1 Then
272             If MapData(X + 1, y - 2).particle_Index <> 317 Then
274                 MapData(X + 1, y - 2).particle_Index = 317
276                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X + 1 & ", " & y - 2 & " :::: : 317"
278                 MapInfo.Changed = 1

                End If

280             If MapData(X - 2, y - 2).particle_Index <> 318 Then
282                 MapData(X - 2, y - 2).particle_Index = 318
284                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X - 2 & ", " & y - 2 & " :::: : 318"
286                 MapInfo.Changed = 1

                End If

288             If MapData(X - 2, y + 1).particle_Index <> 313 Then
290                 MapData(X - 2, y + 1).particle_Index = 313
292                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X - 2 & ", " & y + 1 & " :::: : 313"
294                 MapInfo.Changed = 1

                End If

296             If MapData(X + 1, y).luz.Rango = 0 Or MapData(X - 2, y).luz.Rango = 0 Then

298                 With MapData(X + 1, y).luz
300                     .Rango = 101
302                     .color = 16777215

                    End With

304                 With MapData(X - 2, y).luz
306                     .Rango = 101
308                     .color = 16777215

                    End With

310                 MapInfo.Changed = 1
312                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 101"

                End If

314             If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
316                 MapData(X, y).Blocked = 15
318                 MapData(X - 1, y).Blocked = 15
320                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y & "y en " & X - 1 & ", " & y
322                 MapInfo.Changed = 1

                End If

            Else

324             If MapData(X + 1, y - 2).particle_Index <> 317 Then
326                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X + 1 & ", " & y - 2 & " :::: : 317"

                End If

328             If MapData(X - 2, y + 1).particle_Index <> 313 Then
330                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X - 2 & ", " & y + 1 & " :::: : 313"

                End If

332             If MapData(X - 2, y - 2).particle_Index <> 318 Then
334                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X - 2 & ", " & y - 2 & " :::: : 319"

                End If

336             If MapData(X + 1, y).luz.Rango = 0 Then
338                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X + 1 & ", " & y & " :::: Rango de: 101"

                End If

340             If MapData(X - 2, y).luz.Rango = 0 Then
342                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X - 2 & ", " & y & " :::: Rango de: 101"

                End If

344             If MapData(X, y).Blocked <> 15 Then
346                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

348             If MapData(X - 1, y).Blocked <> 15 Then
350                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************28085*************
352     If (MapData(X, y).Graphic(3).grhIndex = 28085) Then
354         If FrmRender.chkFaroles.Value = 1 Then
356             If MapData(X - 1, y - 2).particle_Index <> 311 Or MapData(X, y - 3).particle_Index <> 303 Then
358                 MapData(X - 1, y - 2).particle_Index = 311
360                 MapData(X + 1, y - 2).particle_Index = 310
362                 MapData(X, y - 3).particle_Index = 303
364                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 311"
366                 MapInfo.Changed = 1

                End If

368             If MapData(X, y).luz.Rango = 0 Then

370                 With MapData(X, y).luz
372                     .Rango = 103
374                     .color = 16777215

                    End With

376                 MapInfo.Changed = 1
378                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

380             If MapData(X, y).Blocked <> 15 Then
382                 MapData(X, y).Blocked = 15
384                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
386                 MapInfo.Changed = 1

                End If

            Else

388             If MapData(X - 1, y - 2).particle_Index <> 311 Then
390                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 311"

                End If

392             If MapData(X, y).luz.Rango = 0 Then
394                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

396             If MapData(X, y).Blocked <> 15 Then
398                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************4603*************
400     If (MapData(X, y).Graphic(3).grhIndex = 4603) Then
402         If FrmRender.chkFaroles.Value = 1 Then
404             If MapData(X, y - 2).particle_Index <> 309 Or MapData(X, y - 3).particle_Index <> 303 Then
406                 MapData(X, y - 2).particle_Index = 309
408                 MapData(X, y - 3).particle_Index = 303
410                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 309"
412                 MapInfo.Changed = 1

                End If

414             If MapData(X, y).luz.Rango = 0 Then

416                 With MapData(X, y).luz
418                     .Rango = 103
420                     .color = 16777215

                    End With

422                 MapInfo.Changed = 1
424                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

426             If MapData(X, y).Blocked <> 15 Then
428                 MapData(X, y).Blocked = 15
430                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
432                 MapInfo.Changed = 1

                End If

            Else

434             If MapData(X, y - 2).particle_Index <> 309 Then
436                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 309"

                End If

438             If MapData(X, y).luz.Rango = 0 Then
440                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

442             If MapData(X, y).Blocked <> 15 Then
444                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************4602*************
446     If (MapData(X, y).Graphic(3).grhIndex = 4602) Then
448         If FrmRender.chkFaroles.Value = 1 Then
450             If MapData(X, y - 2).particle_Index <> 309 Or MapData(X, y - 3).particle_Index <> 303 Then
452                 MapData(X, y - 2).particle_Index = 309
454                 MapData(X, y - 3).particle_Index = 303
456                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 309"
458                 MapInfo.Changed = 1

                End If

460             If MapData(X, y).luz.Rango = 0 Then

462                 With MapData(X, y).luz
464                     .Rango = 103
466                     .color = 16777215

                    End With

468                 MapInfo.Changed = 1
470                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

472             If MapData(X, y).Blocked <> 15 Then
474                 MapData(X, y).Blocked = 15
476                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
478                 MapInfo.Changed = 1

                End If

            Else

480             If MapData(X, y - 2).particle_Index <> 309 Then
482                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 309"

                End If

484             If MapData(X, y).luz.Rango = 0 Then
486                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

488             If MapData(X, y).Blocked <> 15 Then
490                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************5627*************
492     If (MapData(X, y).Graphic(3).grhIndex = 5627) Then
494         If FrmRender.chkFaroles.Value = 1 Then
496             If MapData(X, y - 1).particle_Index <> 236 Or MapData(X, y).particle_Index <> 303 Then
498                 MapData(X, y - 1).particle_Index = 236
500                 MapData(X, y).particle_Index = 303
502                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 236"
504                 MapInfo.Changed = 1

                End If

506             If MapData(X, y).luz.Rango = 0 Then

508                 With MapData(X, y).luz
510                     .Rango = 103
512                     .color = 16777215

                    End With

514                 MapInfo.Changed = 1
516                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

518             If MapData(X, y).Blocked <> 15 Then
520                 MapData(X, y).Blocked = 15
522                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
524                 MapInfo.Changed = 1

                End If

            Else

526             If MapData(X, y - 1).particle_Index <> 236 Then
528                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 236"

                End If

530             If MapData(X, y).luz.Rango = 0 Then
532                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

534             If MapData(X, y).Blocked <> 15 Then
536                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************5624*************
538     If (MapData(X, y).Graphic(3).grhIndex = 5624) Then
540         If FrmRender.chkFaroles.Value = 1 Then
542             If MapData(X - 1, y - 2).particle_Index <> 235 Or MapData(X - 1, y - 1).particle_Index <> 303 Then
544                 MapData(X - 1, y - 2).particle_Index = 235
546                 MapData(X - 1, y - 1).particle_Index = 303
548                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 235"
550                 MapInfo.Changed = 1

                End If

552             If MapData(X + 1, y).luz.Rango = 0 Then

554                 With MapData(X + 1, y).luz
556                     .Rango = 103
558                     .color = 16777215

                    End With

560                 MapInfo.Changed = 1
562                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

564             If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
566             If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
568             If FrmRender.IsEste(X + 2, y) Then iz = iz + 8
570             If FrmRender.IsNorte(X, y - 1) Then de = de + 4
572             If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
574             If FrmRender.IsOeste(X - 1, y) Then de = de + 2
576             If MapData(X, y).Blocked <> 8 + de Then
578                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y
580                 MapData(X, y).Blocked = 8 + de
582                 MapInfo.Changed = 1

                End If

584             If MapData(X + 1, y).Blocked <> 2 + iz Then
586                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X + 1 & ", " & y
588                 MapData(X + 1, y).Blocked = 2 + iz
590                 MapInfo.Changed = 1

                End If

            Else

592             If MapData(X - 1, y - 2).particle_Index <> 235 Then
594                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 235"

                End If

596             If MapData(X + 1, y).luz.Rango = 0 Then
598                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

600             If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
602             If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
604             If FrmRender.IsEste(X + 2, y) Then iz = iz + 8
606             If FrmRender.IsNorte(X, y - 1) Then de = de + 4
608             If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
610             If FrmRender.IsOeste(X - 1, y) Then de = de + 2
612             If MapData(X, y).Blocked <> 8 + de Then
614                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

616             If MapData(X + 1, y).Blocked <> 2 + iz Then
618                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X + 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************5625*************
620     If (MapData(X, y).Graphic(3).grhIndex = 5625) Then
622         If FrmRender.chkFaroles.Value = 1 Then
624             If MapData(X + 1, y - 2).particle_Index <> 234 Or MapData(X, y - 1).particle_Index <> 303 Then
626                 MapData(X + 1, y - 2).particle_Index = 234
628                 MapData(X, y - 1).particle_Index = 303
630                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 234"
632                 MapInfo.Changed = 1

                End If

634             If MapData(X + 1, y).luz.Rango = 0 Then

636                 With MapData(X + 1, y).luz
638                     .Rango = 103
640                     .color = 16777215

                    End With

642                 MapInfo.Changed = 1
644                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

646             If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
648             If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
650             If FrmRender.IsEste(X + 1, y) Then iz = iz + 8
652             If FrmRender.IsNorte(X - 1, y - 1) Then de = de + 4
654             If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
656             If FrmRender.IsOeste(X - 2, y) Then de = de + 2
658             If MapData(X, y).Blocked <> 2 + iz Then
660                 MapData(X, y).Blocked = 2 + iz
662                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y
664                 MapInfo.Changed = 1

                End If

666             If MapData(X - 1, y).Blocked <> 8 + de Then
668                 MapData(X - 1, y).Blocked = 8 + de
670                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
672                 MapInfo.Changed = 1

                End If

            Else

674             If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
676             If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
678             If FrmRender.IsEste(X + 1, y) Then iz = iz + 8
680             If FrmRender.IsNorte(X - 1, y - 1) Then de = de + 4
682             If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
684             If FrmRender.IsOeste(X - 2, y) Then de = de + 2
686             If MapData(X + 1, y - 2).particle_Index <> 234 Then
688                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 234"

                End If

690             If MapData(X + 1, y).luz.Rango = 0 Then
692                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

694             If MapData(X, y).Blocked <> 2 + iz Then
696                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

698             If MapData(X - 1, y).Blocked <> 8 + de Then
700                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************5626*************
702     If (MapData(X, y).Graphic(3).grhIndex = 5626) Then
704         If FrmRender.chkFaroles.Value = 1 Then
706             If MapData(X, y - 2).particle_Index <> 237 Or MapData(X, y - 1).particle_Index <> 303 Then
708                 MapData(X, y - 2).particle_Index = 237
710                 MapData(X, y - 1).particle_Index = 303
712                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 237"
714                 MapInfo.Changed = 1

                End If

716             If MapData(X, y).luz.Rango = 0 Then

718                 With MapData(X, y).luz
720                     .Rango = 103
722                     .color = 16777215

                    End With

724                 MapInfo.Changed = 1
726                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

728             If MapData(X, y).Blocked <> 15 Then
730                 MapData(X, y).Blocked = 15
732                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
734                 MapInfo.Changed = 1

                End If

            Else

736             If MapData(X, y - 2).particle_Index <> 237 Then
738                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 237"

                End If

740             If MapData(X, y).luz.Rango = 0 Then
742                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

744             If MapData(X, y).Blocked <> 15 Then
746                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************12748*************
748     If (MapData(X, y).Graphic(3).grhIndex = 12748) Then
750         If FrmRender.chkFaroles.Value = 1 Then
752             If MapData(X, y - 1).particle_Index <> 272 Or MapData(X, y).particle_Index <> 303 Then
754                 MapData(X, y - 1).particle_Index = 272
756                 MapData(X, y).particle_Index = 303
758                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 272"
760                 MapInfo.Changed = 1

                End If

762             If MapData(X, y + 1).luz.Rango = 0 Then

764                 With MapData(X, y + 1).luz
766                     .Rango = 103
768                     .color = 16777215

                    End With

770                 MapInfo.Changed = 1
772                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

774             If MapData(X, y).Blocked <> 15 Then
776                 MapData(X, y).Blocked = 15
778                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
780                 MapInfo.Changed = 1

                End If

            Else

782             If MapData(X, y - 1).particle_Index <> 272 Then
784                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 272"

                End If

786             If MapData(X, y + 1).luz.Rango = 0 Then
788                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

790             If MapData(X, y).Blocked <> 15 Then
792                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************30904*************
794     If (MapData(X, y).Graphic(3).grhIndex = 30904) Then
796         If FrmRender.chkFaroles.Value = 1 Then
798             If MapData(X, y - 1).particle_Index <> 247 Or MapData(X, y).particle_Index <> 303 Then
800                 MapData(X, y - 1).particle_Index = 247
802                 MapData(X, y).particle_Index = 303
804                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 247"
806                 MapInfo.Changed = 1

                End If

808             If MapData(X, y).luz.Rango = 0 Then

810                 With MapData(X, y).luz
812                     .Rango = 103
814                     .color = 16777215

                    End With

816                 MapInfo.Changed = 1
818                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

820             If MapData(X, y).Blocked <> 15 Then
822                 MapData(X, y).Blocked = 15
824                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
826                 MapInfo.Changed = 1

                End If

            Else

828             If MapData(X, y - 1).particle_Index <> 247 Then
830                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 247"

                End If

832             If MapData(X, y).luz.Rango = 0 Then
834                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

836             If MapData(X, y).Blocked <> 15 Then
838                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************30905*************
840     If (MapData(X, y).Graphic(3).grhIndex = 30905) Then
842         If FrmRender.chkFaroles.Value = 1 Then
844             If MapData(X, y - 1).particle_Index <> 247 Or MapData(X, y).particle_Index <> 303 Then
846                 MapData(X, y - 1).particle_Index = 247
848                 MapData(X, y).particle_Index = 303
850                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 1 & " :::: : 247"
852                 MapInfo.Changed = 1

                End If

854             If MapData(X, y).luz.Rango = 0 Then

856                 With MapData(X, y).luz
858                     .Rango = 103
860                     .color = 16777215

                    End With

862                 MapInfo.Changed = 1
864                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

866             If MapData(X, y).Blocked <> 15 Then
868                 MapData(X, y).Blocked = 15
870                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
872                 MapInfo.Changed = 1

                End If

            Else

874             If MapData(X, y - 1).particle_Index <> 247 Then
876                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 1 & " :::: : 247"

                End If

878             If MapData(X, y).luz.Rango = 0 Then
880                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

882             If MapData(X, y).Blocked <> 15 Then
884                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************953*************
886     If (MapData(X, y).Graphic(3).grhIndex = 953) Then
888         If FrmRender.chkFaroles.Value = 1 Then
890             If MapData(X + 1, y - 2).particle_Index <> 315 Or MapData(X - 1, y - 1).particle_Index <> 313 Then
892                 MapData(X + 1, y - 2).particle_Index = 315
894                 MapData(X - 1, y - 1).particle_Index = 313
896                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 3 & " :::: : 315"
898                 MapInfo.Changed = 1

                End If

900             If MapData(X, y).luz.Rango = 0 Then

902                 With MapData(X, y).luz
904                     .Rango = 103
906                     .color = 16777215

                    End With

908                 MapInfo.Changed = 1
910                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

912             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
914                 MapData(X, y).Blocked = 2
916                 MapData(X - 1, y).Blocked = 8
918                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
920                 MapInfo.Changed = 1

                End If

            Else

922             If MapData(X + 1, y - 2).particle_Index <> 315 Then
924                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 3 & " :::: : 315"

                End If

926             If MapData(X, y).luz.Rango = 0 Then
928                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

930             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
932                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************952*************
934     If (MapData(X, y).Graphic(3).grhIndex = 952) Then
936         If FrmRender.chkFaroles.Value = 1 Then
938             If MapData(X, y - 2).particle_Index <> 314 Or MapData(X - 2, y - 1).particle_Index <> 313 Then
940                 MapData(X, y - 2).particle_Index = 314
942                 MapData(X - 2, y - 1).particle_Index = 313
944                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 3 & " :::: : 314"
946                 MapInfo.Changed = 1

                End If

948             If MapData(X, y).luz.Rango = 0 Then

950                 With MapData(X, y).luz
952                     .Rango = 103
954                     .color = 16777215

                    End With

956                 MapInfo.Changed = 1
958                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

960             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
962                 MapData(X, y).Blocked = 2
964                 MapData(X - 1, y).Blocked = 8
966                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
968                 MapInfo.Changed = 1

                End If

            Else

970             If MapData(X, y - 2).particle_Index <> 314 Then
972                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 3 & " :::: : 314"

                End If

974             If MapData(X, y).luz.Rango = 0 Then
976                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

978             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
980                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************951*************
982     If (MapData(X, y).Graphic(3).grhIndex = 951) Then
984         If FrmRender.chkFaroles.Value = 1 Then
986             If MapData(X - 1, y - 2).particle_Index <> 312 Or MapData(X - 2, y - 1).particle_Index <> 313 Then
988                 MapData(X - 1, y - 2).particle_Index = 312
990                 MapData(X - 2, y - 1).particle_Index = 313
992                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 3 & " :::: : 312"
994                 MapInfo.Changed = 1

                End If

996             If MapData(X, y).luz.Rango = 0 Then

998                 With MapData(X, y).luz
1000                     .Rango = 103
1002                     .color = 16777215

                     End With

1004                 MapInfo.Changed = 1
1006                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1008             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
1010                 MapData(X, y).Blocked = 2
1012                 MapData(X - 1, y).Blocked = 8
1014                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
1016                 MapInfo.Changed = 1

                 End If

             Else

1018             If MapData(X - 1, y - 2).particle_Index <> 312 Then
1020                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 3 & " :::: : 312"

                 End If

1022             If MapData(X, y).luz.Rango = 0 Then
1024                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1026             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
1028                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                 End If

             End If

         End If

         '**********************************
         '************12750*************
1030     If (MapData(X, y).Graphic(3).grhIndex = 12750) Then
1032         If FrmRender.chkFaroles.Value = 1 Then
1034             If MapData(X, y - 2).particle_Index <> 274 Or MapData(X - 2, y - 1).particle_Index <> 313 Then
1036                 MapData(X, y - 2).particle_Index = 274
1038                 MapData(X - 2, y - 1).particle_Index = 313
1040                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 3 & " :::: : 274"
1042                 MapInfo.Changed = 1

                 End If

1044             If MapData(X, y).luz.Rango = 0 Then

1046                 With MapData(X, y).luz
1048                     .Rango = 103
1050                     .color = 16777215

                     End With

1052                 MapInfo.Changed = 1
1054                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1056             If MapData(X + 1, y).Blocked <> 15 Then
1058                 MapData(X + 1, y).Blocked = 15
1060                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
1062                 MapInfo.Changed = 1

                 End If

             Else

1064             If MapData(X, y - 2).particle_Index <> 274 Then
1066                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 3 & " :::: : 274"

                 End If

1068             If MapData(X, y).luz.Rango = 0 Then
1070                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1072             If MapData(X + 1, y).Blocked <> 15 Then
1074                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                 End If

             End If

         End If

         '**********************************
         '************12749*************
1076     If (MapData(X, y).Graphic(3).grhIndex = 12749) Then
1078         If FrmRender.chkFaroles.Value = 1 Then
1080             If MapData(X, y - 2).particle_Index <> 273 Or MapData(X - 1, y - 1).particle_Index <> 313 Then
1082                 MapData(X, y - 2).particle_Index = 273
1084                 MapData(X - 1, y - 1).particle_Index = 313
1086                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 3 & " :::: : 273"
1088                 MapInfo.Changed = 1

                 End If

1090             If MapData(X, y - 1).luz.Rango = 0 Then

1092                 With MapData(X, y - 1).luz
1094                     .Rango = 103
1096                     .color = 16777215

                     End With

1098                 MapInfo.Changed = 1
1100                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1102             If MapData(X - 1, y).Blocked <> 15 Then
1104                 MapData(X - 1, y).Blocked = 15
1106                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
1108                 MapInfo.Changed = 1

                 End If

             Else

1110             If MapData(X, y - 2).particle_Index <> 273 Then
1112                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 3 & " :::: : 273"

                 End If

1114             If MapData(X, y - 1).luz.Rango = 0 Then
1116                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1118             If MapData(X - 1, y).Blocked <> 15 Then
1120                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                 End If

             End If

         End If

         '**********************************
         '************12747*************
1122     If (MapData(X, y).Graphic(3).grhIndex = 12747) Then
1124         If FrmRender.chkFaroles.Value = 1 Then
1126             If MapData(X, y - 3).particle_Index <> 271 Or MapData(X - 1, y - 2).particle_Index <> 313 Then
1128                 MapData(X, y - 3).particle_Index = 271
1130                 MapData(X - 1, y - 2).particle_Index = 313
1132                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partcula en: " & X & ", " & y - 3 & " :::: : 271"
1134                 MapInfo.Changed = 1

                 End If

1136             If MapData(X, y - 1).luz.Rango = 0 Then

1138                 With MapData(X, y - 1).luz
1140                     .Rango = 103
1142                     .color = 16777215

                     End With

1144                 MapInfo.Changed = 1
1146                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1148             If MapData(X, y).Blocked <> 15 Then
1150                 MapData(X, y).Blocked = 15
1152                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y
1154                 MapInfo.Changed = 1

                 End If

             Else

1156             If MapData(X, y - 3).particle_Index <> 271 Then
1158                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Partcula en: " & X & ", " & y - 3 & " :::: : 271"

                 End If

1160             If MapData(X, y).Blocked <> 15 Then
1162                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                 End If

1164             If MapData(X, y - 1).luz.Rango = 0 Then
1166                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

             End If

         End If

         '**********************************
         '******************2913****************
1168     If MapData(X, y).Graphic(3).grhIndex = 2913 Then
1170         If FrmRender.chkFaroles.Value = 1 Then
1172             If MapData(X, y).particle_Index <> 249 Then
1174                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Se puso la Particula = 249"
1176                 MapData(X, y).particle_Index = 249
1178                 MapInfo.Changed = 1

                 End If

             Else

1180             If MapData(X, y).particle_Index <> 249 Then
1182                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: FALTA la Particula = 249"

                 End If

             End If

         End If

         '*************************************************
         '******************2909****************
1184     If MapData(X, y).Graphic(3).grhIndex = 2909 Then
1186         If FrmRender.chkFaroles.Value = 1 Then
1188             If MapData(X, y).particle_Index <> 249 Then
1190                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Se puso la Particula = 249"
1192                 MapData(X, y).particle_Index = 249
1194                 MapInfo.Changed = 1

                 End If

             Else

1196             If MapData(X, y).particle_Index <> 249 Then
1198                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: FALTA la Particula = 249"

                 End If

             End If

         End If

         '*************************************************
         '******************2917****************
1200     If MapData(X, y).Graphic(3).grhIndex = 2917 Then
1202         If FrmRender.chkFaroles.Value = 1 Then
1204             If MapData(X, y).particle_Index <> 249 Then
1206                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Se puso la Particula = 249"
1208                 MapData(X, y).particle_Index = 249
1210                 MapInfo.Changed = 1

                 End If

             Else

1212             If MapData(X, y).particle_Index <> 249 Then
1214                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: FALTA la Particula = 249"

                 End If

             End If

         End If

         '*************************************************
         '*********************************************************************
         'Candelabros Iglesia 49407 183 By ReyarB
         '*********************************************************************
1216     If (MapData(X, y).Graphic(3).grhIndex = 49407) Then
1218         If FrmRender.chkFaroles.Value = 1 Then
1220             If MapData(X, y).particle_Index <> 239 Then
1222                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 239"
1224                 MapData(X, y).particle_Index = 239
1226                 MapInfo.Changed = 1

                 End If

1228             If MapData(X - 1, y).particle_Index <> 240 Then
1230                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 1 & " :::: Se puso la Particula = 240"
1232                 MapData(X - 1, y).particle_Index = 240
1234                 MapInfo.Changed = 1

                 End If

1236             If MapData(X + 1, y - 1).particle_Index <> 241 Then
1238                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X + 1 & ", " & y - 2 & " :::: Se puso la Particula = 241"
1240                 MapData(X + 1, y - 1).particle_Index = 241
1242                 MapInfo.Changed = 1

                 End If

1244             If MapData(X - 1, y - 1).particle_Index <> 240 Then
1246                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 2 & " :::: Se puso la Particula = 240"
1248                 MapData(X - 1, y - 1).particle_Index = 240
1250                 MapInfo.Changed = 1

                 End If

             Else

1252             If MapData(X, y).particle_Index <> 239 Then
1254                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 239"

                 End If

1256             If MapData(X - 1, y).particle_Index <> 240 Then
1258                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 1 & " :::: Falta la Particula = 240"

                 End If

1260             If MapData(X + 1, y - 1).particle_Index <> 241 Then
1262                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X + 1 & ", " & y - 2 & " :::: Falta la Particula = 241"

                 End If

1264             If MapData(X - 1, y - 1).particle_Index <> 240 Then
1266                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 2 & " :::: Falta la Particula = 240"

                 End If

             End If

         End If

         '**************************************************
         '*********************************************************************
         'Candelabros Iglesia 12716 By ReyarB
         '*********************************************************************
1268     If (MapData(X, y).Graphic(3).grhIndex = 12716) Or (MapData(X, y).Graphic(4).grhIndex = 12716) Then
1270         If FrmRender.chkFaroles.Value = 1 Then
1272             If MapData(X, y - 1).particle_Index <> 239 Then
1274                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 239"
1276                 MapData(X, y - 1).particle_Index = 239
1278                 MapInfo.Changed = 1

                 End If

1280             If MapData(X - 1, y - 1).particle_Index <> 240 Then
1282                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 1 & " :::: Se puso la Particula = 240"
1284                 MapData(X - 1, y - 1).particle_Index = 240
1286                 MapInfo.Changed = 1

                 End If

1288             If MapData(X + 1, y - 2).particle_Index <> 241 Then
1290                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X + 1 & ", " & y - 2 & " :::: Se puso la Particula = 241"
1292                 MapData(X + 1, y - 2).particle_Index = 241
1294                 MapInfo.Changed = 1

                 End If

1296             If MapData(X - 1, y - 2).particle_Index <> 240 Then
1298                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 2 & " :::: Se puso la Particula = 240"
1300                 MapData(X - 1, y - 2).particle_Index = 240
1302                 MapInfo.Changed = 1

                 End If

             Else

1304             If MapData(X, y - 1).particle_Index <> 239 Then
1306                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 239"

                 End If

1308             If MapData(X - 1, y - 1).particle_Index <> 240 Then
1310                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 1 & " :::: Falta la Particula = 240"

                 End If

1312             If MapData(X + 1, y - 2).particle_Index <> 241 Then
1314                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X + 1 & ", " & y - 2 & " :::: Falta la Particula = 241"

                 End If

1316             If MapData(X - 1, y - 2).particle_Index <> 240 Then
1318                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 2 & " :::: Falta la Particula = 240"

                 End If

             End If

         End If

         '**************************************************
         '*********************************************************************
         'Candelabros Iglesia 4242 4243 183 By ReyarB
         '*********************************************************************
1320     If (MapData(X, y).Graphic(3).grhIndex = 4243) Or (MapData(X, y).Graphic(4).grhIndex = 4243) Then
1322         If FrmRender.chkFaroles.Value = 1 Then
1324             If MapData(X, y - 1).particle_Index <> 255 Then
1326                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 255"
1328                 MapData(X, y - 1).particle_Index = 255
1330                 MapInfo.Changed = 1

                 End If

             Else

1332             If MapData(X, y - 1).particle_Index <> 255 Then
1334                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 255"

                 End If

             End If

         End If

1336     If (MapData(X, y).Graphic(3).grhIndex = 4242) Or (MapData(X, y).Graphic(4).grhIndex = 4242) Then
1338         If FrmRender.chkFaroles.Value = 1 Then
1340             If MapData(X, y - 1).particle_Index <> 256 Then
1342                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1&; " :::: Se puso la Particula = 256"
1344                 MapData(X, y - 1).particle_Index = 256
1346                 MapInfo.Changed = 1

                 End If

             Else

1348             If MapData(X, y - 1).particle_Index <> 256 Then
1350                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1&; " :::: Falta la Particula = 256"

                 End If

             End If

         End If

         '*********************************************************************
         'Candelabros 3 velas Iglesia 49390 257 258 259 By ReyarB
         '*********************************************************************
1352     If (MapData(X, y).Graphic(3).grhIndex = 49390) Or (MapData(X, y).Graphic(4).grhIndex = 49390) Or (MapData(X, y).Graphic(3).grhIndex = 49395) Or (MapData(X, y).Graphic( _
                 4).grhIndex = 49395) Then
1354         If FrmRender.chkFaroles.Value = 1 Then
1356             If MapData(X, y - 2).particle_Index <> 258 Then
1358                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Se puso la Particula = 258"
1360                 MapData(X, y - 2).particle_Index = 258
1362                 MapInfo.Changed = 1

                 End If

             Else

1364             If MapData(X, y - 2).particle_Index <> 258 Then
1366                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Falta la Particula = 258"

                 End If

             End If

1368         If FrmRender.chkFaroles.Value = 1 Then
1370             If MapData(X, y - 3).particle_Index <> 259 Then
1372                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Se puso la Particula = 259"
1374                 MapData(X, y - 3).particle_Index = 259
1376                 MapInfo.Changed = 1

                 End If

             Else

1378             If MapData(X, y - 3).particle_Index <> 259 Then
1380                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Falta la Particula = 259"

                 End If

             End If

1382         If FrmRender.chkFaroles.Value = 1 Then
1384             If MapData(X, y - 1).particle_Index <> 257 Then
1386                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Se puso la Particula = 257"
1388                 MapData(X, y - 1).particle_Index = 257
1390                 MapInfo.Changed = 1

                 End If

             Else

1392             If MapData(X, y - 1).particle_Index <> 257 Then
1394                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Falta la Particula = 257"

                 End If

             End If

         End If

         '*********************************************************************
         'Candelabros 3 velas Iglesia 49390 257 258 259 By ReyarB
         '*********************************************************************
1396     If (MapData(X, y).Graphic(3).grhIndex = 50806) Then
1398         If FrmRender.chkFaroles.Value = 1 Then
1400             If MapData(X, y - 2).particle_Index <> 260 Then
1402                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 2 & " :::: Se puso la Particula = 260"
1404                 MapData(X, y - 2).particle_Index = 260
1406                 MapInfo.Changed = 1

                 End If

             Else

1408             If MapData(X, y - 2).particle_Index <> 260 Then
1410                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 2 & " :::: Falta la Particula = 260"

                 End If

             End If

1412         If FrmRender.chkFaroles.Value = 1 Then
1414             If MapData(X, y - 3).particle_Index <> 261 Then
1416                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 3 & " :::: Se puso la Particula = 261"
1418                 MapData(X, y - 3).particle_Index = 261
1420                 MapInfo.Changed = 1

                 End If

             Else

1422             If MapData(X, y - 3).particle_Index <> 261 Then
1424                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 3 & " :::: Falta la Particula = 261"

                 End If

             End If

1426         If FrmRender.chkFaroles.Value = 1 Then
1428             If MapData(X, y - 1).particle_Index <> 262 Then
1430                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 262"
1432                 MapData(X, y - 1).particle_Index = 262
1434                 MapInfo.Changed = 1

                 End If

             Else

1436             If MapData(X, y - 1).particle_Index <> 262 Then
1438                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 262"

                 End If

             End If

         End If

         '*********************************************************************
         'Candelabros 3 velas Iglesia 50808 263 264 265 By ReyarB
         '*********************************************************************
1440     If (MapData(X, y).Graphic(3).grhIndex = 50808) Then
1442         If FrmRender.chkFaroles.Value = 1 Then
1444             If MapData(X, y - 2).particle_Index <> 263 Then
1446                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 2 & " :::: Se puso la Particula = 263"
1448                 MapData(X, y - 2).particle_Index = 263
1450                 MapInfo.Changed = 1

                 End If

             Else

1452             If MapData(X, y - 2).particle_Index <> 263 Then
1454                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 2 & " :::: Falta la Particula = 263"

                 End If

             End If

1456         If FrmRender.chkFaroles.Value = 1 Then
1458             If MapData(X, y - 1).particle_Index <> 264 Then
1460                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 264"
1462                 MapData(X, y - 1).particle_Index = 264
1464                 MapInfo.Changed = 1

                 End If

             Else

1466             If MapData(X, y - 1).particle_Index <> 264 Then
1468                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 264"

                 End If

             End If

1470         If FrmRender.chkFaroles.Value = 1 Then
1472             If MapData(X, y - 3).particle_Index <> 265 Then
1474                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 3 & " :::: Se puso la Particula = 265"
1476                 MapData(X, y - 3).particle_Index = 265
1478                 MapInfo.Changed = 1

                 End If

             Else

1480             If MapData(X, y - 3).particle_Index <> 265 Then
1482                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 3 & " :::: Falta la Particula = 265"

                 End If

             End If

         End If

         '*********************************************************************
         'Candelabros 3 velas Iglesia 49404 49405  By ReyarB
         '*********************************************************************
1484     If (MapData(X, y).Graphic(3).grhIndex = 49405) Then
1486         If FrmRender.chkFaroles.Value = 1 Then
1488             If MapData(X, y).particle_Index <> 266 Then
1490                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Se puso la Particula = 266"
1492                 MapData(X, y).particle_Index = 266
1494                 MapInfo.Changed = 1

                 End If

             Else

1496             If MapData(X, y).particle_Index <> 266 Then
1498                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Falta la Particula = 266"

                 End If

             End If

         End If

1500     If (MapData(X, y).Graphic(3).grhIndex = 49404) Then
1502         If FrmRender.chkFaroles.Value = 1 Then
1504             If MapData(X, y).particle_Index <> 268 Then
1506                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Se puso la Particula = 268"
1508                 MapData(X, y).particle_Index = 268
1510                 MapInfo.Changed = 1

                 End If

             Else

1512             If MapData(X, y).particle_Index <> 268 Then
1514                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y & " :::: Falta la Particula = 268"

                 End If

             End If

         End If

         '*********************************************************************
         'Farol Bander 2640 by ReyarB
         '*********************************************************************
1516     If MapData(X, y).Graphic(3).grhIndex = 2460 Then
1518         If FrmRender.chkFaroles.Value = 1 Then
1520             If MapData(X, y - 3).particle_Index <> 269 Then
1522                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 3 & " :::: Se puso la Particula = 269"
1524                 MapData(X, y - 3).particle_Index = 269
1526                 MapInfo.Changed = 1

                 End If

1528             If MapData(X - 1, y - 3).particle_Index <> 270 Then
1530                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 3 & " :::: Se puso la Particula = 270"
1532                 MapData(X - 1, y - 3).particle_Index = 270
1534                 MapInfo.Changed = 1

                 End If

1536             If MapData(X, y).Blocked <> 15 Then
1538                 MapData(X, y).Blocked = 15
1540                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
1542                 MapInfo.Changed = 1

                 End If

             Else

1544             If MapData(X, y - 3).particle_Index <> 269 Then
1546                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 3 & " :::: Falta la Particula = 269"

                 End If

1548             If MapData(X - 1, y - 3).particle_Index <> 270 Then
1550                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X - 1 & ", " & y - 3 & " :::: Falta la Particula = 270"

                 End If

             End If

         End If

         '*********************************************************************
         'Gas de Pociones 2093 by ReyarB
         '*********************************************************************
1552     If MapData(X, y).Graphic(3).grhIndex = 2093 Or MapData(X, y).Graphic(3).grhIndex = 28223 Then
1554         If FrmRender.chkFaroles.Value = 1 Then
1556             If MapData(X, y - 1).particle_Index <> 275 Then
1558                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 275"
1560                 MapData(X, y - 1).particle_Index = 275
1562                 MapInfo.Changed = 1

                 End If

1564             If MapData(X, y).particle_Index <> 276 Then
1566                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 276"
1568                 MapData(X, y).particle_Index = 276
1570                 MapInfo.Changed = 1

                 End If

             Else

1572             If MapData(X, y - 1).particle_Index <> 275 Then
1574                 PrintErrorLine handle, FrmMain.MapPest(4).Caption & " ::: Posicin del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 275"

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
