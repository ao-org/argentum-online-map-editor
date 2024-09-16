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
114     If (MapData(X, y).Graphic(3).grhindex = 32001) Then
116         If FrmRender.chkFaroles.Value = 1 Then
118             If MapData(X - 1, y - 2).particle_Index <> 319 Then
120                 MapData(X - 1, y - 2).particle_Index = 319
122                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 1 & ", " & y - 2 & " :::: : 319"
124                 MapInfo.Changed = 1
                End If

126              If MapData(X - 1, y - 1).particle_Index <> 320 Then
128                 MapData(X - 1, y - 1).particle_Index = 320
130                  Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 1 & ", " & y - 1 & " :::: : 320"
132                  MapInfo.Changed = 1
                End If

134              If MapData(X, y + 1).particle_Index <> 313 Then
136                 MapData(X, y + 1).particle_Index = 313
138                  Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X + 2 & ", " & y + 1 & " :::: : 313"
140                  MapInfo.Changed = 1
                End If

142             If MapData(X + 1, y).luz.Rango = 0 Or MapData(X - 2, y).luz.Rango = 0 Then
144                 With MapData(X + 1, y).luz
146                     .Rango = 101
148                     .color = 16777215
                    End With
        
150                 With MapData(X - 2, y).luz
152                   .Rango = 101
154                   .color = 16777215
                    End With

156                 MapInfo.Changed = 1
158                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 101"

                End If

160             If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
162                 MapData(X, y).Blocked = 15
164                 MapData(X - 1, y).Blocked = 15
166                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y & "y en " & X - 1 & ", " & y
168                 MapInfo.Changed = 1

                End If

            Else

170             If MapData(X - 1, y - 2).particle_Index <> 319 Then
172                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 1 & ", " & y - 2 & " :::: : 319"

                End If
174             If MapData(X, y + 1).particle_Index <> 313 Then
176                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y + 1 & " :::: : 313"

                End If

178             If MapData(X - 1, y - 1).particle_Index <> 320 Then
180                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 1 & ", " & y - 1 & " :::: : 320"

                End If
182             If MapData(X + 1, y).luz.Rango = 0 Then
184                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X + 1 & ", " & y & " :::: Rango de: 101"

                End If
186          If MapData(X - 2, y).luz.Rango = 0 Then
188              Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X - 2 & ", " & y & " :::: Rango de: 101"

                End If

190             If MapData(X, y).Blocked <> 15 Then
192                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If
194             If MapData(X - 1, y).Blocked <> 15 Then
196                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If
                '************32000*************
198     If (MapData(X, y).Graphic(3).grhindex = 32000) Then
200         If FrmRender.chkFaroles.Value = 1 Then
202             If MapData(X, y - 2).particle_Index <> 319 Then
204                 MapData(X, y - 2).particle_Index = 319
206                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 2 & " :::: : 319"
208                 MapInfo.Changed = 1
                End If

210              If MapData(X, y - 1).particle_Index <> 320 Then
212                 MapData(X, y - 1).particle_Index = 320
214                  Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 320"
216                  MapInfo.Changed = 1
                End If

218              If MapData(X - 2, y + 1).particle_Index <> 313 Then
220                 MapData(X - 2, y + 1).particle_Index = 313
222                  Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 2 & ", " & y + 1 & " :::: : 313"
224                  MapInfo.Changed = 1
                End If

226             If MapData(X + 1, y).luz.Rango = 0 Or MapData(X - 2, y).luz.Rango = 0 Then
228                 With MapData(X + 1, y).luz
230                     .Rango = 101
232                     .color = 16777215
                    End With
        
234                 With MapData(X - 2, y).luz
236                   .Rango = 101
238                   .color = 16777215
                    End With

240                 MapInfo.Changed = 1
242                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 101"

                End If

244             If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
246                 MapData(X, y).Blocked = 15
248                 MapData(X - 1, y).Blocked = 15
250                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y & "y en " & X - 1 & ", " & y
252                 MapInfo.Changed = 1

                End If

            Else

254             If MapData(X, y - 2).particle_Index <> 319 Then
256                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 2 & " :::: : 319"

                End If
258             If MapData(X - 2, y + 1).particle_Index <> 313 Then
260                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 2 & ", " & y + 1 & " :::: : 313"

                End If

262             If MapData(X, y - 1).particle_Index <> 320 Then
264                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 320"

                End If
266             If MapData(X + 1, y).luz.Rango = 0 Then
268                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X + 1 & ", " & y & " :::: Rango de: 101"

                End If
270          If MapData(X - 2, y).luz.Rango = 0 Then
272              Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X - 2 & ", " & y & " :::: Rango de: 101"

                End If

274             If MapData(X, y).Blocked <> 15 Then
276                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If
278             If MapData(X - 1, y).Blocked <> 15 Then
280                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************31999*************
282     If (MapData(X, y).Graphic(3).grhindex = 31999) Then
284         If FrmRender.chkFaroles.Value = 1 Then
286             If MapData(X + 1, y - 2).particle_Index <> 317 Then
288                 MapData(X + 1, y - 2).particle_Index = 317
290                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X + 1 & ", " & y - 2 & " :::: : 317"
292                 MapInfo.Changed = 1
                End If

294              If MapData(X - 2, y - 2).particle_Index <> 318 Then
296                 MapData(X - 2, y - 2).particle_Index = 318
298                  Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 2 & ", " & y - 2 & " :::: : 318"
300                  MapInfo.Changed = 1
                End If

302              If MapData(X - 2, y + 1).particle_Index <> 313 Then
304                 MapData(X - 2, y + 1).particle_Index = 313
306                  Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X - 2 & ", " & y + 1 & " :::: : 313"
308                  MapInfo.Changed = 1
                End If

310             If MapData(X + 1, y).luz.Rango = 0 Or MapData(X - 2, y).luz.Rango = 0 Then
312                 With MapData(X + 1, y).luz
314                     .Rango = 101
316                     .color = 16777215
                    End With
        
318                 With MapData(X - 2, y).luz
320                   .Rango = 101
322                   .color = 16777215
                    End With

324                 MapInfo.Changed = 1
326                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 101"

                End If

328             If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
330                 MapData(X, y).Blocked = 15
332                 MapData(X - 1, y).Blocked = 15
334                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y & "y en " & X - 1 & ", " & y
336                 MapInfo.Changed = 1

                End If

            Else

338             If MapData(X + 1, y - 2).particle_Index <> 317 Then
340                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X + 1 & ", " & y - 2 & " :::: : 317"

                End If
342             If MapData(X - 2, y + 1).particle_Index <> 313 Then
344                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 2 & ", " & y + 1 & " :::: : 313"

                End If

346             If MapData(X - 2, y - 2).particle_Index <> 318 Then
348                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X - 2 & ", " & y - 2 & " :::: : 319"

                End If
350             If MapData(X + 1, y).luz.Rango = 0 Then
352                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X + 1 & ", " & y & " :::: Rango de: 101"

                End If
354          If MapData(X - 2, y).luz.Rango = 0 Then
356              Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X - 2 & ", " & y & " :::: Rango de: 101"

                End If

358             If MapData(X, y).Blocked <> 15 Then
360                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If
362             If MapData(X - 1, y).Blocked <> 15 Then
364                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        
        '************28085*************
366     If (MapData(X, y).Graphic(3).grhindex = 28085) Then
368         If FrmRender.chkFaroles.Value = 1 Then
370             If MapData(X - 1, y - 2).particle_Index <> 311 Or MapData(X, y - 3).particle_Index <> 303 Then
372                 MapData(X - 1, y - 2).particle_Index = 311
374                 MapData(X + 1, y - 2).particle_Index = 310
376                 MapData(X, y - 3).particle_Index = 303
378                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 311"
380                 MapInfo.Changed = 1

                End If

382             If MapData(X, y).luz.Rango = 0 Then

384                 With MapData(X, y).luz
386                     .Rango = 103
388                     .color = 16777215

                    End With

390                 MapInfo.Changed = 1
392                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

394             If MapData(X, y).Blocked <> 15 Then
396                 MapData(X, y).Blocked = 15
398                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
400                 MapInfo.Changed = 1

                End If

            Else

402             If MapData(X - 1, y - 2).particle_Index <> 311 Then
404                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 311"

                End If

406             If MapData(X, y).luz.Rango = 0 Then
408                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

410             If MapData(X, y).Blocked <> 15 Then
412                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If
        

        '**********************************
        '************4603*************
414     If (MapData(X, y).Graphic(3).grhindex = 4603) Then
416         If FrmRender.chkFaroles.Value = 1 Then
418             If MapData(X, y - 2).particle_Index <> 309 Or MapData(X, y - 3).particle_Index <> 303 Then
420                 MapData(X, y - 2).particle_Index = 309
422                 MapData(X, y - 3).particle_Index = 303
424                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 309"
426                 MapInfo.Changed = 1

                End If

428             If MapData(X, y).luz.Rango = 0 Then

430                 With MapData(X, y).luz
432                     .Rango = 103
434                     .color = 16777215

                    End With

436                 MapInfo.Changed = 1
438                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

440             If MapData(X, y).Blocked <> 15 Then
442                 MapData(X, y).Blocked = 15
444                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
446                 MapInfo.Changed = 1

                End If

            Else

448             If MapData(X, y - 2).particle_Index <> 309 Then
450                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 309"

                End If

452             If MapData(X, y).luz.Rango = 0 Then
454                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

456             If MapData(X, y).Blocked <> 15 Then
458                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************4602*************
460     If (MapData(X, y).Graphic(3).grhindex = 4602) Then
462         If FrmRender.chkFaroles.Value = 1 Then
464             If MapData(X, y - 2).particle_Index <> 309 Or MapData(X, y - 3).particle_Index <> 303 Then
466                 MapData(X, y - 2).particle_Index = 309
468                 MapData(X, y - 3).particle_Index = 303
470                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 309"
472                 MapInfo.Changed = 1

                End If

474             If MapData(X, y).luz.Rango = 0 Then

476                 With MapData(X, y).luz
478                     .Rango = 103
480                     .color = 16777215

                    End With

482                 MapInfo.Changed = 1
484                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

486             If MapData(X, y).Blocked <> 15 Then
488                 MapData(X, y).Blocked = 15
490                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
492                 MapInfo.Changed = 1

                End If

            Else

494             If MapData(X, y - 2).particle_Index <> 309 Then
496                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 309"

                End If

498             If MapData(X, y).luz.Rango = 0 Then
500                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

502             If MapData(X, y).Blocked <> 15 Then
504                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************5627*************
506     If (MapData(X, y).Graphic(3).grhindex = 5627) Then
508         If FrmRender.chkFaroles.Value = 1 Then
510             If MapData(X, y - 1).particle_Index <> 236 Or MapData(X, y).particle_Index <> 303 Then
512                 MapData(X, y - 1).particle_Index = 236
514                 MapData(X, y).particle_Index = 303
516                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 236"
518                 MapInfo.Changed = 1

                End If

520             If MapData(X, y).luz.Rango = 0 Then

522                 With MapData(X, y).luz
524                     .Rango = 103
526                     .color = 16777215

                    End With

528                 MapInfo.Changed = 1
530                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

532             If MapData(X, y).Blocked <> 15 Then
534                 MapData(X, y).Blocked = 15
536                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
538                 MapInfo.Changed = 1

                End If

            Else

540             If MapData(X, y - 1).particle_Index <> 236 Then
542                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 236"

                End If

544             If MapData(X, y).luz.Rango = 0 Then
546                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

548             If MapData(X, y).Blocked <> 15 Then
550                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************5624*************
552     If (MapData(X, y).Graphic(3).grhindex = 5624) Then
554         If FrmRender.chkFaroles.Value = 1 Then
556             If MapData(X - 1, y - 2).particle_Index <> 235 Or MapData(X - 1, y - 1).particle_Index <> 303 Then
558                 MapData(X - 1, y - 2).particle_Index = 235
560                 MapData(X - 1, y - 1).particle_Index = 303
562                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 235"
564                 MapInfo.Changed = 1

                End If

566             If MapData(X + 1, y).luz.Rango = 0 Then

568                 With MapData(X + 1, y).luz
570                     .Rango = 103
572                     .color = 16777215

                    End With

574                 MapInfo.Changed = 1
576                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

578             If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
580             If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
582             If FrmRender.IsEste(X + 2, y) Then iz = iz + 8
584             If FrmRender.IsNorte(X, y - 1) Then de = de + 4
586             If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
588             If FrmRender.IsOeste(X - 1, y) Then de = de + 2
590             If MapData(X, y).Blocked <> 8 + de Then
592                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y
594                 MapData(X, y).Blocked = 8 + de
596                 MapInfo.Changed = 1

                End If

598             If MapData(X + 1, y).Blocked <> 2 + iz Then
600                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X + 1 & ", " & y
602                 MapData(X + 1, y).Blocked = 2 + iz
604                 MapInfo.Changed = 1

                End If

            Else

606             If MapData(X - 1, y - 2).particle_Index <> 235 Then
608                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 235"

                End If

610             If MapData(X + 1, y).luz.Rango = 0 Then
612                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

614             If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
616             If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
618             If FrmRender.IsEste(X + 2, y) Then iz = iz + 8
620             If FrmRender.IsNorte(X, y - 1) Then de = de + 4
622             If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
624             If FrmRender.IsOeste(X - 1, y) Then de = de + 2
626             If MapData(X, y).Blocked <> 8 + de Then
628                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

630             If MapData(X + 1, y).Blocked <> 2 + iz Then
632                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X + 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************5625*************
634     If (MapData(X, y).Graphic(3).grhindex = 5625) Then
636         If FrmRender.chkFaroles.Value = 1 Then
638             If MapData(X + 1, y - 2).particle_Index <> 234 Or MapData(X, y - 1).particle_Index <> 303 Then
640                 MapData(X + 1, y - 2).particle_Index = 234
642                 MapData(X, y - 1).particle_Index = 303
644                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 234"
646                 MapInfo.Changed = 1

                End If

648             If MapData(X + 1, y).luz.Rango = 0 Then

650                 With MapData(X + 1, y).luz
652                     .Rango = 103
654                     .color = 16777215

                    End With

656                 MapInfo.Changed = 1
658                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

660             If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
662             If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
664             If FrmRender.IsEste(X + 1, y) Then iz = iz + 8
666             If FrmRender.IsNorte(X - 1, y - 1) Then de = de + 4
668             If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
670             If FrmRender.IsOeste(X - 2, y) Then de = de + 2
672             If MapData(X, y).Blocked <> 2 + iz Then
674                 MapData(X, y).Blocked = 2 + iz
676                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y
678                 MapInfo.Changed = 1

                End If

680             If MapData(X - 1, y).Blocked <> 8 + de Then
682                 MapData(X - 1, y).Blocked = 8 + de
684                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
686                 MapInfo.Changed = 1

                End If

            Else

688             If FrmRender.IsNorte(X, y - 1) Then iz = iz + 4
690             If FrmRender.IsSur(X, y + 1) Then iz = iz + 1
692             If FrmRender.IsEste(X + 1, y) Then iz = iz + 8
694             If FrmRender.IsNorte(X - 1, y - 1) Then de = de + 4
696             If FrmRender.IsSur(X - 1, y + 1) Then de = de + 1
698             If FrmRender.IsOeste(X - 2, y) Then de = de + 2
700             If MapData(X + 1, y - 2).particle_Index <> 234 Then
702                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 234"

                End If

704             If MapData(X + 1, y).luz.Rango = 0 Then
706                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

708             If MapData(X, y).Blocked <> 2 + iz Then
710                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

712             If MapData(X - 1, y).Blocked <> 8 + de Then
714                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************5626*************
716     If (MapData(X, y).Graphic(3).grhindex = 5626) Then
718         If FrmRender.chkFaroles.Value = 1 Then
720             If MapData(X, y - 2).particle_Index <> 237 Or MapData(X, y - 1).particle_Index <> 303 Then
722                 MapData(X, y - 2).particle_Index = 237
724                 MapData(X, y - 1).particle_Index = 303
726                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 237"
728                 MapInfo.Changed = 1

                End If

730             If MapData(X, y).luz.Rango = 0 Then

732                 With MapData(X, y).luz
734                     .Rango = 103
736                     .color = 16777215

                    End With

738                 MapInfo.Changed = 1
740                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

742             If MapData(X, y).Blocked <> 15 Then
744                 MapData(X, y).Blocked = 15
746                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
748                 MapInfo.Changed = 1

                End If

            Else

750             If MapData(X, y - 2).particle_Index <> 237 Then
752                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 237"

                End If

754             If MapData(X, y).luz.Rango = 0 Then
756                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

758             If MapData(X, y).Blocked <> 15 Then
760                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************12748*************
762     If (MapData(X, y).Graphic(3).grhindex = 12748) Then
764         If FrmRender.chkFaroles.Value = 1 Then
766             If MapData(X, y - 1).particle_Index <> 272 Or MapData(X, y).particle_Index <> 303 Then
768                 MapData(X, y - 1).particle_Index = 272
770                 MapData(X, y).particle_Index = 303
772                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 272"
774                 MapInfo.Changed = 1

                End If

776             If MapData(X, y + 1).luz.Rango = 0 Then

778                 With MapData(X, y + 1).luz
780                     .Rango = 103
782                     .color = 16777215

                    End With

784                 MapInfo.Changed = 1
786                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

788             If MapData(X, y).Blocked <> 15 Then
790                 MapData(X, y).Blocked = 15
792                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
794                 MapInfo.Changed = 1

                End If

            Else

796             If MapData(X, y - 1).particle_Index <> 272 Then
798                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 272"

                End If

800             If MapData(X, y + 1).luz.Rango = 0 Then
802                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

804             If MapData(X, y).Blocked <> 15 Then
806                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************30904*************
808     If (MapData(X, y).Graphic(3).grhindex = 30904) Then
810         If FrmRender.chkFaroles.Value = 1 Then
812             If MapData(X, y - 1).particle_Index <> 247 Or MapData(X, y).particle_Index <> 303 Then
814                 MapData(X, y - 1).particle_Index = 247
816                 MapData(X, y).particle_Index = 303
818                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 247"
820                 MapInfo.Changed = 1

                End If

822             If MapData(X, y).luz.Rango = 0 Then

824                 With MapData(X, y).luz
826                     .Rango = 103
828                     .color = 16777215

                    End With

830                 MapInfo.Changed = 1
832                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

834             If MapData(X, y).Blocked <> 15 Then
836                 MapData(X, y).Blocked = 15
838                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
840                 MapInfo.Changed = 1

                End If

            Else

842             If MapData(X, y - 1).particle_Index <> 247 Then
844                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 247"

                End If

846             If MapData(X, y).luz.Rango = 0 Then
848                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

850             If MapData(X, y).Blocked <> 15 Then
852                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************30905*************
854     If (MapData(X, y).Graphic(3).grhindex = 30905) Then
856         If FrmRender.chkFaroles.Value = 1 Then
858             If MapData(X, y - 1).particle_Index <> 247 Or MapData(X, y).particle_Index <> 303 Then
860                 MapData(X, y - 1).particle_Index = 247
862                 MapData(X, y).particle_Index = 303
864                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 1 & " :::: : 247"
866                 MapInfo.Changed = 1

                End If

868             If MapData(X, y).luz.Rango = 0 Then

870                 With MapData(X, y).luz
872                     .Rango = 103
874                     .color = 16777215

                    End With

876                 MapInfo.Changed = 1
878                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

880             If MapData(X, y).Blocked <> 15 Then
882                 MapData(X, y).Blocked = 15
884                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
886                 MapInfo.Changed = 1

                End If

            Else

888             If MapData(X, y - 1).particle_Index <> 247 Then
890                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 1 & " :::: : 247"

                End If

892             If MapData(X, y).luz.Rango = 0 Then
894                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

896             If MapData(X, y).Blocked <> 15 Then
898                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                End If

            End If

        End If

        '**********************************
        '************953*************
900     If (MapData(X, y).Graphic(3).grhindex = 953) Then
902         If FrmRender.chkFaroles.Value = 1 Then
904             If MapData(X + 1, y - 2).particle_Index <> 315 Or MapData(X - 1, y - 1).particle_Index <> 313 Then
906                 MapData(X + 1, y - 2).particle_Index = 315
908                 MapData(X - 1, y - 1).particle_Index = 313
910                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 315"
912                 MapInfo.Changed = 1

                End If

914             If MapData(X, y).luz.Rango = 0 Then

916                 With MapData(X, y).luz
918                     .Rango = 103
920                     .color = 16777215

                    End With

922                 MapInfo.Changed = 1
924                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

926             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
928                 MapData(X, y).Blocked = 2
930                 MapData(X - 1, y).Blocked = 8
932                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
934                 MapInfo.Changed = 1

                End If

            Else

936             If MapData(X + 1, y - 2).particle_Index <> 315 Then
938                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 315"

                End If

940             If MapData(X, y).luz.Rango = 0 Then
942                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

944             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
946                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************952*************
948     If (MapData(X, y).Graphic(3).grhindex = 952) Then
950         If FrmRender.chkFaroles.Value = 1 Then
952             If MapData(X, y - 2).particle_Index <> 314 Or MapData(X - 2, y - 1).particle_Index <> 313 Then
954                 MapData(X, y - 2).particle_Index = 314
956                 MapData(X - 2, y - 1).particle_Index = 313
958                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 314"
960                 MapInfo.Changed = 1

                End If

962             If MapData(X, y).luz.Rango = 0 Then

964                 With MapData(X, y).luz
966                     .Rango = 103
968                     .color = 16777215

                    End With

970                 MapInfo.Changed = 1
972                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

974             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
976                 MapData(X, y).Blocked = 2
978                 MapData(X - 1, y).Blocked = 8
980                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
982                 MapInfo.Changed = 1

                End If

            Else

984             If MapData(X, y - 2).particle_Index <> 314 Then
986                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 314"

                End If

988             If MapData(X, y).luz.Rango = 0 Then
990                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                End If

992             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
994                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                End If

            End If

        End If

        '**********************************
        '************951*************
996     If (MapData(X, y).Graphic(3).grhindex = 951) Then
998         If FrmRender.chkFaroles.Value = 1 Then
1000             If MapData(X - 1, y - 2).particle_Index <> 312 Or MapData(X - 2, y - 1).particle_Index <> 313 Then
1002                 MapData(X - 1, y - 2).particle_Index = 312
1004                 MapData(X - 2, y - 1).particle_Index = 313
1006                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 312"
1008                 MapInfo.Changed = 1

                 End If

1010             If MapData(X, y).luz.Rango = 0 Then

1012                 With MapData(X, y).luz
1014                     .Rango = 103
1016                     .color = 16777215

                     End With

1018                 MapInfo.Changed = 1
1020                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1022             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
1024                 MapData(X, y).Blocked = 2
1026                 MapData(X - 1, y).Blocked = 8
1028                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
1030                 MapInfo.Changed = 1

                 End If

             Else

1032             If MapData(X - 1, y - 2).particle_Index <> 312 Then
1034                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 312"

                 End If

1036             If MapData(X, y).luz.Rango = 0 Then
1038                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1040             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
1042                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                 End If

             End If

         End If

         '**********************************
         '************12750*************
1044     If (MapData(X, y).Graphic(3).grhindex = 12750) Then
1046         If FrmRender.chkFaroles.Value = 1 Then
1048             If MapData(X, y - 2).particle_Index <> 274 Or MapData(X - 2, y - 1).particle_Index <> 313 Then
1050                 MapData(X, y - 2).particle_Index = 274
1052                 MapData(X - 2, y - 1).particle_Index = 313
1054                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 274"
1056                 MapInfo.Changed = 1

                 End If

1058             If MapData(X, y).luz.Rango = 0 Then

1060                 With MapData(X, y).luz
1062                     .Rango = 103
1064                     .color = 16777215

                     End With

1066                 MapInfo.Changed = 1
1068                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                 End If

1070             If MapData(X + 1, y).Blocked <> 15 Then
1072                 MapData(X + 1, y).Blocked = 15
1074                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
1076                 MapInfo.Changed = 1

                 End If

             Else

1078             If MapData(X, y - 2).particle_Index <> 274 Then
1080                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 274"

                 End If

1082             If MapData(X, y).luz.Rango = 0 Then
1084                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                  End If

1086             If MapData(X + 1, y).Blocked <> 15 Then
1088                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                  End If

              End If

          End If

          '**********************************
          '************12749*************
1090     If (MapData(X, y).Graphic(3).grhindex = 12749) Then
1092         If FrmRender.chkFaroles.Value = 1 Then
1094             If MapData(X, y - 2).particle_Index <> 273 Or MapData(X - 1, y - 1).particle_Index <> 313 Then
1096                 MapData(X, y - 2).particle_Index = 273
1098                 MapData(X - 1, y - 1).particle_Index = 313
1100                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 273"
1102                 MapInfo.Changed = 1

                  End If

1104             If MapData(X, y - 1).luz.Rango = 0 Then

1106                 With MapData(X, y - 1).luz
1108                     .Rango = 103
1110                     .color = 16777215

                      End With

1112                 MapInfo.Changed = 1
1114                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                  End If

1116             If MapData(X - 1, y).Blocked <> 15 Then
1118                 MapData(X - 1, y).Blocked = 15
1120                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
1122                 MapInfo.Changed = 1

                  End If

              Else

1124             If MapData(X, y - 2).particle_Index <> 273 Then
1126                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 273"

                  End If

1128             If MapData(X, y - 1).luz.Rango = 0 Then
1130                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                  End If

1132             If MapData(X - 1, y).Blocked <> 15 Then
1134                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X - 1 & ", " & y

                  End If

              End If

          End If

          '**********************************
          '************12747*************
1136     If (MapData(X, y).Graphic(3).grhindex = 12747) Then
1138         If FrmRender.chkFaroles.Value = 1 Then
1140             If MapData(X, y - 3).particle_Index <> 271 Or MapData(X - 1, y - 2).particle_Index <> 313 Then
1142                 MapData(X, y - 3).particle_Index = 271
1144                 MapData(X - 1, y - 2).particle_Index = 313
1146                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Partícula en: " & X & ", " & y - 3 & " :::: : 271"
1148                 MapInfo.Changed = 1

                  End If

1150             If MapData(X, y - 1).luz.Rango = 0 Then

1152                 With MapData(X, y - 1).luz
1154                     .Rango = 103
1156                     .color = 16777215

                      End With

1158                 MapInfo.Changed = 1
1160                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca Luz en: " & X & ", " & y & " :::: Rango de: 103"

                  End If

1162             If MapData(X, y).Blocked <> 15 Then
1164                 MapData(X, y).Blocked = 15
1166                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X & ", " & y
1168                 MapInfo.Changed = 1

                  End If

              Else

1170             If MapData(X, y - 3).particle_Index <> 271 Then
1172                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Partícula en: " & X & ", " & y - 3 & " :::: : 271"

                  End If

1174             If MapData(X, y).Blocked <> 15 Then
1176                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta colocar bloqueo: " & X & ", " & y

                  End If

1178             If MapData(X, y - 1).luz.Rango = 0 Then
1180                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Falta Luz en: " & X & ", " & y & " :::: Rango de: 103"

                  End If

              End If

          End If

          '**********************************
          '******************2913****************
1182     If MapData(X, y).Graphic(3).grhindex = 2913 Then
1184         If FrmRender.chkFaroles.Value = 1 Then
1186             If MapData(X, y).particle_Index <> 249 Then
1188                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 249"
1190                 MapData(X, y).particle_Index = 249
1192                 MapInfo.Changed = 1

                  End If

              Else

1194             If MapData(X, y).particle_Index <> 249 Then
1196                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: FALTA la Particula = 249"

                  End If

              End If

          End If

          '*************************************************
          '******************2909****************
1198     If MapData(X, y).Graphic(3).grhindex = 2909 Then
1200         If FrmRender.chkFaroles.Value = 1 Then
1202             If MapData(X, y).particle_Index <> 249 Then
1204                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 249"
1206                 MapData(X, y).particle_Index = 249
1208                 MapInfo.Changed = 1

                    End If

                Else

1210             If MapData(X, y).particle_Index <> 249 Then
1212                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: FALTA la Particula = 249"

                    End If

                End If

            End If

            '*************************************************
            '******************2917****************
1214     If MapData(X, y).Graphic(3).grhindex = 2917 Then
1216         If FrmRender.chkFaroles.Value = 1 Then
1218             If MapData(X, y).particle_Index <> 249 Then
1220                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 249"
1222                 MapData(X, y).particle_Index = 249
1224                 MapInfo.Changed = 1

                    End If

                Else

1226             If MapData(X, y).particle_Index <> 249 Then
1228                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: FALTA la Particula = 249"

                    End If

                End If

            End If

            '*************************************************
            '*********************************************************************
            'Candelabros Iglesia 49407 183 By ReyarB
            '*********************************************************************
1230     If (MapData(X, y).Graphic(3).grhindex = 49407) Then
1232         If FrmRender.chkFaroles.Value = 1 Then
1234             If MapData(X, y).particle_Index <> 239 Then
1236                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 239"
1238                 MapData(X, y).particle_Index = 239
1240                 MapInfo.Changed = 1

                    End If

1242             If MapData(X - 1, y).particle_Index <> 240 Then
1244                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 1 & " :::: Se puso la Particula = 240"
1246                 MapData(X - 1, y).particle_Index = 240
1248                 MapInfo.Changed = 1

                    End If

1250             If MapData(X + 1, y - 1).particle_Index <> 241 Then
1252                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X + 1 & ", " & y - 2 & " :::: Se puso la Particula = 241"
1254                MapData(X + 1, y - 1).particle_Index = 241
1256                MapInfo.Changed = 1

                     End If

1258            If MapData(X - 1, y - 1).particle_Index <> 240 Then
1260                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 2 & " :::: Se puso la Particula = 240"
1262                MapData(X - 1, y - 1).particle_Index = 240
1264                MapInfo.Changed = 1

                     End If

                 Else

1266            If MapData(X, y).particle_Index <> 239 Then
1268                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 239"

                     End If

1270            If MapData(X - 1, y).particle_Index <> 240 Then
1272                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 1 & " :::: Falta la Particula = 240"

                     End If

1274            If MapData(X + 1, y - 1).particle_Index <> 241 Then
1276                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X + 1 & ", " & y - 2 & " :::: Falta la Particula = 241"

                     End If

1278            If MapData(X - 1, y - 1).particle_Index <> 240 Then
1280                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 2 & " :::: Falta la Particula = 240"

                     End If

                 End If

             End If

             '**************************************************
             '*********************************************************************
             'Candelabros Iglesia 12716 By ReyarB
             '*********************************************************************
1282    If (MapData(X, y).Graphic(3).grhindex = 12716) Or (MapData(X, y).Graphic(4).grhindex = 12716) Then
1284        If FrmRender.chkFaroles.Value = 1 Then
1286            If MapData(X, y - 1).particle_Index <> 239 Then
1288                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 239"
1290                MapData(X, y - 1).particle_Index = 239
1292                MapInfo.Changed = 1

                     End If

1294            If MapData(X - 1, y - 1).particle_Index <> 240 Then
1296                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 1 & " :::: Se puso la Particula = 240"
1298                MapData(X - 1, y - 1).particle_Index = 240
1300                MapInfo.Changed = 1

                     End If

1302            If MapData(X + 1, y - 2).particle_Index <> 241 Then
1304                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X + 1 & ", " & y - 2 & " :::: Se puso la Particula = 241"
1306                MapData(X + 1, y - 2).particle_Index = 241
1308                MapInfo.Changed = 1

                     End If

1310            If MapData(X - 1, y - 2).particle_Index <> 240 Then
1312                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 2 & " :::: Se puso la Particula = 240"
1314                MapData(X - 1, y - 2).particle_Index = 240
1316                MapInfo.Changed = 1

                     End If

                 Else

1318            If MapData(X, y - 1).particle_Index <> 239 Then
1320                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 239"

                     End If

1322            If MapData(X - 1, y - 1).particle_Index <> 240 Then
1324                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 1 & " :::: Falta la Particula = 240"

                     End If

1326            If MapData(X + 1, y - 2).particle_Index <> 241 Then
1328                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X + 1 & ", " & y - 2 & " :::: Falta la Particula = 241"

                     End If

1330            If MapData(X - 1, y - 2).particle_Index <> 240 Then
1332                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 2 & " :::: Falta la Particula = 240"

                     End If

                 End If

             End If

             '**************************************************
             '*********************************************************************
             'Candelabros Iglesia 4242 4243 183 By ReyarB
             '*********************************************************************
1334    If (MapData(X, y).Graphic(3).grhindex = 4243) Or (MapData(X, y).Graphic(4).grhindex = 4243) Then
1336        If FrmRender.chkFaroles.Value = 1 Then
1338            If MapData(X, y - 1).particle_Index <> 255 Then
1340                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 255"
1342                MapData(X, y - 1).particle_Index = 255
1344                MapInfo.Changed = 1

                     End If

                 Else

1346            If MapData(X, y - 1).particle_Index <> 255 Then
1348                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 255"

                     End If

                 End If

             End If

1350    If (MapData(X, y).Graphic(3).grhindex = 4242) Or (MapData(X, y).Graphic(4).grhindex = 4242) Then
1352        If FrmRender.chkFaroles.Value = 1 Then
1354            If MapData(X, y - 1).particle_Index <> 256 Then
1356                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1&; " :::: Se puso la Particula = 256"
1358                MapData(X, y - 1).particle_Index = 256
1360                MapInfo.Changed = 1

                     End If

                 Else

1362            If MapData(X, y - 1).particle_Index <> 256 Then
1364                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1&; " :::: Falta la Particula = 256"

                     End If

                 End If

             End If

             '*********************************************************************
             'Candelabros 3 velas Iglesia 49390 257 258 259 By ReyarB
             '*********************************************************************
1366    If (MapData(X, y).Graphic(3).grhindex = 49390) Or (MapData(X, y).Graphic(4).grhindex = 49390) Or (MapData(X, y).Graphic(3).grhindex = 49395) Or (MapData(X, y).Graphic(4).grhindex = 49395) Then
1368        If FrmRender.chkFaroles.Value = 1 Then
1370            If MapData(X, y - 2).particle_Index <> 258 Then
1372                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 258"
1374                MapData(X, y - 2).particle_Index = 258
1376                MapInfo.Changed = 1

                     End If

                 Else

1378            If MapData(X, y - 2).particle_Index <> 258 Then
1380                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 258"

                     End If

                 End If

1382        If FrmRender.chkFaroles.Value = 1 Then
1384            If MapData(X, y - 3).particle_Index <> 259 Then
1386                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 259"
1388                MapData(X, y - 3).particle_Index = 259
1390                MapInfo.Changed = 1

                     End If

                 Else

1392            If MapData(X, y - 3).particle_Index <> 259 Then
1394                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 259"

                     End If

                 End If

1396        If FrmRender.chkFaroles.Value = 1 Then
1398            If MapData(X, y - 1).particle_Index <> 257 Then
1400                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 257"
1402                MapData(X, y - 1).particle_Index = 257
1404                MapInfo.Changed = 1

                     End If

                 Else

1406            If MapData(X, y - 1).particle_Index <> 257 Then
1408                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 257"

                     End If

                 End If

             End If

             '*********************************************************************
             'Candelabros 3 velas Iglesia 49390 257 258 259 By ReyarB
             '*********************************************************************
1410    If (MapData(X, y).Graphic(3).grhindex = 50806) Then
1412        If FrmRender.chkFaroles.Value = 1 Then
1414            If MapData(X, y - 2).particle_Index <> 260 Then
1416                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 2 & " :::: Se puso la Particula = 260"
1418                MapData(X, y - 2).particle_Index = 260
1420                MapInfo.Changed = 1

                     End If

                 Else

1422            If MapData(X, y - 2).particle_Index <> 260 Then
1424                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 2 & " :::: Falta la Particula = 260"

                     End If

                 End If

1426        If FrmRender.chkFaroles.Value = 1 Then
1428            If MapData(X, y - 3).particle_Index <> 261 Then
1430                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Se puso la Particula = 261"
1432                MapData(X, y - 3).particle_Index = 261
1434                MapInfo.Changed = 1

                     End If

                 Else

1436            If MapData(X, y - 3).particle_Index <> 261 Then
1438                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Falta la Particula = 261"

                     End If

                 End If

1440        If FrmRender.chkFaroles.Value = 1 Then
1442            If MapData(X, y - 1).particle_Index <> 262 Then
1444                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 262"
1446                MapData(X, y - 1).particle_Index = 262
1448                MapInfo.Changed = 1

                     End If

                 Else

1450            If MapData(X, y - 1).particle_Index <> 262 Then
1452                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 262"

                     End If

                 End If

             End If

             '*********************************************************************
             'Candelabros 3 velas Iglesia 50808 263 264 265 By ReyarB
             '*********************************************************************
1454    If (MapData(X, y).Graphic(3).grhindex = 50808) Then
1456        If FrmRender.chkFaroles.Value = 1 Then
1458            If MapData(X, y - 2).particle_Index <> 263 Then
1460                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 2 & " :::: Se puso la Particula = 263"
1462                MapData(X, y - 2).particle_Index = 263
1464                MapInfo.Changed = 1

                     End If

                 Else

1466            If MapData(X, y - 2).particle_Index <> 263 Then
1468                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 2 & " :::: Falta la Particula = 263"

                     End If

                 End If

1470        If FrmRender.chkFaroles.Value = 1 Then
1472            If MapData(X, y - 1).particle_Index <> 264 Then
1474                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 264"
1476                MapData(X, y - 1).particle_Index = 264
1478                MapInfo.Changed = 1

                     End If

                 Else

1480            If MapData(X, y - 1).particle_Index <> 264 Then
1482                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 264"

                     End If

                 End If

1484        If FrmRender.chkFaroles.Value = 1 Then
1486            If MapData(X, y - 3).particle_Index <> 265 Then
1488                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Se puso la Particula = 265"
1490                MapData(X, y - 3).particle_Index = 265
1492                MapInfo.Changed = 1

                     End If

                 Else

1494            If MapData(X, y - 3).particle_Index <> 265 Then
1496                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Falta la Particula = 265"

                     End If

                 End If

             End If

             '*********************************************************************
             'Candelabros 3 velas Iglesia 49404 49405  By ReyarB
             '*********************************************************************
1498    If (MapData(X, y).Graphic(3).grhindex = 49405) Then
1500        If FrmRender.chkFaroles.Value = 1 Then
1502            If MapData(X, y).particle_Index <> 266 Then
1504                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 266"
1506                MapData(X, y).particle_Index = 266
1508                MapInfo.Changed = 1

                     End If

                 Else

1510            If MapData(X, y).particle_Index <> 266 Then
1512                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 266"

                     End If

                 End If

             End If

1514    If (MapData(X, y).Graphic(3).grhindex = 49404) Then
1516        If FrmRender.chkFaroles.Value = 1 Then
1518            If MapData(X, y).particle_Index <> 268 Then
1520                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 268"
1522                MapData(X, y).particle_Index = 268
1524                MapInfo.Changed = 1

                     End If

                 Else

1526            If MapData(X, y).particle_Index <> 268 Then
1528                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Falta la Particula = 268"

                     End If

                 End If

             End If

             '*********************************************************************
             'Farol Bander 2640 by ReyarB
             '*********************************************************************
1530    If MapData(X, y).Graphic(3).grhindex = 2460 Then
1532        If FrmRender.chkFaroles.Value = 1 Then
1534            If MapData(X, y - 3).particle_Index <> 269 Then
1536                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Se puso la Particula = 269"
1538                MapData(X, y - 3).particle_Index = 269
1540                MapInfo.Changed = 1

                     End If

1542            If MapData(X - 1, y - 3).particle_Index <> 270 Then
1544                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 3 & " :::: Se puso la Particula = 270"
1546                MapData(X - 1, y - 3).particle_Index = 270
1548                MapInfo.Changed = 1

                     End If

1550            If MapData(X, y).Blocked <> 15 Then
1552                MapData(X, y).Blocked = 15
1554                Print #handle, FrmMain.MapPest(4).Caption & " ::: Se coloca bloqueo en: " & X - 1 & ", " & y
1556                MapInfo.Changed = 1

                     End If

                 Else

1558            If MapData(X, y - 3).particle_Index <> 269 Then
1560                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 3 & " :::: Falta la Particula = 269"

                     End If

1562            If MapData(X - 1, y - 3).particle_Index <> 270 Then
1564                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X - 1 & ", " & y - 3 & " :::: Falta la Particula = 270"

                     End If

                 End If

             End If

             '*********************************************************************
             'Gas de Pociones 2093 by ReyarB
             '*********************************************************************
1566    If MapData(X, y).Graphic(3).grhindex = 2093 Or MapData(X, y).Graphic(3).grhindex = 28223 Then
1568        If FrmRender.chkFaroles.Value = 1 Then
1570            If MapData(X, y - 1).particle_Index <> 275 Then
1572                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 275"
1574                MapData(X, y - 1).particle_Index = 275
1576                MapInfo.Changed = 1

                     End If

1578            If MapData(X, y).particle_Index <> 276 Then
1580                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Se puso la Particula = 276"
1582                MapData(X, y).particle_Index = 276
1584                MapInfo.Changed = 1

                     End If

                 Else

1586            If MapData(X, y - 1).particle_Index <> 275 Then
1588                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 1 & " :::: Falta la Particula = 275"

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
