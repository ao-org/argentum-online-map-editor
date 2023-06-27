VERSION 5.00
Begin VB.Form Form3 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Copiar Translados Automaticos"
   ClientHeight    =   3675
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4080
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3675
   ScaleWidth      =   4080
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox Izquierdo 
      Caption         =   "Izquierdo"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1320
      Width           =   1095
   End
   Begin VB.CheckBox Derecho 
      Caption         =   "Derecho"
      Height          =   255
      Left            =   2880
      TabIndex        =   3
      Top             =   1320
      Width           =   1095
   End
   Begin VB.CheckBox Inferior 
      Caption         =   "Inferior"
      Height          =   255
      Left            =   1560
      TabIndex        =   2
      Top             =   2280
      Width           =   1095
   End
   Begin VB.CheckBox Superior 
      Caption         =   "Superior"
      Height          =   255
      Left            =   1560
      TabIndex        =   1
      Top             =   480
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Comenzar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   720
      TabIndex        =   0
      Top             =   2640
      Width           =   2655
   End
   Begin VB.Label lblMapaActual 
      Alignment       =   2  'Center
      Caption         =   "Mapa Actual"
      Height          =   375
      Left            =   1320
      TabIndex        =   10
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   1320
      TabIndex        =   9
      Top             =   1320
      Width           =   1455
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   255
      Left            =   1560
      TabIndex        =   8
      Top             =   2040
      Width           =   2295
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   375
      Left            =   2880
      TabIndex        =   7
      Top             =   1080
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   255
      Left            =   1560
      TabIndex        =   6
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   1095
   End
End
Attribute VB_Name = "Form3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub Command1_Click()
        'FrmMain.Timer4.Enabled = True
    
        On Error GoTo Command1_Click_Err
    
100     FrmMain.Dialog.FileName = PATH_Save & NameMap_Save & CLng(Label5.Caption) & ".csm"
102     FrmMain.mnuGuardarMapa_Click
104     Label5.Caption = MapaActual
106     Call HacerTranslados
108     Label5.Caption = 0
    
        Exit Sub

Command1_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "Form3.Command1_Click", Erl)

112     Resume Next
    
End Sub

Public Sub LogError(Desc As String)

        On Error GoTo ErrHandler

        Dim nfile As Integer

100     nfile = FreeFile ' obtenemos un canal
102     Open App.Path & "\logs\errores.log" For Append Shared As #nfile
104     Print #nfile, Date & " " & Time & " " & Desc
106     Close #nfile

        Exit Sub

ErrHandler:

End Sub

Public Sub HacerTranslados()
    
        On Error GoTo HacerTranslados_Err
    
100     Label5.Caption = MapaActual

        Dim X As Integer

        Dim y As Integer

        'Izquierda
102     X = 13

104     For y = (MinYBorder + 1) To (MaxYBorder - 1)

106         If MapData(X, y).TileExit.Map <> 0 Then
108             Label1.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'arriba
110     y = 10

112     For X = (MinXBorder + 1) To (MaxXBorder - 1)

114         If MapData(X, y).TileExit.Map <> 0 Then
116             Label2.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'Derecha
118     X = 88

120     For y = (MinYBorder + 1) To (MaxYBorder - 1)

122         If MapData(X, y).TileExit.Map <> 0 Then
124             Label3.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'Abajo
126     y = 91

128     For X = (MinXBorder + 1) To (MaxXBorder - 1)

130         If MapData(X, y).TileExit.Map <> 0 Then
132             Label4.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next

134     If Superior.Value = vbChecked Then
136         If CLng(Label2.Caption) = 0 Then
138             Label2.Caption = MapData(49, 10).TileExit.Map

140             If CLng(Label2.Caption) = 0 Then
142                 Call LogError("Mapa " & Label5.Caption & " sin translado")
144                 MsgBox "arriba cancelado con dos intentos"
                    Exit Sub

                End If

            End If

            ' ver ReyarB
146         SeleccionIX = 1
148         SeleccionFX = 100
150         SeleccionIY = 10
152         SeleccionFY = 21
154         Call CopiarSeleccion

156         If FileExist(PATH_Save & NameMap_Save & CLng(Label2.Caption) & ".csm", vbArchive) = True Then
158             Call modMapIO.NuevoMapa
160             FrmMain.Dialog.FileName = PATH_Save & NameMap_Save & CLng(Label2.Caption) & ".csm"
162             modMapIO.AbrirMapa FrmMain.Dialog.FileName

164             FrmMain.mnuReAbrirMapa.Enabled = True

            End If
    
166         SobreX = 1
168         SobreY = 90
170         Call PegarSeleccion
172         Call modEdicion.Bloquear_Bordes
174         FrmMain.mnuGuardarMapa_Click

            'Call Form_Load
    
176         If CLng(Label4.Caption) = 0 Then
178             Label4.Caption = MapData(49, 91).TileExit.Map

180             If CLng(Label4.Caption) = 0 Then
182                 Call LogError("Mapa " & Label5.Caption & " sin translado")
                    Exit Sub

                End If

            End If
    
184         If FileExist(PATH_Save & NameMap_Save & CLng(Label5.Caption) & ".csm", vbArchive) = True Then
186             Call modMapIO.NuevoMapa
188             FrmMain.Dialog.FileName = PATH_Save & NameMap_Save & CLng(Label5.Caption) & ".csm"
190             modMapIO.AbrirMapa FrmMain.Dialog.FileName
    
192             FrmMain.mnuReAbrirMapa.Enabled = True

            End If

        End If

        'Izquierda
194     X = 13

196     For y = (MinYBorder + 1) To (MaxYBorder - 1)

198         If MapData(X, y).TileExit.Map <> 0 Then
200             Label1.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'arriba
202     y = 10

204     For X = (MinXBorder + 1) To (MaxXBorder - 1)

206         If MapData(X, y).TileExit.Map <> 0 Then
208             Label2.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'Derecha
210     X = 88

212     For y = (MinYBorder + 1) To (MaxYBorder - 1)

214         If MapData(X, y).TileExit.Map <> 0 Then
216             Label3.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'Abajo
218     y = 91

220     For X = (MinXBorder + 1) To (MaxXBorder - 1)

222         If MapData(X, y).TileExit.Map <> 0 Then
224             Label4.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next

226     If Inferior.Value = vbChecked Then
228         If CLng(Label4.Caption) = 0 Then
230             Label4.Caption = MapData(49, 91).TileExit.Map

232             If CLng(Label4.Caption) = 0 Then
234                 Call LogError("Mapa " & Label5.Caption & " sin translado")
236                 MsgBox "Abajo cancelado con dos intentos"
                    Exit Sub

                End If

            End If

            ' ver ReyarB
238         SeleccionIX = 1
240         SeleccionFX = 100
242         SeleccionIY = 81
244         SeleccionFY = 89

246         Call CopiarSeleccion

248         If FileExist(PATH_Save & NameMap_Save & CLng(Label4.Caption) & ".csm", vbArchive) = True Then
250             Call modMapIO.NuevoMapa
252             FrmMain.Dialog.FileName = PATH_Save & NameMap_Save & CLng(Label4.Caption) & ".csm"
254             modMapIO.AbrirMapa FrmMain.Dialog.FileName
                
256             FrmMain.mnuReAbrirMapa.Enabled = True

            End If
                
258         SobreX = 1
260         SobreY = 1
262         Call PegarSeleccion
264         Call modEdicion.Bloquear_Bordes
266         FrmMain.mnuGuardarMapa_Click
            
268         Call Form_Load
                
270         If FileExist(PATH_Save & NameMap_Save & CLng(Label5.Caption) & ".csm", vbArchive) = True Then
272             Call modMapIO.NuevoMapa
274             FrmMain.Dialog.FileName = PATH_Save & NameMap_Save & CLng(Label5.Caption) & ".csm"
276             modMapIO.AbrirMapa FrmMain.Dialog.FileName
                
278             FrmMain.mnuReAbrirMapa.Enabled = True

            End If

        End If

        'Izquierda
280     X = 13

282     For y = (MinYBorder + 1) To (MaxYBorder - 1)

284         If MapData(X, y).TileExit.Map <> 0 Then
286             Label1.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'arriba
288     y = 10

290     For X = (MinXBorder + 1) To (MaxXBorder - 1)

292         If MapData(X, y).TileExit.Map <> 0 Then
294             Label2.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'Derecha
296     X = 88

298     For y = (MinYBorder + 1) To (MaxYBorder - 1)

300         If MapData(X, y).TileExit.Map <> 0 Then
302             Label3.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'Abajo
304     y = 91

306     For X = (MinXBorder + 1) To (MaxXBorder - 1)

308         If MapData(X, y).TileExit.Map <> 0 Then
310             Label4.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next

312     If Derecho.Value = vbChecked Then
314         If CLng(Label3.Caption) = 0 Then
316             Label3.Caption = MapData(88, 49).TileExit.Map

318             If CLng(Label3.Caption) = 0 Then
320                 Call LogError("Mapa " & Label5.Caption & " sin translado")
322                 MsgBox "Derecha cancelado con dos intentos"
                    Exit Sub

                End If

            End If

            ' ver ReyarB
324         SeleccionIX = 76
326         SeleccionFX = 87
328         SeleccionIY = 1
330         SeleccionFY = 100
332         Call CopiarSeleccion

334         If FileExist(PATH_Save & NameMap_Save & CLng(Label3.Caption) & ".csm", vbArchive) = True Then
336             Call modMapIO.NuevoMapa
338             FrmMain.Dialog.FileName = PATH_Save & NameMap_Save & CLng(Label3.Caption) & ".csm"
340             modMapIO.AbrirMapa FrmMain.Dialog.FileName
                
342             FrmMain.mnuReAbrirMapa.Enabled = True

            End If
                
344         SobreX = 1
346         SobreY = 1
348         Call PegarSeleccion
350         Call modEdicion.Bloquear_Bordes
352         FrmMain.mnuGuardarMapa_Click

354         If FileExist(PATH_Save & NameMap_Save & CLng(Label5.Caption) & ".csm", vbArchive) = True Then
356             Call modMapIO.NuevoMapa
358             FrmMain.Dialog.FileName = PATH_Save & NameMap_Save & CLng(Label5.Caption) & ".csm"
360             modMapIO.AbrirMapa FrmMain.Dialog.FileName
                
362             FrmMain.mnuReAbrirMapa.Enabled = True

            End If

        End If
            
        'Izquierda
364     X = 13

366     For y = (MinYBorder + 1) To (MaxYBorder - 1)

368         If MapData(X, y).TileExit.Map <> 0 Then
370             Label1.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'arriba
372     y = 10

374     For X = (MinXBorder + 1) To (MaxXBorder - 1)

376         If MapData(X, y).TileExit.Map <> 0 Then
378             Label2.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'Derecha
380     X = 88

382     For y = (MinYBorder + 1) To (MaxYBorder - 1)

384         If MapData(X, y).TileExit.Map <> 0 Then
386             Label3.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        'Abajo
388     y = 91

390     For X = (MinXBorder + 1) To (MaxXBorder - 1)

392         If MapData(X, y).TileExit.Map <> 0 Then
394             Label4.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next

396     If Izquierdo.Value = vbChecked Then
398         If CLng(Label1.Caption) = 0 Then
400             Label1.Caption = MapData(12, 49).TileExit.Map

402             If CLng(Label1.Caption) = 0 Then
404                 Call LogError("Mapa " & Label5.Caption & " sin translado")
406                 MsgBox "Izquierda cancelado con dos intentos"
                    Exit Sub

                End If

            End If

            'ver ReyarB
408         SeleccionIX = 13
410         SeleccionFX = 25
412         SeleccionIY = 1
414         SeleccionFY = 100
416         Call CopiarSeleccion

418         If FileExist(PATH_Save & NameMap_Save & CLng(Label1.Caption) & ".csm", vbArchive) = True Then
420             Call modMapIO.NuevoMapa
422             FrmMain.Dialog.FileName = PATH_Save & NameMap_Save & CLng(Label1.Caption) & ".csm"
424             modMapIO.AbrirMapa FrmMain.Dialog.FileName
                
426             FrmMain.mnuReAbrirMapa.Enabled = True

            End If
                
428         SobreX = 88
430         SobreY = 1
432         Call PegarSeleccion
434         Call modEdicion.Bloquear_Bordes
436         FrmMain.mnuGuardarMapa_Click

438         If FileExist(PATH_Save & NameMap_Save & CLng(Label5.Caption) & ".csm", vbArchive) = True Then
440             Call modMapIO.NuevoMapa
442             FrmMain.Dialog.FileName = PATH_Save & NameMap_Save & CLng(Label5.Caption) & ".csm"
444             modMapIO.AbrirMapa FrmMain.Dialog.FileName
                
446             FrmMain.mnuReAbrirMapa.Enabled = True

            End If

        End If
            
448     Debug.Print "TERMINADO"
450     Unload Me
    
        Exit Sub

HacerTranslados_Err:
452     Call RegistrarError(Err.Number, Err.Description, "Form3.HacerTranslados", Erl)

454     Resume Next
    
End Sub

Private Sub Form_Load()
    
        On Error GoTo Form_Load_Err

        Dim X           As Integer

        Dim y           As Integer
    
        Dim ObtenerMapa As String
    
100     ObtenerMapa = FrmMain.MapPest(4).Caption
    
102     Label5.Caption = ReadField(3, ObtenerMapa, Asc("a"))

104     X = 13

106     For y = (MinYBorder + 1) To (MaxYBorder - 1)

108         If MapData(X, y).TileExit.Map <> 0 Then
110             Label1.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next

112     y = 10

114     For X = (MinXBorder + 1) To (MaxXBorder - 1)

116         If MapData(X, y).TileExit.Map <> 0 Then
118             Label2.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next

120     X = 88

122     For y = (MinYBorder + 1) To (MaxYBorder - 1)

124         If MapData(X, y).TileExit.Map <> 0 Then
126             Label3.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next

128     y = 91

130     For X = (MinXBorder + 1) To (MaxXBorder - 1)

132         If MapData(X, y).TileExit.Map <> 0 Then
134             Label4.Caption = MapData(X, y).TileExit.Map
                Exit For

            End If

        Next
    
        Exit Sub

Form_Load_Err:
136     Call RegistrarError(Err.Number, Err.Description, "Form3.Form_Load", Erl)

138     Resume Next
    
End Sub

