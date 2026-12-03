VERSION 5.00
Begin VB.Form FrmMundo 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Reenderizador de mundo por Ladder"
   ClientHeight    =   9900
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7980
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   660
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   532
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkTransladar 
      Caption         =   "Transladar"
      Height          =   255
      Left            =   3600
      TabIndex        =   14
      Top             =   300
      Width           =   1095
   End
   Begin VB.CheckBox vacio 
      Caption         =   "Vacio"
      Height          =   195
      Left            =   2760
      TabIndex        =   13
      Top             =   300
      Width           =   735
   End
   Begin VB.CheckBox chkAgua 
      Caption         =   "Agua"
      Height          =   255
      Left            =   2760
      TabIndex        =   12
      Top             =   540
      Width           =   735
   End
   Begin VB.CommandButton cmdExportarPlano 
      Caption         =   "Exportar mapa"
      Height          =   360
      Left            =   5160
      TabIndex        =   10
      Top             =   60
      Width           =   1455
   End
   Begin VB.CommandButton cmdGrabarWorldData 
      Caption         =   "Grabar WorldData"
      Height          =   360
      Left            =   5160
      TabIndex        =   9
      Top             =   360
      Width           =   1455
   End
   Begin VB.PictureBox picture1 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   8910
      Left            =   120
      ScaleHeight     =   594
      ScaleMode       =   0  'User
      ScaleWidth      =   576
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   840
      Width           =   7680
      Begin VB.Image imgSwitchWorld 
         Height          =   435
         Index           =   1
         Left            =   8790
         Tag             =   "0"
         Top             =   0
         Width           =   435
      End
      Begin VB.Label lblPos 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   180
         TabIndex        =   8
         Top             =   8220
         Width           =   60
      End
      Begin VB.Shape lblAllies 
         BorderColor     =   &H000000C0&
         FillColor       =   &H0000FFFF&
         Height          =   405
         Left            =   1920
         Top             =   2880
         Visible         =   0   'False
         Width           =   405
      End
   End
   Begin VB.TextBox txtalto 
      Height          =   285
      Left            =   2160
      TabIndex        =   5
      Text            =   "0"
      Top             =   360
      Width           =   495
   End
   Begin VB.TextBox txtancho 
      Height          =   285
      Left            =   1440
      TabIndex        =   3
      Text            =   "0"
      Top             =   360
      Width           =   495
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      ItemData        =   "frmMundo.frx":0000
      Left            =   120
      List            =   "frmMundo.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton cmdCommand1 
      Caption         =   "Renderizar"
      Height          =   360
      Left            =   6720
      TabIndex        =   0
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lblMapanumero 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "mapanumero"
      Height          =   195
      Left            =   3960
      TabIndex        =   15
      Top             =   480
      Visible         =   0   'False
      Width           =   930
   End
   Begin VB.Label lblmapa 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "asda"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   2880
      TabIndex        =   11
      Top             =   75
      Width           =   2115
   End
   Begin VB.Label lblAlto 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Alto:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   2160
      TabIndex        =   6
      Top             =   120
      Width           =   615
   End
   Begin VB.Label lblAncho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ancho:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1440
      TabIndex        =   4
      Top             =   120
      Width           =   615
   End
   Begin VB.Label lblMundo 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mundo:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   615
   End
End
Attribute VB_Name = "FrmMundo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Const TILE_SIZE = 27
Private Const MISSING_TILE_COLOR        As Long = &H404040
Private Const MISSING_TILE_TEXT_PADDING As Integer = 2

Public Sub cmdCommand1_Click()
        On Error GoTo cmdCommand1_Click_Err

        Dim precarga     As Picture
        Dim Pos_x        As Integer
        Dim Pos_y        As Integer
        Dim i            As Integer
        Dim mapImagePath As String

100     For i = 1 To Mundo(MundoSeleccionado).Alto * Mundo(MundoSeleccionado).Ancho
102         mapImagePath = App.Path & MAP_RENDER_FOLDER & MAP_RENDER_FILE_PREFIX & Mundo(MundoSeleccionado).MapIndice(i) & ".bmp"

104         If FileExist(mapImagePath, vbArchive) Then
106             Set precarga = LoadPicture(mapImagePath)
108             picture1.PaintPicture precarga, Pos_x, Pos_y
            Else
110             Call DrawMissingMapTile(Pos_x, Pos_y, Mundo(MundoSeleccionado).MapIndice(i))
            End If

112         Pos_x = Pos_x + TILE_SIZE

114         If i Mod Mundo(MundoSeleccionado).Ancho = 0 Then
116             Pos_y = Pos_y + TILE_SIZE
118             Pos_x = 0
            End If

120     Next i

        Exit Sub
cmdCommand1_Click_Err:
122     Call RegistrarError(Err.Number, Err.Description, "FrmMundo.cmdCommand1_Click", Erl)
124     Resume Next
End Sub

Private Sub DrawMissingMapTile(ByVal tileLeft As Integer, ByVal tileTop As Integer, ByVal mapNumber As Integer)

        On Error GoTo DrawMissingMapTile_Err

100     picture1.Line (tileLeft, tileTop)-(tileLeft + TILE_SIZE - 1, tileTop + TILE_SIZE - 1), MISSING_TILE_COLOR, BF
102     picture1.ForeColor = vbWhite
104     picture1.CurrentX = tileLeft + MISSING_TILE_TEXT_PADDING
106     picture1.CurrentY = tileTop + MISSING_TILE_TEXT_PADDING
108     picture1.Print CStr(mapNumber)

        Exit Sub
DrawMissingMapTile_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMundo.DrawMissingMapTile", Erl)

End Sub

Private Sub cmdExportarPlano_Click()

        Dim Imagen As IPictureDisp

100     Set Imagen = PICTURE1.image
102     SavePicture Imagen, App.Path & "\recursos\exportacion\mapa" & MundoSeleccionado & ".bmp"
104     SavePicture Imagen, App.Path & "\..\Recursos\interface\mapa" & MundoSeleccionado & ".bmp"
106     MsgBox ("Se han guardado los cambios.")
108     Set Imagen = Nothing

End Sub

Private Sub cmdGrabarWorldData_Click()

        Dim i       As Integer

        Dim j       As Byte

        Dim Manager As clsIniManager

100     Set Manager = New clsIniManager
102     Call Manager.Initialize(MapFile)
104     Call Manager.ChangeValue("INIT", "TotalWorlds", TotalWorlds)

106     For j = 1 To TotalWorlds
108         Call Manager.ChangeValue("WORLDMAP" & j, "Ancho", Mundo(j).Ancho)
110         Call Manager.ChangeValue("WORLDMAP" & j, "Alto", Mundo(j).Alto)

112         For i = 1 To Mundo(j).Ancho * Mundo(j).Alto
114             Call Manager.ChangeValue("WORLDMAP" & j, i, Mundo(j).MapIndice(i))
116         Next i
118     Next j

120     MsgBox "¡Archivo guardado!"
122     Call Manager.DumpFile(MapFile)
124     HuboCambios = False
126     Set Manager = Nothing

End Sub

Private Sub Combo1_Click()
100     MundoSeleccionado = FrmMundo.Combo1.ListIndex + 1
102     FrmMundo.txtancho = Mundo(MundoSeleccionado).Ancho
104     FrmMundo.txtalto = Mundo(MundoSeleccionado).Alto
106     PICTURE1.BackColor = vbBlack
        'picture1.Refresh
108     PICTURE1.ScaleMode = 3
110     PICTURE1.Height = Mundo(MundoSeleccionado).Alto * TILE_SIZE
112     PICTURE1.Width = Mundo(MundoSeleccionado).Ancho * TILE_SIZE
114     FrmMundo.cmdCommand1_Click

End Sub

Private Sub Form_Load()
100     Call CargarWorldData
102     PICTURE1.ScaleMode = 3
104     PICTURE1.Height = Mundo(MundoSeleccionado).Alto * TILE_SIZE
106     PICTURE1.Width = Mundo(MundoSeleccionado).Ancho * TILE_SIZE
108     PICTURE1.ScaleHeight = Mundo(MundoSeleccionado).Alto * TILE_SIZE
110     PICTURE1.ScaleWidth = Mundo(MundoSeleccionado).Ancho * TILE_SIZE

End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
100     MouseBoton = Button
102     MouseShift = Shift

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

100     If HuboCambios Then
102         If MsgBox("¡No se han guardado los cambios!" & vbNewLine & "¿Seguro desea salir?", vbYesNo, "¡NO SE GUARDO!") = vbNo Then
104             Cancel = True

            End If

        End If

End Sub

Private Sub Picture1_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
100     lblAllies.visible = True

        Dim POSX As Integer

        Dim PosY As Integer

        Dim Mapa As Integer

102     MouseBoton = Button
104     MouseShift = Shift
        ' Para obtener las coordenadas (x, y) del "slot" divido la posición del cursor
        ' por el tamaño de los tiles y me quedo solo con la parte entera
106     POSX = Int(X / TILE_SIZE) ' PosX = Valor entero entre 0 y (MAPAS_ANCHO - 1)
108     PosY = Int(y / TILE_SIZE) ' PosY = Valor entero entre 0 y (MAPAS_ALTO - 1)
        ' Uso estas coordeandas para calcular el índice del mapa
110     Mapa = POSX + PosY * Mundo(MundoSeleccionado).Ancho + 1  ' +1 porque los mapas empiezan en 1
        ' Luego multiplico por TILE_SIZE para tener la posición final en donde poner el indicador
112     POSX = POSX * TILE_SIZE
114     PosY = PosY * TILE_SIZE
116     lblAllies.Top = PosY
118     lblAllies.Left = POSX
120     lblmapa.Caption = "Mundo Nº: " & MundoSeleccionado & " - Mapa: " & Mundo(MundoSeleccionado).MapIndice(Mapa)
122     lblMapanumero.Caption = Mundo(MundoSeleccionado).MapIndice(Mapa)

124     If MouseBoton = 4 Then
126         If MapInfo.Changed = 1 Then
128             If MsgBox("El" & (FrmMain.MapPest(4).Caption) & MSGMod, vbExclamation + vbYesNo) = vbYes Then
130                 Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

                End If

            End If

132         Mapa = lblMapanumero.Caption
134         FileName = PATH_Save & NameMap_Save & Mapa & ".csm"

136         If FileExist(FileName, vbArchive) = False Then Exit Sub
138         Call modMapIO.NuevoMapa
140         DoEvents
142         modMapIO.AbrirMapa FileName
144         EngineRun = True
            Exit Sub

        End If

146     If chkTransladar And Not Translando Then
148         Translando = True
150         TempMapa = Mundo(MundoSeleccionado).MapIndice(Mapa)
152         TempIndice = Mapa
154         lblmapa.Caption = "Seleccione destino..."
156         lblAllies.BorderColor = vbYellow
            Exit Sub

        End If

158     If Translando Then
160         NuevoIndice = TempMapa
162         Mundo(MundoSeleccionado).MapIndice(TempIndice) = Mundo(MundoSeleccionado).MapIndice(Mapa)
164         Mundo(MundoSeleccionado).MapIndice(Mapa) = TempMapa
166         Call cmdCommand1_Click
168         HuboCambios = True
170         Translando = False
172         lblAllies.BorderColor = vbRed

        End If

174     If vacio Then
176         NuevoIndice = 300
178         Mundo(MundoSeleccionado).MapIndice(Mapa) = NuevoIndice
180         Call cmdCommand1_Click
182         HuboCambios = True
            Exit Sub

        End If

184     If chkAgua Then
186         NuevoIndice = 0
188         Mundo(MundoSeleccionado).MapIndice(Mapa) = NuevoIndice
190         Call cmdCommand1_Click
192         HuboCambios = True
            Exit Sub

        End If

194     If Button = 2 And MouseShift = 1 Then
196         NuevoIndice = 300
198         Mundo(MundoSeleccionado).MapIndice(Mapa) = NuevoIndice
200         Call cmdCommand1_Click
202         HuboCambios = True
            Exit Sub

        End If

204     If Button = 2 Then
206         NuevoIndice = InputBox("Ingrese nuevo indice de mapa:")

208         If IsNumeric(NuevoIndice) Then
210             Mundo(MundoSeleccionado).MapIndice(Mapa) = NuevoIndice
212             Call cmdCommand1_Click
214             HuboCambios = True
            Else
216             MsgBox "No valido"

            End If

        End If

End Sub

Private Sub picture1_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)

    ' picture1.ScaleWidth = 432
    ' picture1.ScaleHeight = 594
    ' picture1.Width = 432
    ' picture1.Height = 594
End Sub
