VERSION 5.00
Begin VB.Form AutoReparacion 
   Caption         =   "Autoreparacion de mapas"
   ClientHeight    =   6960
   ClientLeft      =   20160
   ClientTop       =   8460
   ClientWidth     =   7860
   LinkTopic       =   "Form4"
   ScaleHeight     =   6960
   ScaleWidth      =   7860
   Begin VB.Frame Frame1 
      Caption         =   "Autograbar bloqueos (click)"
      Height          =   4575
      Left            =   4800
      TabIndex        =   15
      Top             =   240
      Width           =   2895
      Begin VB.CommandButton Command1 
         Caption         =   "Grabar patron"
         Height          =   360
         Left            =   120
         TabIndex        =   17
         Top             =   3960
         Width           =   2655
      End
      Begin VB.PictureBox GRHBloq 
         Height          =   2175
         Left            =   120
         ScaleHeight     =   2115
         ScaleWidth      =   2475
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   360
         Width           =   2535
      End
   End
   Begin VB.Frame FraGaficosCon 
      Caption         =   "Gaficos con bloqueos en X-1 X X+1 Y"
      Height          =   2295
      Left            =   120
      TabIndex        =   9
      Top             =   2520
      Width           =   4575
      Begin VB.PictureBox Bloq3 
         AutoSize        =   -1  'True
         Height          =   1980
         Left            =   2400
         Picture         =   "AutoReparacion.frx":0000
         ScaleHeight     =   1920
         ScaleWidth      =   1920
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   240
         Width           =   1980
      End
      Begin VB.TextBox txtGrh3bloq 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   480
         TabIndex        =   12
         Text            =   "1"
         Top             =   840
         Width           =   1215
      End
      Begin VB.CommandButton cmdAgregar 
         Caption         =   "Agregar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   240
         TabIndex        =   11
         Top             =   360
         Width           =   1455
      End
      Begin VB.CommandButton cmdEliminar 
         Caption         =   "Eliminar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   240
         TabIndex        =   10
         Top             =   1320
         Width           =   1455
      End
   End
   Begin VB.Frame FraGraficosCon 
      Caption         =   "Graficos con bloqueo en X Y"
      Height          =   2295
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   4575
      Begin VB.PictureBox bloq1 
         AutoSize        =   -1  'True
         Height          =   1980
         Left            =   2400
         Picture         =   "AutoReparacion.frx":C044
         ScaleHeight     =   1920
         ScaleWidth      =   1920
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   240
         Width           =   1980
      End
      Begin VB.CommandButton cmdEliminarGRH 
         Caption         =   "Eliminar GRH"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   8
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox TxtAgregar 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   480
         TabIndex        =   7
         Text            =   "1"
         Top             =   840
         Width           =   1215
      End
      Begin VB.CommandButton cmdAgregarGHR 
         Caption         =   "Agregar GHR"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.TextBox TxtNroGRH 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   600
      TabIndex        =   2
      Top             =   5640
      Width           =   1215
   End
   Begin WorldEditor.lvButtons_H cmdCerrar 
      Height          =   495
      Left            =   1200
      TabIndex        =   0
      Top             =   6240
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   873
      Caption         =   "&Cerrar"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      cBack           =   -2147483633
   End
   Begin VB.Label lblPNG 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "?"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3120
      TabIndex        =   4
      Top             =   5640
      Width           =   1575
   End
   Begin VB.Label LvlCorresponde 
      Caption         =   "Ese GRH corresponde al Grafico"
      Height          =   255
      Left            =   2400
      TabIndex        =   3
      Top             =   5280
      Width           =   2415
   End
   Begin VB.Label LblGRH 
      Caption         =   "Nro de grh a bucar en los grafico"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   5280
      Width           =   2175
   End
End
Attribute VB_Name = "AutoReparacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Const BLOQ_EDITOR_CELL_SIZE As Long = 16
Private Const BLOQ_EDITOR_MIN_OFFSET As Long = -4
Private Const BLOQ_EDITOR_MAX_OFFSET As Long = 4

Private mBloqPattern(BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET, BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET) As Boolean
Private mCurrentPreviewGrh As Long
Private mPreviewOffsetX As Long
Private mPreviewOffsetY As Long
Private mPreviewWidth As Long
Private mPreviewHeight As Long
Private mLoadingPattern As Boolean


Private Sub cmdAgregar_Click()

        Dim iniFilePath   As String

        Dim grhNumber     As Long

        Dim fileContent   As String

        Dim newContent    As String

        Dim fileNumber    As Integer

        Dim Index         As Long

        Dim agregarNumero As Boolean

100     iniFilePath = App.Path & "\..\WE2024\BloqEnXYEspeciales.ini"
102     grhNumber = txtGrh3bloq.Text

        ' Verificar si el archivo INI existe
104     If Dir(iniFilePath) <> "" Then
            ' Leer el contenido del archivo INI
106         fileNumber = FreeFile
108         Open iniFilePath For Input As #fileNumber
110         fileContent = Input$(LOF(fileNumber), fileNumber)
112         Close #fileNumber
            ' Verificar si el número ya existe en el archivo
114         Index = InStr(1, fileContent, "Valores=")

116         If Index > 0 Then

                ' Verificar si el número ya existe en la línea "Valores="
118             If InStr(fileContent, grhNumber & ",") > 0 Or InStr(fileContent, grhNumber & vbCrLf) > 0 Then
120                 MsgBox "El número ya existe en el archivo BloqEnXYEspeciales."
                    Exit Sub
                Else
                    ' Pedir confirmación para agregar el número
122                 agregarNumero = MsgBox("El número no existe en el archivo BloqEnXYEspeciales. ¿Deseas agregarlo?", vbYesNo) = vbYes

124                 If agregarNumero Then
                        ' Construir el nuevo contenido con el número agregado
126                     newContent = Left(fileContent, Index + Len("Valores")) & grhNumber & "," & mid(fileContent, Index + Len("Valores="))
                        ' Abrir el archivo INI para escritura y sobrescribir su contenido
128                     fileNumber = FreeFile
130                     Open iniFilePath For Output As #fileNumber
132                     Print #fileNumber, newContent
134                     Close #fileNumber
136                     MsgBox "Se agregó el número al archivo INI."

                    End If

                End If

            Else
138             MsgBox "No se encontró la línea 'Valores=' en el archivo INI."

            End If

        Else
140         MsgBox "El archivo INI no existe."

        End If

142     Unload Me

End Sub

Private Sub cmdAgregarGHR_Click()

        Dim iniFilePath   As String

        Dim grhNumber     As Long

        Dim fileContent   As String

        Dim newContent    As String

        Dim fileNumber    As Integer

        Dim Index         As Long

        Dim agregarNumero As Boolean

100     iniFilePath = App.Path & "\..\WE2024\BloqEnXY.ini"
102     grhNumber = TxtAgregar.Text

        ' Verificar si el archivo INI existe
104     If Dir(iniFilePath) <> "" Then
            ' Leer el contenido del archivo INI
106         fileNumber = FreeFile
108         Open iniFilePath For Input As #fileNumber
110         fileContent = Input$(LOF(fileNumber), fileNumber)
112         Close #fileNumber
            ' Verificar si el número ya existe en el archivo
114         Index = InStr(1, fileContent, "Valores=")

116         If Index > 0 Then

                ' Verificar si el número ya existe en la línea "Valores="
118             If InStr(fileContent, grhNumber & ",") > 0 Or InStr(fileContent, grhNumber & vbCrLf) > 0 Then
120                 MsgBox "El número " & TxtAgregar.Text & " ya existe en el archivo BloqEnXY.ini."
                    Exit Sub
                Else
                    ' Pedir confirmación para agregar el número
122                 agregarNumero = MsgBox("El número " & TxtAgregar.Text & " no existe en el archivo BloqEnXY.ini. ¿Deseas agregarlo?", vbYesNo) = vbYes

124                 If agregarNumero Then
                        ' Construir el nuevo contenido con el número agregado
126                     newContent = Left(fileContent, Index + Len("Valores")) & grhNumber & "," & mid(fileContent, Index + Len("Valores="))
                        ' Abrir el archivo INI para escritura y sobrescribir su contenido
128                     fileNumber = FreeFile
130                     Open iniFilePath For Output As #fileNumber
132                     Print #fileNumber, newContent
134                     Close #fileNumber
136                     MsgBox "Se agregó el número al archivo INI."

                    End If

                End If

            Else
138             MsgBox "No se encontró la línea 'Valores=' en el archivo INI."

            End If

        Else
140         MsgBox "El archivo INI no existe."

        End If

142     Unload Me

End Sub

Private Sub cmdCerrar_Click()
100     Unload Me

End Sub

Private Sub CmdEliminar_Click()

        Dim filePath    As String

        Dim searchValue As String

        Dim fileContent As String

        Dim newValue    As String

        ' Obtener la ruta del archivo
100     filePath = App.Path & "\..\WE2024\BloqEnXYEspeciales.ini"
        ' Obtener el valor a buscar y eliminar
102     searchValue = TxtAgregar.Text
        ' Leer el contenido del archivo
104     Open filePath For Input As #1
106     fileContent = Input$(LOF(1), #1)
108     Close #1
        ' Buscar el valor en el contenido del archivo
110     newValue = Replace(fileContent, searchValue & ",", "")

        ' Verificar si el valor fue encontrado
112     If newValue = fileContent Then
114         MsgBox "El valor " & searchValue & " no se encontró en el archivo en BloqEnXYEspeciales.", vbInformation
        Else

            ' Mostrar confirmación y guardar los cambios
116         If MsgBox("Se encontró el valor " & searchValue & " en BloqEnXYEspeciales. ¿Deseas eliminarlo?", vbQuestion + vbYesNo) = vbYes Then
118             Open filePath For Output As #1
120             Print #1, newValue
122             Close #1

            End If

        End If

124     Unload Me

End Sub

Private Sub cmdEliminarGRH_Click()

        Dim filePath    As String

        Dim searchValue As String

        Dim fileContent As String

        Dim newValue    As String

        ' Obtener la ruta del archivo
100     filePath = App.Path & "\..\WE2024\BloqEnXY.ini"
        ' Obtener el valor a buscar y eliminar
102     searchValue = TxtAgregar.Text
        ' Leer el contenido del archivo
104     Open filePath For Input As #1
106     fileContent = Input$(LOF(1), #1)
108     Close #1
        ' Buscar el valor en el contenido del archivo
110     newValue = Replace(fileContent, searchValue & ",", "")

        ' Verificar si el valor fue encontrado
112     If newValue = fileContent Then
            Call MostrarSpriteBloqueo
        End If
End Sub

Private Sub Form_Load()

        GRHBloq.ScaleMode = vbPixels
        GRHBloq.AutoRedraw = False
        GRHBloq.BackColor = vbWhite
        GRHBloq.ToolTipText = "Click izquierdo: alterna bloqueo. Click derecho: limpia y marca esa celda. Azul: tile del GRH."
        Frame1.Caption = "Autograbar bloqueos (azul = GRH)"
        Call MostrarSpriteBloqueo
100     GRHBloq.ScaleMode = vbPixels
102     GRHBloq.AutoRedraw = False
104     GRHBloq.BackColor = vbWhite
106     GRHBloq.ToolTipText = "Click izquierdo: alterna bloqueo. Click derecho: limpia y marca esa celda. Azul: tile del GRH."
108     Frame1.Caption = "Autograbar bloqueos (azul = GRH)"
110     Call MostrarSpriteBloqueo

End Sub

Private Sub Form_Activate()

        Call DibujarSpriteYPatron
100     Call DibujarSpriteYPatron

End Sub

Private Sub GRHBloq_Paint()

        Call DibujarSpriteYPatron
100     Call DibujarSpriteYPatron

End Sub

Private Sub TxtAgregar_Change()

100     Call MostrarSpriteBloqueo

End Sub

Private Sub txtGrh3bloq_Change()

100     If TxtAgregar.Text <> txtGrh3bloq.Text Then TxtAgregar.Text = txtGrh3bloq.Text

End Sub

Private Sub Command1_Click()

        Dim grhIndex As Long
        Dim blocks   As String

100     grhIndex = ObtenerGrhPreview()
102     If grhIndex <= 0 Then
104         MsgBox "Ingrese un GRH valido para grabar el patron.", vbInformation
            Exit Sub
        End If

106     blocks = SerializarPatronBloqueos()
108     If LenB(blocks) = 0 Then
110         If MsgBox("No hay bloqueos marcados para el GRH " & grhIndex & ". Deseas grabar el patron vacio?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
        End If

112     Call SaveBloqPattern(grhIndex, blocks, 15, "Block15", "Grabado desde AutoReparacion")
114     MsgBox "Patron de bloqueo grabado para el GRH " & grhIndex & ".", vbInformation

End Sub

Private Sub GRHBloq_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

        Dim relX As Long
        Dim relY As Long

100     relX = PixelToBloqOffsetX(CLng(X))
102     relY = PixelToBloqOffsetY(CLng(Y))

104     If relX < BLOQ_EDITOR_MIN_OFFSET Or relX > BLOQ_EDITOR_MAX_OFFSET Then Exit Sub
106     If relY < BLOQ_EDITOR_MIN_OFFSET Or relY > BLOQ_EDITOR_MAX_OFFSET Then Exit Sub

108     If Button = vbLeftButton Then
110         mBloqPattern(relX, relY) = Not mBloqPattern(relX, relY)
        ElseIf Button = vbRightButton Then
112         Call LimpiarPatronBloqueos
114         mBloqPattern(relX, relY) = True
        End If

116     Call DibujarSpriteYPatron

End Sub

Private Sub MostrarSpriteBloqueo()

        Dim grhIndex    As Long
        Dim previewText As String

100     previewText = Trim$(TxtAgregar.Text)

102     If previewText = vbNullString Then
104         Call LimpiarSpriteBloqueo
            Exit Sub
        End If

106     If IsNumeric(previewText) = False Then
108         Call LimpiarSpriteBloqueo
            Exit Sub
        End If

110     grhIndex = Val(previewText)

112     If grhIndex > MaxGrhs Then
114         Call LimpiarSpriteBloqueo
            Exit Sub
        End If

116     If grhIndex < 1 Then
118         Call LimpiarSpriteBloqueo
            Exit Sub
        End If

        mCurrentPreviewGrh = grhIndex
        Frame1.Caption = "Autograbar bloqueos (azul = GRH " & grhIndex & ")"
        mPreviewWidth = GrhData(grhIndex).pixelWidth
        mPreviewHeight = GrhData(grhIndex).pixelHeight

        Call CalcularPreviewDesdeBase

        Debug.Print "GRHBloq preview -> GRH: " & grhIndex & " | size: " & mPreviewWidth & "x" & mPreviewHeight & " | offset: " & mPreviewOffsetX & "," & mPreviewOffsetY

        Call CargarPatronBloqueos(grhIndex)
        Call DibujarSpriteYPatron

        Call CalcularPreviewDesdeBase

        Debug.Print "GRHBloq preview -> GRH: " & grhIndex & " | size: " & mPreviewWidth & "x" & mPreviewHeight & " | offset: " & mPreviewOffsetX & "," & mPreviewOffsetY

        Call CargarPatronBloqueos(grhIndex)
        Call DibujarSpriteYPatron
120     mCurrentPreviewGrh = grhIndex
122     Frame1.Caption = "Autograbar bloqueos (azul = GRH " & grhIndex & ")"
124     mPreviewWidth = GrhData(grhIndex).pixelWidth
126     mPreviewHeight = GrhData(grhIndex).pixelHeight

128     Call CalcularPreviewDesdeBase

130     Debug.Print "GRHBloq preview -> GRH: " & grhIndex & " | size: " & mPreviewWidth & "x" & mPreviewHeight & " | offset: " & mPreviewOffsetX & "," & mPreviewOffsetY

132     Call CargarPatronBloqueos(grhIndex)
134     Call DibujarSpriteYPatron

128     mPreviewOffsetX = (GRHBloq.ScaleWidth - mPreviewWidth) \ 2
130     mPreviewOffsetY = GRHBloq.ScaleHeight - mPreviewHeight

132     If mPreviewOffsetX < 0 Then mPreviewOffsetX = 0
134     If mPreviewOffsetY < 0 Then mPreviewOffsetY = 0

136     Debug.Print "GRHBloq preview -> GRH: " & grhIndex & " | size: " & mPreviewWidth & "x" & mPreviewHeight

138     Call CargarPatronBloqueos(grhIndex)
140     Call DibujarSpriteYPatron

End Sub

Private Sub LimpiarSpriteBloqueo()

        On Error Resume Next
        mCurrentPreviewGrh = 0
        Frame1.Caption = "Autograbar bloqueos (azul = GRH)"
        Call LimpiarPatronBloqueos
        GRHBloq.Cls
100     On Error Resume Next
102     mCurrentPreviewGrh = 0
104     Frame1.Caption = "Autograbar bloqueos (azul = GRH)"
106     Call LimpiarPatronBloqueos
108     GRHBloq.Cls

End Sub

Private Function ObtenerGrhPreview() As Long

        Dim previewText As String

100     previewText = Trim$(TxtAgregar.Text)
102     If LenB(previewText) = 0 Then Exit Function
104     If IsNumeric(previewText) = False Then Exit Function
106     If Val(previewText) < 1 Or Val(previewText) > MaxGrhs Then Exit Function
108     ObtenerGrhPreview = CLng(Val(previewText))

End Function

Private Sub LimpiarPatronBloqueos()

        Dim relX As Long
        Dim relY As Long

100     For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
102         For relY = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
104             mBloqPattern(relX, relY) = False
106         Next relY
108     Next relX

End Sub

Private Sub CargarPatronBloqueos(ByVal grhIndex As Long)

        Dim blocks    As String
        Dim offsets() As String
        Dim parts()   As String
        Dim i         As Long
        Dim relX      As Long
        Dim relY      As Long

100     mLoadingPattern = True
102     Call LimpiarPatronBloqueos
104     blocks = BloqPatternBlocks(grhIndex)

106     If LenB(blocks) > 0 Then
108         offsets = Split(blocks, ";")
110         For i = 0 To UBound(offsets)
112             If LenB(Trim$(offsets(i))) > 0 Then
114                 parts = Split(Trim$(offsets(i)), ",")
116                 If UBound(parts) >= 1 Then
118                     If IsNumeric(Trim$(parts(0))) And IsNumeric(Trim$(parts(1))) Then
120                         relX = CLng(Trim$(parts(0)))
122                         relY = CLng(Trim$(parts(1)))
124                         If relX >= BLOQ_EDITOR_MIN_OFFSET And relX <= BLOQ_EDITOR_MAX_OFFSET And relY >= BLOQ_EDITOR_MIN_OFFSET And relY <= BLOQ_EDITOR_MAX_OFFSET Then
126                             mBloqPattern(relX, relY) = True
                            End If
                        End If
                    End If
                End If
128         Next i
        End If

130     mLoadingPattern = False

End Sub

Private Function SerializarPatronBloqueos() As String

        Dim relX   As Long
        Dim relY   As Long
        Dim blocks As String

100     For relY = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
102         For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
104             If mBloqPattern(relX, relY) Then
106                 If LenB(blocks) > 0 Then blocks = blocks & ";"
108                 blocks = blocks & CStr(relX) & "," & CStr(relY)
                End If
110         Next relX
112     Next relY

114     SerializarPatronBloqueos = blocks

End Function

Private Sub CalcularPreviewDesdeBase()

        mPreviewOffsetX = (BloqAnchorPixelX() + (BLOQ_EDITOR_CELL_SIZE \ 2)) - (mPreviewWidth \ 2)
        mPreviewOffsetY = (BloqAnchorPixelY() + BLOQ_EDITOR_CELL_SIZE) - mPreviewHeight
100     mPreviewOffsetX = (BloqAnchorPixelX() + (BLOQ_EDITOR_CELL_SIZE \ 2)) - (mPreviewWidth \ 2)
102     mPreviewOffsetY = (BloqAnchorPixelY() + BLOQ_EDITOR_CELL_SIZE) - mPreviewHeight

End Sub

Private Sub DibujarSpriteYPatron()

100     GRHBloq.Cls
102     If mCurrentPreviewGrh > 0 Then Call Grh_Render_To_Hdcok(GRHBloq, mCurrentPreviewGrh, mPreviewOffsetX, mPreviewOffsetY, False)
104     Call DibujarGrillaBloqueos

End Sub

Private Sub DibujarGrillaBloqueos()

        Dim relX   As Long
        Dim relY   As Long
        Dim leftPx As Long
        Dim topPx  As Long
        Dim color  As Long

100     For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
102         For relY = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
104             leftPx = BloqOffsetToPixelX(relX)
106             topPx = BloqOffsetToPixelY(relY)

108             If mBloqPattern(relX, relY) Then
110                 GRHBloq.Line (leftPx, topPx)-(leftPx + BLOQ_EDITOR_CELL_SIZE, topPx + BLOQ_EDITOR_CELL_SIZE), vbRed, B
112                 GRHBloq.Line (leftPx + 1, topPx + 1)-(leftPx + BLOQ_EDITOR_CELL_SIZE - 1, topPx + BLOQ_EDITOR_CELL_SIZE - 1), vbRed, B
                ElseIf relX = 0 And relY = 0 Then
114                 GRHBloq.Line (leftPx, topPx)-(leftPx + BLOQ_EDITOR_CELL_SIZE, topPx + BLOQ_EDITOR_CELL_SIZE), vbBlue, B
                Else
116                 color = RGB(180, 180, 180)
118                 GRHBloq.Line (leftPx, topPx)-(leftPx + BLOQ_EDITOR_CELL_SIZE, topPx + BLOQ_EDITOR_CELL_SIZE), color, B
                End If
120         Next relY
122     Next relX

End Sub

Private Function BloqAnchorPixelX() As Long

100     BloqAnchorPixelX = (GRHBloq.ScaleWidth \ 2) - (BLOQ_EDITOR_CELL_SIZE \ 2)

End Function

Private Function BloqAnchorPixelY() As Long

100     BloqAnchorPixelY = GRHBloq.ScaleHeight - BLOQ_EDITOR_CELL_SIZE

End Function

Private Function BloqOffsetToPixelX(ByVal relX As Long) As Long

100     BloqOffsetToPixelX = BloqAnchorPixelX() + (relX * BLOQ_EDITOR_CELL_SIZE)

End Function

Private Function BloqOffsetToPixelY(ByVal relY As Long) As Long

100     BloqOffsetToPixelY = BloqAnchorPixelY() + (relY * BLOQ_EDITOR_CELL_SIZE)

End Function

Private Function PixelToBloqOffsetX(ByVal pixelX As Long) As Long

100     PixelToBloqOffsetX = CLng(Int((pixelX - BloqAnchorPixelX()) / BLOQ_EDITOR_CELL_SIZE))

End Function

Private Function PixelToBloqOffsetY(ByVal pixelY As Long) As Long

100     PixelToBloqOffsetY = CLng(Int((pixelY - BloqAnchorPixelY()) / BLOQ_EDITOR_CELL_SIZE))

End Function

Private Sub TxtNroGRH_Change()

100     If TxtNroGRH.Text <> "" And IsNumeric(TxtNroGRH.Text) = True Then
102         If TxtNroGRH.Text > MaxGrhs Then Exit Sub
104         If TxtNroGRH.Text < 1 Then Exit Sub
106         lblPNG.Caption = GrhData(TxtNroGRH.Text).fileNum

        End If

End Sub
