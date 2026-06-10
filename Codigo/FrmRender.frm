VERSION 5.00
Begin VB.Form FrmRender 
   Appearance      =   0  'Flat
   BackColor       =   &H80000016&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   10245
   ClientLeft      =   10980
   ClientTop       =   4320
   ClientWidth     =   12450
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   683
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   830
   Visible         =   0   'False
   Begin VB.Timer ListadoObjetos 
      Enabled         =   0   'False
      Left            =   9360
      Top             =   120
   End
   Begin VB.CommandButton cmdListadoObj 
      Caption         =   "Listado de Objetos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9360
      TabIndex        =   49
      Top             =   1920
      Width           =   3045
   End
   Begin VB.CommandButton cmdGrhSinUso 
      Caption         =   "GrhSinUso"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9360
      TabIndex        =   48
      Top             =   8520
      Width           =   3045
   End
   Begin VB.OptionButton InfoTrasladoSotano 
      BackColor       =   &H80000016&
      Caption         =   "Informe de traslados de sotanos"
      Height          =   255
      Left            =   9480
      TabIndex        =   47
      Top             =   8160
      Width           =   2775
   End
   Begin VB.OptionButton InfoClaves 
      BackColor       =   &H80000016&
      Caption         =   "Inforrme de Claves de llaves"
      Height          =   255
      Left            =   9480
      TabIndex        =   46
      Top             =   7680
      Width           =   2655
   End
   Begin VB.CheckBox chkDesdeActual 
      BackColor       =   &H80000016&
      Caption         =   "Desde actual"
      Height          =   255
      Left            =   9360
      TabIndex        =   45
      Top             =   5040
      Width           =   2175
   End
   Begin VB.OptionButton OptVerError 
      BackColor       =   &H80000016&
      Caption         =   "Ver error en Info de mapas"
      Height          =   255
      Left            =   9360
      TabIndex        =   43
      Top             =   3240
      Width           =   3015
   End
   Begin VB.OptionButton OptInformarSonidos 
      BackColor       =   &H80000016&
      Caption         =   "Informar Sonidos de los mapas"
      Height          =   255
      Left            =   9360
      MaskColor       =   &H80000004&
      TabIndex        =   42
      Top             =   2880
      Width           =   3015
   End
   Begin VB.CheckBox chkQuitarNPCs 
      BackColor       =   &H80000016&
      Caption         =   "Quitar NPCs , Bloq y Exit del Borde"
      Height          =   255
      Left            =   3240
      TabIndex        =   25
      Top             =   1080
      Visible         =   0   'False
      Width           =   3735
   End
   Begin VB.CommandButton cmdArbolesFix 
      Caption         =   "Informar error del mapa"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9360
      TabIndex        =   22
      Top             =   2400
      Width           =   3045
   End
   Begin VB.Timer SaveallMapaFix 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   2640
      Top             =   0
   End
   Begin VB.OptionButton OptMinimapas100 
      BackColor       =   &H80000016&
      Caption         =   "Minimapas 100*100"
      Height          =   195
      Left            =   9360
      TabIndex        =   21
      Top             =   4680
      Width           =   2055
   End
   Begin VB.OptionButton OptMapasMundo 
      BackColor       =   &H80000016&
      Caption         =   "Generar mapas Grandes"
      Height          =   255
      Left            =   9360
      TabIndex        =   20
      Top             =   3960
      Value           =   -1  'True
      Width           =   2895
   End
   Begin VB.OptionButton OptMinimapasWE 
      BackColor       =   &H80000016&
      Caption         =   "Mapa Mundo WE"
      Height          =   255
      Left            =   9360
      TabIndex        =   19
      Top             =   4320
      Width           =   1575
   End
   Begin VB.CheckBox chkSoloMapa 
      BackColor       =   &H80000016&
      Caption         =   "Solo Mapa actual"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6960
      TabIndex        =   17
      Top             =   0
      Value           =   1  'Checked
      Width           =   2055
   End
   Begin VB.Timer ListadoNPCs 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   3600
      Top             =   0
   End
   Begin VB.CommandButton cmdListadoDe 
      Caption         =   "Listado de NPCs"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9360
      TabIndex        =   16
      Top             =   1440
      Width           =   3045
   End
   Begin VB.CheckBox chkArreglarTodo 
      BackColor       =   &H80000016&
      Caption         =   "Arreglar todo"
      Height          =   255
      Left            =   6960
      TabIndex        =   15
      Top             =   2160
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton cmdVerErrores 
      Caption         =   "Ver Errores"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9360
      TabIndex        =   13
      Top             =   960
      Width           =   3045
   End
   Begin VB.CheckBox chkCasas 
      BackColor       =   &H80000016&
      Caption         =   "Cabaas New"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   1080
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.CheckBox chkFaroles 
      BackColor       =   &H80000016&
      Caption         =   "Faroles y particulas - Hogar a lea de Comercios"
      Height          =   255
      Left            =   3240
      TabIndex        =   11
      Top             =   720
      Visible         =   0   'False
      Width           =   3975
   End
   Begin VB.CheckBox chkCarteles 
      BackColor       =   &H80000016&
      Caption         =   "Carteles, Objetos"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   720
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.CheckBox chkPuertas 
      BackColor       =   &H80000016&
      Caption         =   "Puertas type 4 y 0"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   1800
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.CheckBox chkBloqueosSin 
      BackColor       =   &H80000016&
      Caption         =   "Bloqueos sin acceso"
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   2160
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CheckBox chkNPCsSin 
      BackColor       =   &H80000016&
      Caption         =   "NPCs sin Body o sin GRHs"
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   1440
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.CheckBox chkArboles 
      BackColor       =   &H80000016&
      Caption         =   "Arboles , Plantas y Fogatas"
      Height          =   255
      Left            =   3240
      TabIndex        =   6
      Top             =   2160
      Visible         =   0   'False
      Width           =   3615
   End
   Begin VB.CheckBox chkReparar 
      BackColor       =   &H00E0E0E0&
      Caption         =   "AutoReparar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5280
      TabIndex        =   5
      Top             =   0
      Width           =   1575
   End
   Begin VB.CommandButton cmdBuscarErrores 
      Caption         =   "Buscar Errores"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   9360
      TabIndex        =   4
      Top             =   120
      Width           =   3045
   End
   Begin VB.Timer SaveAllErrores 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   4560
      Top             =   0
   End
   Begin VB.Timer SaveAll 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   4080
      Top             =   0
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Renderizar minimapas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9360
      TabIndex        =   3
      Top             =   5400
      Width           =   3045
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Render sin bordes"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9360
      TabIndex        =   2
      Top             =   5880
      Width           =   3045
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "Mini Mapas General"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9360
      TabIndex        =   1
      Top             =   7200
      Width           =   3045
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1080
      Left            =   9360
      TabIndex        =   0
      Top             =   9120
      Width           =   3045
   End
   Begin VB.CheckBox chkGraficosDe 
      BackColor       =   &H80000016&
      Caption         =   "Graficos de arbol"
      Height          =   195
      Left            =   3240
      TabIndex        =   23
      Top             =   1440
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.CheckBox chkLuzFalor 
      BackColor       =   &H80000016&
      Caption         =   "Luz Farol"
      Height          =   255
      Left            =   3240
      TabIndex        =   24
      Top             =   1800
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.PictureBox picMap 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000016&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   9720
      Left            =   120
      ScaleHeight     =   648
      ScaleMode       =   0  'User
      ScaleWidth      =   498.872
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   480
      Width           =   9120
      Begin VB.CheckBox chkRemplazoCostas 
         BackColor       =   &H80000016&
         Caption         =   "Remplazo de Costas. OJO"" NO TIENE REVERTIR"""
         Height          =   195
         Left            =   120
         TabIndex        =   44
         Top             =   2040
         Visible         =   0   'False
         Width           =   4455
      End
      Begin VB.CheckBox chkRemplazobloqdegrh 
         BackColor       =   &H80000016&
         Caption         =   "Remplazo bloque de 4x4"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4920
         TabIndex        =   41
         Top             =   2640
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox Primergrhnuevo 
         Height          =   285
         Left            =   6960
         TabIndex        =   40
         Text            =   "0"
         Top             =   3600
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox txtPrimergrh 
         Height          =   285
         Left            =   6960
         TabIndex        =   38
         Text            =   "0"
         Top             =   3120
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CheckBox chkCapa4 
         BackColor       =   &H80000016&
         Caption         =   "Capa 4"
         Height          =   255
         Left            =   3120
         TabIndex        =   31
         Top             =   4320
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.CheckBox chkCapa3 
         BackColor       =   &H80000016&
         Caption         =   "Capa 3"
         Height          =   255
         Left            =   3120
         TabIndex        =   30
         Top             =   3960
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.CheckBox chkCapa2 
         BackColor       =   &H80000016&
         Caption         =   "Capa 2"
         Height          =   255
         Left            =   3120
         TabIndex        =   29
         Top             =   3600
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.CheckBox chkCapa1 
         BackColor       =   &H80000016&
         Caption         =   "Capa 1"
         Height          =   195
         Left            =   3120
         TabIndex        =   28
         Top             =   3240
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.TextBox txtBuscoGrafico 
         Height          =   285
         Left            =   1560
         TabIndex        =   27
         Text            =   "1"
         Top             =   3720
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CheckBox chkBuscarGrafico 
         BackColor       =   &H80000016&
         Caption         =   "Buscar Grafico"
         Height          =   195
         Left            =   120
         TabIndex        =   26
         Top             =   3720
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Frame fraTrabajosSotanos 
         BackColor       =   &H80000016&
         Caption         =   "Trabajos en sotanos"
         Height          =   2295
         Left            =   120
         TabIndex        =   52
         Top             =   4680
         Visible         =   0   'False
         Width           =   4335
         Begin VB.CheckBox chkCambiosSotanosNPC 
            BackColor       =   &H80000016&
            Caption         =   "Remplazar NPC"
            Height          =   255
            Left            =   120
            TabIndex        =   50
            Top             =   360
            Width           =   2055
         End
         Begin VB.CheckBox chkMoverNPCSotanos 
            BackColor       =   &H80000016&
            Caption         =   "Mover NPC (XY)"
            Height          =   255
            Left            =   120
            TabIndex        =   51
            Top             =   720
            Width           =   1935
         End
      End
      Begin VB.Label lblRemplazarPor 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Remplazar por "
         Height          =   195
         Left            =   5640
         TabIndex        =   39
         Top             =   3600
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.Label lblPrimerGRH 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Primer GRH a remplazar"
         Height          =   195
         Left            =   4920
         TabIndex        =   37
         Top             =   3120
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label lblEn 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "En"
         Height          =   195
         Index           =   3
         Left            =   2760
         TabIndex        =   36
         Top             =   4320
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lblEn 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "En"
         Height          =   195
         Index           =   2
         Left            =   2760
         TabIndex        =   35
         Top             =   3960
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lblEn 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "En"
         Height          =   195
         Index           =   1
         Left            =   2760
         TabIndex        =   34
         Top             =   3600
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lblEn 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "En"
         Height          =   195
         Index           =   0
         Left            =   2760
         TabIndex        =   33
         Top             =   3240
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lblHerramienta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Herramientas de busqueda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         TabIndex        =   32
         Top             =   2640
         Visible         =   0   'False
         Width           =   3270
      End
   End
   Begin VB.Label lblIndexador 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Indexado de mapas y Fix para Errores."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   240
      TabIndex        =   14
      Top             =   120
      Width           =   4380
   End
   Begin VB.Image Smallpic 
      Height          =   5535
      Left            =   0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6135
   End
End
Attribute VB_Name = "FrmRender"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'*************************************************************
' Capturar la imagen de controles
'  1 - Colocar un picturebox llamado picture1, un Command1 y un Command2 _
   2 - Agragar algunos controles _
   3 - Indicar en la Sub " Capturar_Imagen " .. el control a capturar

'*************************************************************
' Declaraciones del Api
'*************************************************************
' Funcion BitBlt para copiar la imagen del control en un picturebox
Private Declare Function BitBlt _
                Lib "gdi32" (ByVal hDestDC As Long, _
                             ByVal X As Long, _
                             ByVal Y As Long, _
                             ByVal nWidth As Long, _
                             ByVal nHeight As Long, _
                             ByVal hSrcDC As Long, _
                             ByVal xSrc As Long, _
                             ByVal ySrc As Long, _
                             ByVal dwRop As Long) As Long

Private gSotanoNPCOriginal As Integer
Private gSotanoNPCNuevo As Integer
Private gSotanoNPCConfigValida As Boolean
Private Const SOTANO_MAPA_MIN As Long = 600
Private Const SOTANO_MAPA_MAX As Long = 749
Private gSotanoMoverXOrigen As Integer
Private gSotanoMoverYOrigen As Integer
Private gSotanoMoverXDestino As Integer
Private gSotanoMoverYDestino As Integer
Private gSotanoMoverConfigValida As Boolean
' Recupera la imagen del Area del control
Private Declare Function GetWindowDC Lib "user32" (ByVal hWnd As Long) As Long

Dim handle As Integer

Dim mArchivoErroresAbierto As Boolean

Dim iz     As Integer

Dim de     As Integer

Dim ar     As Integer

Dim ab     As Integer

Dim Norte  As Integer

Dim Sur    As Integer

Dim Este   As Integer

Dim Oeste  As Integer

Dim MapSup

Private Sub CerrarArchivoErrores()

        On Error Resume Next

        If mArchivoErroresAbierto Then Close #handle
        mArchivoErroresAbierto = False
        handle = 0
100     If mArchivoErroresAbierto Then Close #handle
102     mArchivoErroresAbierto = False
104     handle = 0

        On Error GoTo 0

End Sub

Private Sub AbrirArchivoErrores(ByVal limpiarArchivo As Boolean)

        Dim rutaErrores As String

        Call CerrarArchivoErrores

        rutaErrores = App.Path & "\errores.txt"

        If limpiarArchivo Then
            If Dir(rutaErrores, vbArchive) <> "" Then Kill rutaErrores
        End If

        handle = FreeFile
        Open rutaErrores For Append As #handle
        mArchivoErroresAbierto = True
100     Call CerrarArchivoErrores

102     rutaErrores = App.Path & "\errores.txt"

104     If limpiarArchivo Then
106         If Dir(rutaErrores, vbArchive) <> "" Then Kill rutaErrores
        End If

108     handle = FreeFile
110     Open rutaErrores For Append As #handle
112     mArchivoErroresAbierto = True

End Sub

Private Function ReadNumbersFromIni(ByVal iniFilePath As String) As Long()

        Dim sectionName     As String

        Dim keyName         As String

        Dim defaultValue    As String

        Dim returnedString  As String

        Dim numberStrings() As String

        Dim numbers()       As Long

        Dim i               As Long

100     sectionName = "Numeros"
102     keyName = "Valores"
104     defaultValue = ""
106     returnedString = Space$(4096) ' Tamanioximo esperado del valor
108     GetPrivateProfileString sectionName, keyName, defaultValue, returnedString, Len(returnedString), iniFilePath
110     returnedString = Left$(returnedString, InStr(returnedString, vbNullChar) - 1) ' Eliminar caracteres nulos
112     numberStrings = Split(returnedString, ",")
114     ReDim numbers(0 To UBound(numberStrings))

116     For i = 0 To UBound(numberStrings)

118         If IsNumeric(Trim(numberStrings(i))) Then
120             numbers(i) = CLng(Trim(numberStrings(i)))
            Else

                '122             Debug.Print "Valor problematico en el indice " & i & ": " & numberStrings(i)
            End If

122     Next i

124     ReadNumbersFromIni = numbers

End Function

Private Function ReadIniFile(ByVal Section As String, ByVal key As String, ByVal defaultValue As String, ByVal filename As String) As String

        Dim ReturnValue As String * 255

        Dim length      As Long

100     length = GetPrivateProfileString(Section, key, defaultValue, ReturnValue, 255, filename)

102     If length > 0 Then
104         ReadIniFile = Left(ReturnValue, length)
        Else
106         ReadIniFile = ""

        End If

End Function

Public Function IndexOf(arr As Variant, value As Variant) As Long

        Dim i As Long

100     For i = LBound(arr) To UBound(arr)

102         If arr(i) = value Then
104             IndexOf = i
                Exit Function

            End If

106     Next i

108     IndexOf = -1 ' Valor no encontrado

End Function

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    On Error GoTo Form_KeyDown_Err

    If KeyCode = vbKeyB And (Shift And vbCtrlMask) <> 0 And (Shift And vbShiftMask) = 0 And (Shift And vbAltMask) = 0 Then
        KeyCode = 0
        Call RepararBloqueosConAtajo
    End If

    Exit Sub
Form_KeyDown_Err:
    Call RegistrarError(Err.Number, Err.Description, "FrmRender.Form_KeyDown", Erl)

End Sub

Public Sub RepararBloqueosConAtajo()

    On Error GoTo RepararBloqueosConAtajo_Err

    If chkReparar.value = 0 Then chkReparar.value = 1

    Call ResetCheckboxes(chkBloqueosSin, chkRemplazoCostas, chkArboles, chkNPCsSin, chkPuertas, chkCarteles, chkFaroles, chkCasas, chkGraficosDe, chkQuitarNPCs, chkArreglarTodo, chkLuzFalor)

    chkSoloMapa.value = 1
    chkCarteles.value = 1
    chkCasas.value = 1
    chkPuertas.value = 1
    chkBloqueosSin.value = 1
    chkArboles.value = 1
    chkLuzFalor.value = 1
    chkFaroles.value = 1
    cmdBuscarErrores.Caption = "Reparar Errores"

    If Not FrmRender.visible Then FrmRender.Show
    Call cmdBuscarErrores_Click

    Exit Sub
RepararBloqueosConAtajo_Err:
    Call RegistrarError(Err.Number, Err.Description, "FrmRender.RepararBloqueosConAtajo", Erl)

End Sub

Private Sub chkArreglarTodo_Click()

        Dim activar As Boolean

100     activar = (chkArreglarTodo.value = 1)
102     chkGraficosDe.value = IIf(activar, 1, 0)
104     chkBloqueosSin.value = IIf(activar, 1, 0)
106     chkArboles.value = IIf(activar, 1, 0)
108     chkNPCsSin.value = IIf(activar, 1, 0)
110     chkPuertas.value = IIf(activar, 1, 0)
112     chkCarteles.value = IIf(activar, 1, 0)
114     chkFaroles.value = IIf(activar, 1, 0)
116     chkCasas.value = IIf(activar, 1, 0)
118     chkLuzFalor.value = IIf(activar, 1, 0)
120     chkQuitarNPCs.value = IIf(activar, 1, 0)
'        chkCambiosSotanosNPC.value = IIf(activar, 1, 0)
'        chkMoverNPCSotanos.value = IIf(activar, 1, 0)

        ' chkRemplazoCostas.Value se deja sin modificar (manual)
122     If activar Then
124         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
126         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkArboles_Click()

100     If chkLuzFalor.value = 1 Or chkBloqueosSin.value = 1 Or chkArboles.value = 1 Or chkNPCsSin.value = 1 Or chkPuertas.value = 1 Or chkCarteles.value = 1 Or chkFaroles.value = 1 _
                Or chkCasas.value = 1 Or chkSoloMapa.value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkBloqueosSin_Click()

100     If chkLuzFalor.value = 1 Or chkBloqueosSin.value = 1 Or chkArboles.value = 1 Or chkNPCsSin.value = 1 Or chkPuertas.value = 1 Or chkCarteles.value = 1 Or chkFaroles.value = 1 _
                Or chkCasas.value = 1 Or chkSoloMapa.value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkCarteles_Click()

100     If chkLuzFalor.value = 1 Or chkBloqueosSin.value = 1 Or chkArboles.value = 1 Or chkNPCsSin.value = 1 Or chkPuertas.value = 1 Or chkCarteles.value = 1 Or chkFaroles.value = 1 _
                Or chkCasas.value = 1 Or chkSoloMapa.value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkCasas_Click()

100     If chkLuzFalor.value = 1 Or chkBloqueosSin.value = 1 Or chkArboles.value = 1 Or chkNPCsSin.value = 1 Or chkPuertas.value = 1 Or chkCarteles.value = 1 Or chkFaroles.value = 1 _
                Or chkCasas.value = 1 Or chkSoloMapa.value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkFaroles_Click()

100     If chkBloqueosSin.value = 1 Or chkArboles.value = 1 Or chkNPCsSin.value = 1 Or chkPuertas.value = 1 Or chkCarteles.value = 1 Or chkFaroles.value = 1 Or chkCasas.value = 1 Or _
                chkSoloMapa.value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkLuzFalor_Click()

100     If chkLuzFalor.value = 1 Or chkBloqueosSin.value = 1 Or chkArboles.value = 1 Or chkNPCsSin.value = 1 Or chkPuertas.value = 1 Or chkCarteles.value = 1 Or chkFaroles.value = 1 _
                Or chkCasas.value = 1 Or chkSoloMapa.value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkNPCsSin_Click()

100     If chkLuzFalor.value = 1 Or chkBloqueosSin.value = 1 Or chkArboles.value = 1 Or chkNPCsSin.value = 1 Or chkPuertas.value = 1 Or chkCarteles.value = 1 Or chkFaroles.value = 1 _
                Or chkCasas.value = 1 Or chkSoloMapa.value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkPuertas_Click()

100     If chkLuzFalor.value = 1 Or chkBloqueosSin.value = 1 Or chkArboles.value = 1 Or chkNPCsSin.value = 1 Or chkPuertas.value = 1 Or chkCarteles.value = 1 Or chkFaroles.value = 1 _
                Or chkCasas.value = 1 Or chkSoloMapa.value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkReparar_Click()
100     FrmRender.top = 4005

102     Select Case chkReparar.value

            Case 0
                ' Mostrar herramientas normales
104             SetControlVisibility True, cmdAceptar, Command2, Command3, OptMinimapasWE, OptMapasMundo, OptMinimapas100
                ' Ocultar herramientas de reparacin
106             SetControlVisibility False, lblHerramienta, chkBuscarGrafico, txtBuscoGrafico, lblEn(0), lblEn(1), lblEn(2), lblEn(3)
107             SetControlVisibility False, chkCapa1, chkCapa2, chkCapa3, chkCapa4, chkRemplazobloqdegrh, lblPrimerGRH, lblRemplazarPor, Primergrhnuevo, txtPrimergrh
108             SetControlVisibility False, chkBloqueosSin, chkArboles, chkQuitarNPCs, chkRemplazoCostas, chkLuzFalor, _
                        chkNPCsSin, chkPuertas, chkCarteles, chkFaroles, chkCasas, chkGraficosDe, chkArreglarTodo, _
                        fraTrabajosSotanos, chkCambiosSotanosNPC, chkMoverNPCSotanos
                ' Resetear checkboxes
109             ResetCheckboxes chkBloqueosSin, chkRemplazoCostas, chkArboles, chkNPCsSin, chkPuertas, chkCarteles, chkFaroles, chkCasas, chkGraficosDe, chkQuitarNPCs, chkArreglarTodo, chkLuzFalor, chkCambiosSotanosNPC, chkMoverNPCSotanos
                ' Botones
110             cmdBuscarErrores.Caption = "Buscar Errores"
111             cmdArbolesFix.Caption = "Informar error del mapa"

114         Case 1
                ' Ocultar herramientas normales
116             SetControlVisibility False, cmdAceptar, Command2, Command3, OptMinimapasWE, OptMapasMundo, OptMinimapas100
                ' Mostrar herramientas de reparacin
118             SetControlVisibility True, lblHerramienta, chkBuscarGrafico, txtBuscoGrafico, lblEn(0), lblEn(1), lblEn(2), lblEn(3)
119             SetControlVisibility True, chkCapa1, chkCapa2, chkCapa3, chkCapa4, chkRemplazobloqdegrh, lblPrimerGRH, lblRemplazarPor, Primergrhnuevo, txtPrimergrh
120             SetControlVisibility True, chkBloqueosSin, chkArboles, chkQuitarNPCs, chkRemplazoCostas, chkLuzFalor, _
                        chkNPCsSin, chkPuertas, chkCarteles, chkFaroles, chkCasas, chkGraficosDe, chkArreglarTodo, _
                        fraTrabajosSotanos, chkCambiosSotanosNPC, chkMoverNPCSotanos
                ' Botones
121             cmdBuscarErrores.Caption = "Reparar Errores"
122             cmdArbolesFix.Caption = "Informar error del mapa"

        End Select

End Sub

Private Sub SetControlVisibility(visible As Boolean, ParamArray controls())

        Dim ctrl

100     For Each ctrl In controls

102         ctrl.visible = visible
        Next

End Sub

Private Sub ResetCheckboxes(ParamArray checkboxes())

        Dim chk

100     For Each chk In checkboxes

102         chk.value = 0
        Next

End Sub

Private Sub chkSoloMapa_Click()

    '    If chkSoloMapa.Value = 1 And chkReparar.Value = 1 Then
    '        chkGraficosDe.Visible = True
    '        chkArboles.Visible = True
    '        chkLuzFalor.Visible = True
    '      Else
    '        chkGraficosDe.Visible = False
    '        chkArboles.Visible = False
    '        chkLuzFalor.Visible = False
    '    End If
End Sub

Private Sub cmdAceptar_Click()

        On Error GoTo cmdAceptar_Click_Err

100     Call ConvertirTodosLosMapas
        Exit Sub
cmdAceptar_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmRender.cmdAceptar_Click", Erl)

104     Resume Next

End Sub

'*************************************************************
' Sub que copia la imagen del control en un picturebox
'*************************************************************
Public Sub Capturar_Imagen(Control As Control, Destino As Object)

        Dim hdc             As Long

        Dim Escala_Anterior As Integer

        Dim Ancho           As Long

        Dim Alto            As Long

        ' Para que se mantenga la imagen por si se repinta la ventana
100     Destino.AutoRedraw = True

        On Error Resume Next

        ' Si da error es por que el control esta¡ dentro de un Frame _
          ya que  los Frame no tiene  dicha propiedad
102     Escala_Anterior = Control.Container.ScaleMode

104     If Err.Number = 438 Then
            ' Si el control esta¡ en un Frame, convierte la escala
106         Ancho = ScaleX(Control.Width, vbTwips, vbPixels)
108         Alto = ScaleY(Control.Height, vbTwips, vbPixels)
        Else
            ' Si no cambia la escala del  contenedor a pixeles
110         Control.Container.ScaleMode = vbPixels
112         Ancho = Control.Width
114         Alto = Control.Height

        End If

        ' limpia el error
        On Error GoTo 0

        ' Captura el Area de pantalla correspondiente al control
116     hdc = GetWindowDC(Control.hWnd)

        If Control.name = "picMap" Then
120         Call BitBlt(Destino.hdc, 0, 0, Ancho, Alto, hdc, 0, 0, vbSrcCopy)
        Else
122         Call BitBlt(Destino.hdc, 0, 0, 3000, 3000, hdc, 0, 0, vbSrcCopy)
        End If

        ' Convierte la imagen anterior en un Mapa de bits
124     Destino.Picture = Destino.image
        ' Borra la imagen ya que ahora usa el Picture
126     Call Destino.Cls

        On Error Resume Next

128     If Err.Number = 0 Then
            ' Si el control no esta¡ en un  Frame, restaura la escala del contenedor
130         Control.Container.ScaleMode = Escala_Anterior
        End If

End Sub

Private Function ConfigurarReemplazoNPCSotanos() As Boolean

    ConfigurarReemplazoNPCSotanos = True
    gSotanoNPCConfigValida = True

    If chkCambiosSotanosNPC.value <> 1 Then Exit Function

    Dim npcOriginalTexto As String
    Dim npcNuevoTexto As String

    npcOriginalTexto = InputBox$("Que NPC queres remplazar en sotanos (mapas 600 al 749)?", "Cambios en Sotanos", CStr(gSotanoNPCOriginal))
    If LenB(Trim$(npcOriginalTexto)) = 0 Or Not IsNumeric(npcOriginalTexto) Then
        MsgBox "Debes ingresar un numero de NPC valido para reemplazar.", vbExclamation, "Cambios en Sotanos"
        ConfigurarReemplazoNPCSotanos = False
        Exit Function
    End If

    npcNuevoTexto = InputBox$("Por cual NPC lo queres remplazar?", "Cambios en Sotanos", CStr(gSotanoNPCNuevo))
    If LenB(Trim$(npcNuevoTexto)) = 0 Or Not IsNumeric(npcNuevoTexto) Then
        MsgBox "Debes ingresar un numero de NPC nuevo valido.", vbExclamation, "Cambios en Sotanos"
        ConfigurarReemplazoNPCSotanos = False
        Exit Function
    End If

    gSotanoNPCOriginal = CInt(Val(npcOriginalTexto))
    gSotanoNPCNuevo = CInt(Val(npcNuevoTexto))
    gSotanoNPCConfigValida = (gSotanoNPCOriginal > 0 And gSotanoNPCNuevo > 0)

    If Not gSotanoNPCConfigValida Then
        MsgBox "Los NPC deben ser mayores a 0.", vbExclamation, "Cambios en Sotanos"
        ConfigurarReemplazoNPCSotanos = False
    End If

End Function

Private Function ConfigurarMoverNPCSotanos() As Boolean

    ConfigurarMoverNPCSotanos = True
    gSotanoMoverConfigValida = True

    If chkMoverNPCSotanos.value <> 1 Then Exit Function

    ' Si hay un NPC seleccionado en el render, usar esas coordenadas como origen.
    If MostrarNpcDescX >= 1 And MostrarNpcDescX <= 100 And MostrarNpcDescY >= 1 And MostrarNpcDescY <= 100 Then
        If MapData(MostrarNpcDescX, MostrarNpcDescY).npcIndex > 0 Then
            gSotanoMoverXOrigen = MostrarNpcDescX
            gSotanoMoverYOrigen = MostrarNpcDescY
        End If
    End If

    ' Fallback: usar la celda bajo cursor/click (SobreX/SobreY) si contiene NPC.
    If (gSotanoMoverXOrigen < 1 Or gSotanoMoverYOrigen < 1) And SobreX >= 1 And SobreX <= 100 And SobreY >= 1 And SobreY <= 100 Then
        If MapData(SobreX, SobreY).npcIndex > 0 Then
            gSotanoMoverXOrigen = SobreX
            gSotanoMoverYOrigen = SobreY
        End If
    End If

    Dim txtXO As String, txtYO As String, txtXD As String, txtYD As String

    If gSotanoMoverXOrigen < 1 Or gSotanoMoverXOrigen > 100 Or gSotanoMoverYOrigen < 1 Or gSotanoMoverYOrigen > 100 Then
        txtXO = InputBox$("No hay NPC seleccionado. Ingresa X origen (1..100):", "Mover NPC en Sotanos", CStr(gSotanoMoverXOrigen))
        txtYO = InputBox$("No hay NPC seleccionado. Ingresa Y origen (1..100):", "Mover NPC en Sotanos", CStr(gSotanoMoverYOrigen))

        If Not (IsNumeric(txtXO) And IsNumeric(txtYO)) Then
            MsgBox "Debes ingresar coordenadas de origen numericas validas.", vbExclamation, "Mover NPC en Sotanos"
            ConfigurarMoverNPCSotanos = False
            Exit Function
        End If

        gSotanoMoverXOrigen = CInt(Val(txtXO))
        gSotanoMoverYOrigen = CInt(Val(txtYO))
    End If

    If gSotanoMoverXOrigen < 1 Or gSotanoMoverXOrigen > 100 Or gSotanoMoverYOrigen < 1 Or gSotanoMoverYOrigen > 100 Then
        MsgBox "Las coordenadas de origen deben estar entre 1 y 100.", vbExclamation, "Mover NPC en Sotanos"
        ConfigurarMoverNPCSotanos = False
        Exit Function
    End If

    Dim npcOrigenIndex As Integer
    Dim nombreNPC As String

    npcOrigenIndex = MapData(gSotanoMoverXOrigen, gSotanoMoverYOrigen).npcIndex

    If npcOrigenIndex > 0 And npcOrigenIndex <= NumNPCs Then
        nombreNPC = Trim$(NpcData(npcOrigenIndex).name)
    End If
    If LenB(nombreNPC) = 0 Then nombreNPC = "NPC en X=" & gSotanoMoverXOrigen & " Y=" & gSotanoMoverYOrigen

    MsgBox "Origen guardado: X=" & gSotanoMoverXOrigen & " Y=" & gSotanoMoverYOrigen & vbCrLf & _
           "Referencia actual: " & nombreNPC & IIf(npcOrigenIndex > 0, " (#" & npcOrigenIndex & ")", " (sin NPC en este mapa)"), vbInformation, "Mover NPC en Sotanos"

    txtXD = InputBox$("Mover desde " & gSotanoMoverXOrigen & "," & gSotanoMoverYOrigen & " - X destino (1..100):", "Mover NPC en Sotanos", CStr(gSotanoMoverXDestino))
    txtYD = InputBox$("Mover desde " & gSotanoMoverXOrigen & "," & gSotanoMoverYOrigen & " - Y destino (1..100):", "Mover NPC en Sotanos", CStr(gSotanoMoverYDestino))

    If Not (IsNumeric(txtXD) And IsNumeric(txtYD)) Then
        MsgBox "Debes ingresar coordenadas de destino numericas validas.", vbExclamation, "Mover NPC en Sotanos"
        ConfigurarMoverNPCSotanos = False
        Exit Function
    End If

    gSotanoMoverXDestino = CInt(Val(txtXD))
    gSotanoMoverYDestino = CInt(Val(txtYD))

    gSotanoMoverConfigValida = (gSotanoMoverXOrigen >= 1 And gSotanoMoverXOrigen <= 100 And gSotanoMoverYOrigen >= 1 And gSotanoMoverYOrigen <= 100 And gSotanoMoverXDestino >= 1 And gSotanoMoverXDestino <= 100 And gSotanoMoverYDestino >= 1 And gSotanoMoverYDestino <= 100)

    If Not gSotanoMoverConfigValida Then
        MsgBox "Las coordenadas deben estar entre 1 y 100.", vbExclamation, "Mover NPC en Sotanos"
        ConfigurarMoverNPCSotanos = False
    End If

End Function

Private Sub cmdArbolesFix_Click()

        On Error GoTo cmdArbolesFix_Click_Err

        ' Comprobar si el mapa ha sido modificado
100     If MapInfo.Changed = 1 Then
102         If MsgBox("Este mapa fue modificado. ¿Guardo los cambios?", vbYesNo, "Reparar") = vbYes Then
                ' Guardar los cambios
104             Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
            Else
                ' Salir si no se desea guardar
                Exit Sub

            End If

        End If

        If Not ConfigurarReemplazoNPCSotanos() Then Exit Sub
        If Not ConfigurarMoverNPCSotanos() Then Exit Sub

        ' Definir el nombre del archivo del mapa
        Dim filename As String

106     If chkSoloMapa.value = 0 Then
108         If chkCambiosSotanosNPC.value = 1 Or chkMoverNPCSotanos.value = 1 Then
110             filename = PATH_Save & NameMap_Save & CStr(SOTANO_MAPA_MIN) & ".csm"
            Else
112             filename = PATH_Save & NameMap_Save & "1.csm"
            End If
        Else
114         filename = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

        End If

        ' Comprobar si el archivo existe
        If Not FileExist(filename, vbArchive) Then
            ' Si el archivo no existe, mostrar un mensaje y salir
            Unload Me
116         MsgBox "Primero abre algun mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If

        ' Mover FrmRender
118     FrmRender.top = 2900
        ' Abrir el mapa
120     Call AbrirMapa(filename)
        ' Reiniciar el proceso y preparar el archivo de errores
        SaveAllErrores.Enabled = False
        SaveallMapaFix.Enabled = False
        Call AbrirArchivoErrores(True)
        SaveallMapaFix.Enabled = True
        Exit Sub
ErrorHandler:
        ' Capturar cualquier error y mostrar un mensaje
        MsgBox "Se produjo un error: " & Err.Description, vbCritical, "Error"

        ' Asegurarse de cerrar el archivo si se ha abierto
        Call CerrarArchivoErrores
122     SaveAllErrores.Enabled = False
124     SaveallMapaFix.Enabled = False
126     Call AbrirArchivoErrores(True)
128     SaveallMapaFix.Enabled = True
        Exit Sub
cmdArbolesFix_Click_Err:
        ' Capturar cualquier error y mostrar un mensaje
        MsgBox "Se produjo un error: " & Err.Description, vbCritical, "Error"

        ' Asegurarse de cerrar el archivo si se ha abierto
        Call CerrarArchivoErrores
130     MsgBox "Se produjo un error: " & Err.Description, vbCritical, "Error"

        ' Asegurarse de cerrar el archivo si se ha abierto
132     Call CerrarArchivoErrores

End Sub

Private Sub cmdBuscarErrores_Click()

        On Error GoTo cmdBuscarErrores_Click_Err

        ' Comprobar si el mapa ha sido modificado
100     If MapInfo.Changed = 1 Then
102         If MsgBox("Este mapa fue modificado. ¿Guardo los cambios?", vbYesNo, "Reparar") = vbYes Then
                ' Guardar los cambios
104             Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
            Else
                ' Salir si no se desea guardar
                Exit Sub

            End If

        End If

        If Not ConfigurarReemplazoNPCSotanos() Then Exit Sub
        If Not ConfigurarMoverNPCSotanos() Then Exit Sub

        ' Definir el nombre del archivo del mapa
        Dim filename As String

106     If chkSoloMapa.value = 0 Then
108         If chkCambiosSotanosNPC.value = 1 Or chkMoverNPCSotanos.value = 1 Then
110             filename = PATH_Save & NameMap_Save & CStr(SOTANO_MAPA_MIN) & ".csm"
            Else
112             filename = PATH_Save & NameMap_Save & "1.csm"
            End If
        Else
114         filename = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

        End If

        ' Comprobar si el archivo existe
        If Not FileExist(filename, vbArchive) Then
            ' Si el archivo no existe, mostrar un mensaje y salir
            Unload Me
116         MsgBox "Primero abre algun mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If

        ' Mover FrmRender
118     FrmRender.top = 4005
        ' Abrir el mapa
120     Call AbrirMapa(filename)
        ' Reiniciar el proceso y preparar el archivo de errores
        SaveAllErrores.Enabled = False
        SaveallMapaFix.Enabled = False
        Call AbrirArchivoErrores(True)
        SaveAllErrores.Enabled = True
122     SaveAllErrores.Enabled = False
124     SaveallMapaFix.Enabled = False
126     Call AbrirArchivoErrores(True)
128     SaveAllErrores.Enabled = True
        ' Salir sin errores
        Exit Sub
cmdBuscarErrores_Click_Err:
        ' Capturar cualquier error y mostrar un mensaje
        MsgBox "Se produjo un error: " & Err.Description, vbCritical, "Error"

        ' Asegurarse de cerrar el archivo si se ha abierto
        Call CerrarArchivoErrores
130     MsgBox "Se produjo un error: " & Err.Description, vbCritical, "Error"

        ' Asegurarse de cerrar el archivo si se ha abierto
132     Call CerrarArchivoErrores

End Sub

Private Sub ProcesarMapa(mapaNombre As String)

        ' Construir la ruta completa del archivo del mapa
        Dim rutaMapa As String

100     rutaMapa = App.Path & "\..\Recursos\Mapas\mapa" & mapaNombre & ".csm"
        ' Llamar a la funcion MapaV2_Cargar para cargar los datos del mapa
102     MapaV2_Cargar rutaMapa

        ' Crear una lista para almacenar los grhIndex en uso
        Static grhEnUso  As String

        Dim grhIndices   As New Collection

        Dim grhIndexdata As Long

        Dim X            As Integer

        Dim Y            As Integer

        Dim i            As Integer

        ' Iterar sobre la matriz MapData para encontrar los graficos en uso
104     For Y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize
108             For i = 1 To 4
110                 grhIndexdata = MapData(X, Y).Graphic(i).grhindex

112                 If grhIndexdata > 0 Then

                        ' Agregar el grhIndex a la coleccion si no esta¡ presente
                        On Error Resume Next

114                     grhIndices.Add grhIndexdata, CStr(grhIndexdata)

                        On Error GoTo 0

                    End If

116             Next i
118         Next X
120     Next Y

        ' Ordenar los grhIndices numericamente
        Dim sortedGrhIndices() As Long

122     ReDim sortedGrhIndices(grhIndices.Count - 1)

        Dim index As Integer

124     For index = 1 To grhIndices.Count
126         sortedGrhIndices(index - 1) = grhIndices(index)
128     Next index

130     Call QuickSort(sortedGrhIndices, LBound(sortedGrhIndices), UBound(sortedGrhIndices))
        ' Convertir la coleccion ordenada a una cadena
132     grhEnUso = ""

134     For index = LBound(sortedGrhIndices) To UBound(sortedGrhIndices)
136         grhEnUso = grhEnUso & "Grh" & sortedGrhIndices(index) & "=" & vbCrLf
138     Next index

        ' Mostrar la lista de grhIndex en uso en un cuadro de mensaje
140     If grhEnUso <> "" Then
            'MsgBox "Indices Grh en uso en el mapa:" & vbCrLf & grhEnUso
        Else
142         MsgBox "No se encontraron graficos en uso en el mapa."

        End If

        ' Guardar los grhIndex en uso en un archivo temporal
        Dim rutaTempGrhEnUso As String

144     rutaTempGrhEnUso = App.Path & "\..\Recursos\init\temp_grh_en_uso.txt"
146     Open rutaTempGrhEnUso For Output As #1
148     Print #1, grhEnUso
150     Close #1

        'MsgBox "Se ha creado el archivo temporal temp_grh_en_uso.txt con los indices Grh en uso."
        ' Preguntar al usuario si desea eliminar los graficos no utilizados
        Dim eliminarGrafico As VbMsgBoxResult

152     eliminarGrafico = MsgBox("¿Desea eliminar los graficos no utilizados de graficos.txt?", vbYesNo + vbQuestion, "Eliminar graficos no utilizados")

154     If eliminarGrafico = vbYes Then

            ' Leer el contenido del archivo temporal
            Dim contenidoTemp As String

156         Open rutaTempGrhEnUso For Input As #1
158         contenidoTemp = Input(LOF(1), #1)
160         Close #1

            ' Filtrar el contenido de graficos.txt para eliminar los graficos que no estan en uso en este mapa
            Dim rutaGraficos As String

162         rutaGraficos = App.Path & "\..\Recursos\init\graficos.txt"

            Dim contenido As String

            On Error Resume Next

164         Open rutaGraficos For Input As #1

166         If Err <> 0 Then
168             MsgBox "Error al abrir el archivo graficos.txt"
                Exit Sub

            End If

170         contenido = Input(LOF(1), #1)
172         Close #1

            ' Verificar si se ha producido un error al leer el archivo graficos.txt
174         If Err <> 0 Then
176             MsgBox "Error al leer el archivo graficos.txt"
                Exit Sub

            End If

            ' Filtrar el contenido de graficos.txt para eliminar los graficos que no estan en uso en este mapa
            Dim lineas()   As String

            Dim encontrado As Boolean

            Dim lineaTemp  As Variant ' Cambiada a Variant

            Dim clave      As Variant ' Nueva variable

178         If Len(contenido) > 0 Then
180             lineas = Split(contenido, vbCrLf)

                Dim nuevoContenido As String

182             For Each lineaTemp In lineas ' Cambiada a Variant

184                 encontrado = False

186                 If Trim(lineaTemp) <> "" Then

                        Dim prefijoLinea As String

188                     prefijoLinea = Left(lineaTemp, InStr(lineaTemp, "=") - 1)

190                     For Each clave In Split(contenidoTemp, vbCrLf)

                            Dim prefijoClave As String

192                         prefijoClave = Left(clave, InStr(clave, "=") - 1)

194                         If Trim(prefijoLinea) = Trim(prefijoClave) Then
196                             encontrado = True
                                Exit For

                            End If

198                     Next clave

200                     If encontrado Then
202                         nuevoContenido = nuevoContenido & lineaTemp & vbCrLf

                        End If

                    End If

204             Next lineaTemp

                ' Escribir el contenido actualizado de vuelta al archivo graficos.txt
206             Open rutaGraficos For Output As #1
208             Print #1, nuevoContenido
210             Close #1

            End If

        End If

        'MsgBox "Proceso completado."
End Sub

Private Sub cmdGrhSinUso_Click()

        Dim mapaNumero As Integer

        Dim mapaMaximo As Integer

100     mapaNumero = CInt(FrmMain.Label16.Caption)
102     mapaMaximo = 845 ' Definir el numero maximo de mapas a procesar

104     Do While mapaNumero <= mapaMaximo
106         Call ProcesarMapa(CStr(mapaNumero))
108         mapaNumero = mapaNumero + 1
        Loop
110     MsgBox "Se han procesado todos los mapas."

End Sub

' Funcion QuickSort para ordenar el array numericamente
Private Sub QuickSort(arr() As Long, low As Long, high As Long)

        Dim pivot As Long, tmp As Long

        Dim i     As Long, j As Long

100     If low < high Then
102         pivot = arr((low + high) \ 2)
104         i = low
106         j = high

108         Do While i <= j
110             Do While arr(i) < pivot
112                 i = i + 1
                Loop

114             Do While arr(j) > pivot
116                 j = j - 1
                Loop

118             If i <= j Then
120                 tmp = arr(i)
122                 arr(i) = arr(j)
124                 arr(j) = tmp
126                 i = i + 1
128                 j = j - 1

                End If

            Loop
130         Call QuickSort(arr, low, j)
132         Call QuickSort(arr, i, high)

        End If

End Sub

Private Sub cmdListadoDe_Click()

        Dim filename As String

100     filename = PATH_Save & NameMap_Save & "1.csm"

102     If FileExist(filename, vbArchive) = False Then
104         Unload Me
106         MsgBox "Primero abre algun mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If

        'FrmRender.Height = 2900
108     FrmRender.top = 2900
110     Call AbrirMapa(filename)
112     ListadoNPCs.Enabled = True
114     handle = FreeFile

116     If Dir(App.Path & "\ListadoNPCs.txt", vbArchive) <> "" Then
118         Kill (App.Path & "\ListadoNPCs.txt")

        End If

120     Open App.Path & "\ListadoNPCs.txt" For Append As #handle

End Sub

Private Sub cmdVerErrores_Click()
100     Shell "C:\WINDOWS\System32\notepad.exe " & App.Path & "\errores.txt", vbNormalFocus

End Sub

Private Sub Command1_Click()

        On Error GoTo Command1_Click_Err

100     Unload Me
        Exit Sub
Command1_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmRender.Command1_Click", Erl)

104     Resume Next

End Sub

Private Sub Command2_Click()
100     Call engine.MapCapture(False, False)

End Sub

Public Sub Command3_Click()

        Dim filename As String

100     FrmMain.cVerBloqueos.value = (FrmMain.cVerBloqueos.value = False)
        'FrmMain.mnuVerBloqueos.Checked = FrmMain.cVerBloqueos.Value
102     FrmMain.mnuVerTranslados.Checked = (FrmMain.mnuVerTranslados.Checked = False)
104     FrmMain.cVerTriggers.value = (FrmMain.cVerTriggers.value = False)

        'FrmMain.mnuVerTriggers.Checked = FrmMain.cVerTriggers.Value
106     If chkSoloMapa.value = 0 Then
108         If chkDesdeActual.value = 1 Then
110             filename = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"
            Else
112             filename = PATH_Save & NameMap_Save & "1.csm"

            End If

        Else
114         filename = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

        End If

116     If FileExist(filename, vbArchive) = False Then
118         Unload Me
120         MsgBox "Primero abre algun mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If

122     If MapInfo.Changed = 1 Then
124         Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

        End If

126     Call AbrirMapa(filename)
128     SaveAll.Enabled = True

End Sub

Public Function IsNorte(ByVal X As Integer, ByVal Y As Integer) As Boolean

100     If MapData(X, Y).blocked = 1 Or MapData(X, Y).blocked = 3 Or MapData(X, Y).blocked = 5 Or MapData(X, Y).blocked = 7 Or MapData(X, Y).blocked = 9 Or MapData(X, Y).blocked = _
                11 Or MapData(X, Y).blocked = 13 Or MapData(X, Y).blocked = 15 Then
102         IsNorte = True
104         Norte = 4
            Exit Function
            Else:
106         IsNorte = False
            Exit Function

        End If

End Function

Public Function IsSur(ByVal X As Integer, ByVal Y As Integer) As Boolean

100     If MapData(X, Y).blocked = 4 Or MapData(X, Y).blocked = 5 Or MapData(X, Y).blocked = 6 Or MapData(X, Y).blocked = 7 Or MapData(X, Y).blocked = 12 Or MapData(X, Y).blocked = _
                13 Or MapData(X, Y).blocked = 14 Or MapData(X, Y).blocked = 15 Then
102         Sur = 1
104         IsSur = True
            Exit Function
        Else
106         IsSur = False
            Exit Function

        End If

End Function

Public Function IsEste(ByVal X As Integer, ByVal Y As Integer) As Boolean

100     If MapData(X, Y).blocked = 2 Or MapData(X, Y).blocked = 3 Or MapData(X, Y).blocked = 6 Or MapData(X, Y).blocked = 7 Or MapData(X, Y).blocked = 10 Or MapData(X, Y).blocked = _
                11 Or MapData(X, Y).blocked = 14 Or MapData(X, Y).blocked = 15 Then
102         Este = 8
104         IsEste = True
            Exit Function
        Else
106         IsEste = False
            Exit Function

        End If

End Function

Public Function IsOeste(ByVal X As Integer, ByVal Y As Integer) As Boolean

100     If MapData(X, Y).blocked = 8 Or MapData(X, Y).blocked = 9 Or MapData(X, Y).blocked = 10 Or MapData(X, Y).blocked = 11 Or MapData(X, Y).blocked = 12 Or MapData(X, Y).blocked _
                = 13 Or MapData(X, Y).blocked = 14 Or MapData(X, Y).blocked = 15 Then
102         Oeste = 2
104         IsOeste = True
            Exit Function
        Else
106         IsOeste = False
            Exit Function

        End If

End Function

Public Function IsBlock(ByVal X As Integer, ByVal Y As Integer) As Boolean

100     If X - 1 < XMinMapSize Or X + 1 > XMaxMapSize Then
102         IsBlock = True
            Exit Function

        End If

104     If Y - 1 < YMinMapSize Or Y + 1 > YMaxMapSize Then
106         IsBlock = True
            Exit Function

        End If

108     IsBlock = (MapData(X, Y).blocked And &HF) >= 1

        'IsBlock = (MapData(X, y).Blocked And &HF) = &HF
End Function

Private Sub SaveAll_Timer()
    Call engine.MapCapture(False, False)

    If Not FrmMain.MapPest(5).visible Then
        SaveAll.Enabled = False
        Exit Sub

    End If

    If FrmRender.chkSoloMapa = 1 Then
        SaveAll.Enabled = False
        Exit Sub

    End If

    Call FrmMain.NextMap

End Sub

Private Sub AplicarReemplazoNPCSotanosEnMapa(ByRef handleArchivo As Integer)

    If chkCambiosSotanosNPC.value <> 1 Or Not gSotanoNPCConfigValida Then Exit Sub

    Dim MapaActual As Long
    MapaActual = Val(FrmMain.Label16.Caption)

    If MapaActual < SOTANO_MAPA_MIN Or MapaActual > SOTANO_MAPA_MAX Then Exit Sub

    Dim X As Integer
    Dim Y As Integer

    For X = 1 To 100
        For Y = 1 To 100
            If MapData(X, Y).npcIndex = gSotanoNPCOriginal Then
                MapData(X, Y).npcIndex = gSotanoNPCNuevo
                Print #handleArchivo, FrmMain.MapPest(4).Caption & " ::: NPC remplazado en " & X & "," & Y & " de " & gSotanoNPCOriginal & " a " & gSotanoNPCNuevo
                MapInfo.Changed = 1
            End If
        Next Y
    Next X

End Sub

Private Sub AplicarMoverNPCSotanosEnMapa(ByRef handleArchivo As Integer)

    If chkMoverNPCSotanos.value <> 1 Or Not gSotanoMoverConfigValida Then Exit Sub

    Dim MapaActual As Long
    MapaActual = Val(FrmMain.Label16.Caption)
    If MapaActual < SOTANO_MAPA_MIN Or MapaActual > SOTANO_MAPA_MAX Then Exit Sub

    If MapData(gSotanoMoverXOrigen, gSotanoMoverYOrigen).npcIndex > 0 Then
        If MapData(gSotanoMoverXDestino, gSotanoMoverYDestino).npcIndex = 0 Then
            MapData(gSotanoMoverXDestino, gSotanoMoverYDestino).npcIndex = MapData(gSotanoMoverXOrigen, gSotanoMoverYOrigen).npcIndex
            MapData(gSotanoMoverXOrigen, gSotanoMoverYOrigen).npcIndex = 0
            Print #handleArchivo, FrmMain.MapPest(4).Caption & " ::: NPC movido de " & gSotanoMoverXOrigen & "," & gSotanoMoverYOrigen & " a " & gSotanoMoverXDestino & "," & gSotanoMoverYDestino
            MapInfo.Changed = 1
        Else
            Print #handleArchivo, FrmMain.MapPest(4).Caption & " ::: No se movio NPC, destino ocupado en " & gSotanoMoverXDestino & "," & gSotanoMoverYDestino
        End If
    Else
        Print #handleArchivo, FrmMain.MapPest(4).Caption & " ::: No se movio NPC, origen vacio en " & gSotanoMoverXOrigen & "," & gSotanoMoverYOrigen
    End If

End Sub

Private Sub MostrarTareaFinalizadaYCerrarReparador()

    Call MsgBox("Tarea finalizada")
    Unload Me

End Sub

Private Sub SaveAllErrores_Timer()

    '<EhHeader>
    On Error Resume Next

    '</EhHeader>
    'Call FixMapas.FixAllErrores
    Dim X As Integer, Y As Integer, BordeX As Integer, BordeY As Integer

    Call NPCsBordes(X, Y)
    BordeX = 11
    BordeY = 8

    Call AplicarReemplazoNPCSotanosEnMapa(handle)
    Call AplicarMoverNPCSotanosEnMapa(handle)

    Dim iniFilePath1 As String

    Dim numbers1()   As Long

    ' Ruta del primer archivo INI
    iniFilePath1 = (App.Path & "\BloqEnXY.ini")
    ' Leer los numeros del primer archivo INI
    numbers1 = ReadNumbersFromIni(iniFilePath1)

    Dim validGrhIndex() As Long

    validGrhIndex = numbers1

    '***************************************************
    Dim iniFilePath2 As String

    Dim numbers2()   As Long

    ' Ruta del segundo archivo INI
    iniFilePath2 = (App.Path & "\BloqGrafXY.ini")
    ' Leer los numeros del segundo archivo INI
    numbers2 = ReadNumbersFromIni(iniFilePath2)

    Dim validGrhIndexDoble() As Long

    validGrhIndexDoble = numbers2

    '*****************************************
    Dim iniFilePath3 As String

    Dim numbers3()   As Long

    ' Ruta del segundo archivo INI
    iniFilePath3 = (App.Path & "\BloqEnXYEspeciales.ini")
    ' Leer los numeros del tercer archivo INI
    numbers3 = ReadNumbersFromIni(iniFilePath3)

    Dim validGrhIndexTriple() As Long

    validGrhIndexTriple = numbers3

    '*****************************************************
    Dim iniFilePath4 As String

    Dim numbers4()   As Long

    ' Ruta del segundo archivo INI
    iniFilePath4 = (App.Path & "\BloqArbolMoverXY.ini")
    ' Leer los numeros del tercer archivo INI
    numbers4 = ReadNumbersFromIni(iniFilePath4)

    Dim validGrhIndexCuatro() As Long

    validGrhIndexCuatro = numbers4

    '******************************************************
    '*****************************************************
    Dim iniFilePath5 As String

    Dim numbers5()   As Long

    ' Ruta del segundo archivo INI
    iniFilePath5 = (App.Path & "\BloqParticulas.ini")
    ' Leer los numeros del tercer archivo INI
    numbers5 = ReadNumbersFromIni(iniFilePath5)

    Dim validGrhIndex5() As Long

    validGrhIndex5 = numbers5

    '******************************************************
    If chkRemplazoCostas.value = 1 Then

        Dim respuesta As VbMsgBoxResult

        respuesta = MsgBox("Este proceso reemplazara¡ elementos del mapa y no puede deshacerse. ?Deseas continuar?", vbYesNo + vbExclamation + vbDefaultButton2, "Advertencia")

        If respuesta = vbNo Then Exit Sub

        For Y = YMinMapSize To YMaxMapSize
            For X = XMinMapSize To XMaxMapSize

                'Remplazo de costas Pasto
                Select Case MapData(X, Y).Graphic(2).grhindex

                    Case 7312
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(2).grhindex = 85313
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapInfo.Changed = 1

                    Case 7305
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(2).grhindex = 85314
                        MapData(X, Y).Graphic(1).grhindex = 6334
                        MapInfo.Changed = 1

                    Case 7299
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(2).grhindex = 85315
                        MapData(X, Y).Graphic(1).grhindex = 6334
                        MapInfo.Changed = 1

                    Case 7318
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(2).grhindex = 85312
                        MapData(X, Y).Graphic(1).grhindex = 6334
                        MapInfo.Changed = 1

                    Case 7285
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X + 1, Y).Graphic(2).grhindex = 0
                        MapData(X + 1, Y).Graphic(1).grhindex = 6334
                        MapData(X, Y - 1).Graphic(2).grhindex = 0
                        MapData(X, Y - 1).Graphic(1).grhindex = 6334
                        MapData(X, Y).Graphic(2).grhindex = 85309
                        MapInfo.Changed = 1

                    Case 7294
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X - 1, Y).Graphic(1).grhindex = 6333
                        MapData(X - 1, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6334
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y - 1).Graphic(1).grhindex = 6333
                        MapData(X, Y - 1).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(2).grhindex = 85311
                        MapInfo.Changed = 1

                    Case 7287
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X + 1, Y).Graphic(1).grhindex = 6334
                        MapData(X + 1, Y).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(1).grhindex = 6334
                        MapData(X, Y + 1).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(2).grhindex = 85308
                        MapInfo.Changed = 1

                    Case 7296
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(1).grhindex = 6333
                        MapData(X, Y + 1).Graphic(2).grhindex = 0
                        MapData(X - 1, Y).Graphic(1).grhindex = 6333
                        MapData(X - 1, Y).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(2).grhindex = 85310
                        MapInfo.Changed = 1

                    Case 7323

                        If MapData(X, Y).Graphic(2).grhindex = 7323 And MapData(X + 1, Y).Graphic(2).grhindex = 7324 Then
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 6333
                            MapData(X + 1, Y).Graphic(2).grhindex = 0
                            MapData(X + 1, Y).Graphic(1).grhindex = 6334
                            MapData(X + 1, Y + 1).Graphic(2).grhindex = 85306
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 6333
                            MapData(X, Y + 1).Graphic(2).grhindex = 85358
                            MapInfo.Changed = 1

                        End If

                    Case 7329

                        If MapData(X, Y).Graphic(2).grhindex = 7329 And MapData(X + 1, Y).Graphic(2).grhindex = 7330 Then
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 6333
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X + 1, Y).Graphic(1).grhindex = 6334
                            MapData(X + 1, Y).Graphic(2).grhindex = 85307
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 6333
                            MapData(X, Y).Graphic(2).grhindex = 85359
                            MapInfo.Changed = 1

                        End If

                    Case 7307

                        If MapData(X, Y).Graphic(2).grhindex = 7307 And MapData(X, Y + 1).Graphic(2).grhindex = 7309 Then
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 6333
                            MapData(X, Y + 1).Graphic(2).grhindex = 0
                            MapData(X, Y + 1).Graphic(1).grhindex = 6334
                            MapData(X, Y + 1).Graphic(2).grhindex = 85305
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 6333
                            MapData(X, Y).Graphic(2).grhindex = 85357
                            MapInfo.Changed = 1

                        End If

                    Case 7320

                        If MapData(X, Y).Graphic(2).grhindex = 7320 And MapData(X, Y + 1).Graphic(2).grhindex = 7322 Then
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 6333
                            MapData(X, Y + 1).Graphic(2).grhindex = 0
                            MapData(X, Y + 1).Graphic(1).grhindex = 6333
                            MapData(X, Y + 1).Graphic(2).grhindex = 85304
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 6333
                            MapData(X, Y).Graphic(2).grhindex = 85356
                            MapInfo.Changed = 1

                        End If

                    Case 7296
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapInfo.Changed = 1

                    Case 7289
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapInfo.Changed = 1

                    Case 7321
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapInfo.Changed = 1

                    Case 7309
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y).Graphic(2).grhindex = 85357
                        MapInfo.Changed = 1

                    Case 7330
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y).Graphic(2).grhindex = 85359
                        MapInfo.Changed = 1

                    Case 7324
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y + 1).Graphic(2).grhindex = 85358
                        MapInfo.Changed = 1

                    Case 7322
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y).Graphic(2).grhindex = 85356
                        MapInfo.Changed = 1

                    Case 7288
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y + 1).Graphic(2).grhindex = 85358
                        MapInfo.Changed = 1

                    Case 7286
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y).Graphic(2).grhindex = 85359
                        MapInfo.Changed = 1

                    Case 7283
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y).Graphic(2).grhindex = 85357
                        MapInfo.Changed = 1

                    Case 7295
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y + 1).Graphic(2).grhindex = 85358
                        MapInfo.Changed = 1

                    Case 7293
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y).Graphic(2).grhindex = 85359
                        MapInfo.Changed = 1

                        '******************************************************************************
                        '***************costa arena animada
                    Case 7364
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(2).grhindex = 85489
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapInfo.Changed = 1

                    Case 7353
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(2).grhindex = 85490
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapInfo.Changed = 1

                    Case 7347
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(2).grhindex = 85491
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapInfo.Changed = 1

                    Case 7370
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(2).grhindex = 85488
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapInfo.Changed = 1

                        '*********************************************
                    Case 7333
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X + 1, Y).Graphic(2).grhindex = 0
                        MapData(X + 1, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y - 1).Graphic(2).grhindex = 0
                        MapData(X, Y - 1).Graphic(1).grhindex = 7705
                        MapData(X, Y).Graphic(2).grhindex = 85485
                        MapInfo.Changed = 1

                    Case 7342
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X - 1, Y).Graphic(1).grhindex = 7705
                        MapData(X - 1, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y - 1).Graphic(1).grhindex = 7705
                        MapData(X, Y - 1).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(2).grhindex = 85487
                        MapInfo.Changed = 1

                    Case 7335
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X + 1, Y).Graphic(1).grhindex = 7705
                        MapData(X + 1, Y).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(1).grhindex = 7705
                        MapData(X, Y + 1).Graphic(2).grhindex = 0
                        MapData(X, Y + 1).Graphic(2).grhindex = 85484
                        MapInfo.Changed = 1

                    Case 7346
                        MapData(X, Y).Graphic(1).grhindex = 6333
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y - 1).Graphic(1).grhindex = 6333
                        MapData(X, Y - 1).Graphic(2).grhindex = 0
                        MapData(X - 1, Y - 1).Graphic(1).grhindex = 6333
                        MapData(X - 1, Y - 1).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(2).grhindex = 85486
                        MapInfo.Changed = 1

                        '*********************************************************************
                    Case 7355

                        If MapData(X, Y).Graphic(2).grhindex = 7355 And MapData(X + 1, Y).Graphic(2).grhindex = 7356 Then
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 7705
                            MapData(X + 1, Y).Graphic(2).grhindex = 0
                            MapData(X + 1, Y).Graphic(1).grhindex = 7705
                            MapData(X + 1, Y + 1).Graphic(2).grhindex = 85482
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 7705
                            MapData(X, Y + 1).Graphic(2).grhindex = 85534
                            MapInfo.Changed = 1

                        End If

                    Case 7377

                        If MapData(X, Y).Graphic(2).grhindex = 7377 And MapData(X + 1, Y).Graphic(2).grhindex = 7378 Then
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 7705
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X + 1, Y).Graphic(1).grhindex = 6334
                            MapData(X + 1, Y).Graphic(2).grhindex = 85483
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 7705
                            MapData(X, Y).Graphic(2).grhindex = 85535
                            MapInfo.Changed = 1

                        End If

                    Case 7359

                        If MapData(X, Y).Graphic(2).grhindex = 7359 And MapData(X, Y + 1).Graphic(2).grhindex = 7361 Then
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 7705
                            MapData(X, Y + 1).Graphic(2).grhindex = 0
                            MapData(X, Y + 1).Graphic(1).grhindex = 7705
                            MapData(X, Y + 1).Graphic(2).grhindex = 85481
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 7705
                            MapData(X, Y).Graphic(2).grhindex = 85533
                            MapInfo.Changed = 1

                        End If

                    Case 7372

                        If MapData(X, Y).Graphic(2).grhindex = 7372 And MapData(X, Y + 1).Graphic(2).grhindex = 7374 Then
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 7705
                            MapData(X, Y + 1).Graphic(2).grhindex = 0
                            MapData(X, Y + 1).Graphic(1).grhindex = 7705
                            MapData(X, Y + 1).Graphic(2).grhindex = 85480
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(1).grhindex = 7705
                            MapData(X, Y).Graphic(2).grhindex = 85532
                            MapInfo.Changed = 1

                        End If

                        '**************************************************************************************************************
                    Case 7331
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y).Graphic(2).grhindex = 85533
                        MapInfo.Changed = 1

                    Case 7378
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y).Graphic(2).grhindex = 85535
                        MapInfo.Changed = 1

                    Case 7336
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y + 1).Graphic(2).grhindex = 85534
                        MapInfo.Changed = 1

                    Case 7343
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y + 1).Graphic(2).grhindex = 85534
                        MapInfo.Changed = 1

                    Case 7361
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y).Graphic(2).grhindex = 85533
                        MapInfo.Changed = 1

                    Case 7340
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y).Graphic(2).grhindex = 85532
                        MapInfo.Changed = 1

                    Case 7374
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y).Graphic(2).grhindex = 85532
                        MapInfo.Changed = 1

                    Case 7334
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y).Graphic(2).grhindex = 85535
                        MapInfo.Changed = 1

                    Case 7356
                        MapData(X, Y).Graphic(2).grhindex = 0
                        MapData(X, Y).Graphic(1).grhindex = 7705
                        MapData(X, Y + 1).Graphic(2).grhindex = 85534
                        MapInfo.Changed = 1

                        '                    Case 7286
                        '                        MapData(X, y).Graphic(2).grhindex = 0
                        '                        MapData(X, y).Graphic(1).grhindex = 7705
                        '                        MapData(X, y).Graphic(2).grhindex = 85359
                        '                        MapInfo.Changed = 1
                End Select

                '*******************************************************************************
                If MapData(X, Y).Graphic(2).grhindex = 85306 Or MapData(X, Y).Graphic(2).grhindex = 85534 Or MapData(X, Y).Graphic(2).grhindex = 85313 Or MapData(X, Y).Graphic( _
                        2).grhindex = 85358 Or MapData(X, Y).Graphic(2).grhindex = 85315 Or MapData(X, Y).Graphic(2).grhindex = 85489 Or MapData(X, Y).Graphic(2).grhindex = _
                        85482 Or MapData(X, Y).Graphic(2).grhindex = 85491 Then
                    If MapData(X, Y).trigger = 11 Then
                        '                        Debug.Print "ya tiene nado"
                    Else
                        MapData(X, Y).trigger = 18

                    End If

                    MapInfo.Changed = 1

                End If

            Next X
        Next Y

    End If

    '*****************************************************************************************************
    '*****************************************************************************************************
    'Grhs y Objetos en el mapa
    '*****************************************************************************************************
    '*****************************************************************************************************
    '******************************************************************************************************
    ' Autocompletar Faroles y hogar a lea By ReyarB
    '******************************************************************************************************
    For Y = YMinMapSize + BordeY To YMaxMapSize - BordeY
        For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

            ' borrar  Call ModParticulas.FixLuces(X, y, handle, MapData(X, y).luz.Rango, MapData(X, y).luz.color, MapData(X, y).Graphic(3).grhindex, MapData(X, y).particle_Index)
            'Call cabaas(X, y, MapData(X, y).Graphic(3).grhindex)
            If FrmRender.chkReparar.value = 1 Then
                Call ProcesarBloqueoGraficoEscaneado(X, Y, handle, True, validGrhIndexTriple, validGrhIndexDoble, validGrhIndex)

                If (IndexOf(validGrhIndex5, MapData(X, Y).Graphic(3).grhindex) > -1 And MapData(X, Y).Graphic(3).grhindex <> 0) Or (IndexOf(validGrhIndex5, MapData(X, Y).Graphic( _
                        4).grhindex) > -1 And MapData(X, Y).Graphic(4).grhindex <> 0) Then
                    Call modBloqEspecial.Particulas(X, Y, handle, MapData(X, Y).luz.Rango, MapData(X, Y).luz.color, MapData(X, Y).Graphic(3).grhindex, MapData(X, _
                            Y).particle_Index, Norte, Sur, Este, Oeste)

                End If

            Else
                Call ProcesarBloqueoGraficoEscaneado(X, Y, handle, False, validGrhIndexTriple, validGrhIndexDoble, validGrhIndex)

                If (IndexOf(validGrhIndex5, MapData(X, Y).Graphic(3).grhindex) > -1 And MapData(X, Y).Graphic(3).grhindex <> 0) Or (IndexOf(validGrhIndex5, MapData(X, Y).Graphic( _
                        4).grhindex) > -1 And MapData(X, Y).Graphic(4).grhindex <> 0) Then
                    Call modBloqEspecial.Particulas(X, Y, handle, MapData(X, Y).luz.Rango, MapData(X, Y).luz.color, MapData(X, Y).Graphic(3).grhindex, MapData(X, _
                            Y).particle_Index, Norte, Sur, Este, Oeste)

                End If

            End If

            ModCasas.FixCasas X, Y, handle, Norte, Sur, Este, Oeste

            '**********************************************************************************************************************
            'Bloqueos Triple Doble y comun
            '**********************************************************************************************************************
            '**********************************************************************************************************************
            'Puertas Comunes
            '**********************************************************************************************************************
            If MapData(X, Y).objInfo.objindex Then
                If ObjData(MapData(X, Y).objInfo.objindex).objType = 6 And InfoClaves.value = True Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " ," & "Clave ," & ObjData(MapData(X, Y).objInfo.objindex).clave & ", " & _
                            ObjData(MapData(X, Y).objInfo.objindex).name

                End If

            End If

            '**********************************************************************************************************************
            'Puertas Comunes
            '**********************************************************************************************************************
            If MapData(X, Y).objInfo.objindex Then
                If ObjData(MapData(X, Y).objInfo.objindex).objType = 6 And ObjData(MapData(X, Y).objInfo.objindex).Subtipo = 0 Then
                    If FrmRender.chkPuertas.value = 1 Then
                        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                            If FrmRender.IsNorte(X + 1, Y - 1) Then iz = iz + Norte

                            'If FrmRender.IsSur(X + 1, y + 1) Then iz = iz + Sur
                            If FrmRender.IsOeste(X, Y) Then iz = iz + Oeste
                            If FrmRender.IsEste(X + 2, Y) Then iz = iz + Este
                            If iz = 16 Then iz = 0
                            If Not FrmRender.IsBlock(X + 1, Y) And Not MapData(X + 1, Y).blocked = iz + 1 Then
                                MapData(X + 1, Y).blocked = iz + 1
                                MapInfo.Changed = 1

                            End If

                            If ObjData(MapData(X, Y).objInfo.objindex).Cerrada = 1 Then
                                If MapData(X, Y).blocked <> 1 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: Falto bloqueo parcial al Norte"
                                    MapData(X, Y).blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X - 1, Y).blocked <> 1 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y & " :::: Falto bloqueo parcial al Norte"
                                    MapData(X - 1, Y).blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If Not (MapData(X - 1, Y + 1).blocked = 6 Or MapData(X - 1, Y + 1).blocked = 4) Then
                                    If MapData(X - 1, Y + 1).blocked < 0 Then
                                        MapData(X - 1, Y + 1).blocked = 6
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y + 1 & " :::: Falto bloqueo parcial al Sur"
                                    Else
                                        MapData(X - 1, Y + 1).blocked = 4
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y + 1 & " :::: Falto bloqueo parcial al Sur"

                                    End If

                                    MapInfo.Changed = 1

                                End If

                                If Not (MapData(X, Y + 1).blocked = 12 Or MapData(X, Y + 1).blocked = 4) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y + 1 & " :::: Falto bloqueo parcial al Sur"

                                    If MapData(X, Y + 1).blocked < 0 Then
                                        MapData(X, Y + 1).blocked = 12
                                    Else
                                        MapData(X, Y + 1).blocked = 4

                                    End If

                                    MapInfo.Changed = 1

                                End If

                                If Not (MapData(X + 1, Y + 1).blocked = 15 Or MapData(X + 1, Y + 1).blocked = 4) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y + 1 & " :::: Falto bloqueo parcial al Sur"

                                    If MapData(X + 1, Y + 1).blocked < 0 Then
                                        MapData(X + 1, Y + 1).blocked = 15
                                    Else
                                        MapData(X + 1, Y + 1).blocked = 4

                                    End If

                                    MapInfo.Changed = 1

                                End If

                            Else ' Puerta abierta

                                If MapData(X, Y).blocked <> 0 Then
                                    MapData(X, Y).blocked = 16
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X - 1, Y).blocked <> 0 Then
                                    MapData(X - 1, Y).blocked = 0
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X - 1, Y + 1).blocked <> 0 Then
                                    MapData(X - 1, Y + 1).blocked = 0
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X, Y + 1).blocked <> 0 Then
                                    MapData(X, Y + 1).blocked = 0
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                            End If

                        End If

                    Else

                        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                            If Not FrmRender.IsBlock(X + 1, Y) And Not (MapData(X + 1, Y).blocked And 1) <> 0 And ((MapData(X + 1, Y + 1).blocked And 4) <> 0) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"

                            End If

                            If ObjData(MapData(X, Y).objInfo.objindex).Cerrada = 1 Then
                                If (MapData(X, Y).blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, Y).blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, Y + 1).blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X, Y + 1).blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                            Else

                                If (MapData(X, Y).blocked And 1) <> 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: HAY BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, Y).blocked And 1) <> 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y & " :::: HAY BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, Y + 1).blocked And 4) <> 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y + 1 & " :::: HAY BLOQUEO PARCIAL"

                                End If

                                If (MapData(X, Y + 1).blocked And 4) <> 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y + 1 & " :::: HAY BLOQUEO PARCIAL"

                                End If

                                If Not (MapData(X, Y + 1).blocked = 4 Or Not MapData(X, Y + 1).blocked = 15) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y + 1 & " :::: HAY BLOQUEO "

                                End If

                            End If

                        End If

                    End If

                End If

                '*********************************************************************************************************
                ' Falta la IA
                '*********************************************************************************************************
                If ObjData(MapData(X, Y).objInfo.objindex).objType = 6 And ObjData(MapData(X, Y).objInfo.objindex).Subtipo = 2 Then

                    'Call Puertatipo2
                End If

                '************************************************************************************************************
                'PUERTA DUCTO
                '************************************************************************************************************
                If ObjData(MapData(X, Y).objInfo.objindex).objType = 6 And ObjData(MapData(X, Y).objInfo.objindex).Subtipo = 3 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                        If FrmRender.chkPuertas.value = 1 Then
                            If Not FrmRender.IsBlock(X + 2, Y) And Not ((MapData(X + 2, Y).blocked And 1) <> 0 And (MapData(X + 2, Y).blocked And 4) <> 0) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 2 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"
                                MapData(X + 2, Y).blocked = 15
                                MapInfo.Changed = 1

                            End If

                            If Not FrmRender.IsBlock(X - 2, Y) And Not ((MapData(X - 2, Y).blocked And 1) <> 0 And (MapData(X - 2, Y).blocked And 4) <> 0) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 2 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"
                                MapData(X - 2, Y).blocked = 15
                                MapInfo.Changed = 1

                            End If

                            If ObjData(MapData(X, Y).objInfo.objindex).Cerrada = 1 Then
                                If (MapData(X - 1, Y).blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X - 1, Y).blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X, Y).blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X, Y).blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X + 1, Y).blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X + 1, Y).blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X - 1, Y + 1).blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X - 1, Y + 1).blocked = 4
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X, Y + 1).blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X, Y + 1).blocked = 4
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X + 1, Y + 1).blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X + 1, Y + 1).blocked = 4
                                    MapInfo.Changed = 1

                                End If

                            Else

                                If Not FrmRender.IsBlock(X + 2, Y) And Not ((MapData(X + 2, Y).blocked And 1) <> 0 And (MapData(X + 2, Y).blocked And 4) <> 0) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 2 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"

                                End If

                                If Not FrmRender.IsBlock(X - 2, Y) And Not ((MapData(X - 2, Y).blocked And 1) <> 0 And (MapData(X - 2, Y).blocked And 4) <> 0) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 2 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"

                                End If

                                If (MapData(X - 1, Y).blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X, Y).blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X + 1, Y).blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, Y + 1).blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X, Y + 1).blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X + 1, Y + 1).blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                            End If

                        End If

                    End If

                End If

                '                '***********************************************************************************************************************
                '                'Puerta de una hoja
                '                '***********************************************************************************************************************
                FixMapas.FixPuertas X, Y, handle

            End If

            '******************************************************************************************
            ' Arbol con con doble Bloqueo X,Y X-1,Y
            '******************************************************************************************
            If MapData(X, Y).objInfo.objindex Then
                If (ObjData(MapData(X, Y).objInfo.objindex).objType = 4 And (ObjData(MapData(X, Y).objInfo.objindex).grhindex = 55638)) Then
                    If FrmRender.chkArboles.value = 1 Then
                        If MapData(X, Y).blocked <> 15 Or MapData(X - 1, Y).blocked <> 15 Then
                            MapData(X, Y).blocked = 15
                            MapData(X - 1, Y).blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Faltaba un bloq :" & MapData(X, Y).Graphic(3).grhindex

                        End If

                    Else

                        If MapData(X, Y).blocked <> 15 Or MapData(X - 1, Y).blocked <> 15 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Falta un bloq " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

            '******************************************************************************************
            ' Arbol con con doble Bloqueo X,Y X-1,Y
            '******************************************************************************************
            If MapData(X, Y).objInfo.objindex Then
                If (ObjData(MapData(X, Y).objInfo.objindex).objType = 4 And (ObjData(MapData(X, Y).objInfo.objindex).grhindex = 463)) Then
                    If FrmRender.chkArboles.value = 1 Then
                        If MapData(X, Y).blocked <> 15 Or MapData(X - 1, Y).blocked <> 15 Or MapData(X, Y - 1).blocked <> 15 Or MapData(X - 1, Y - 1).blocked <> 15 Then
                            MapData(X, Y).blocked = 15
                            MapData(X - 1, Y).blocked = 15
                            MapData(X, Y - 1).blocked = 15
                            MapData(X - 1, Y - 1).blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Faltaba un bloq "

                        End If

                    Else

                        If MapData(X, Y).blocked <> 15 Or MapData(X - 1, Y).blocked <> 15 Or MapData(X, Y - 1).blocked <> 15 Or MapData(X - 1, Y - 1).blocked <> 15 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Falta un bloq "

                        End If

                    End If

                End If

            End If

            '******************************************************************************************
            ' Arbol con con doble grafico
            '******************************************************************************************
            If MapData(X, Y).objInfo.objindex Then
                If (ObjData(MapData(X, Y).objInfo.objindex).objType = 4 And MapData(X, Y).Graphic(3).grhindex > 0 And MapData(X, Y).Graphic(3).grhindex <> 55633 And MapData(X, _
                        Y).Graphic(3).grhindex <> 55627) Then

                    If FrmRender.chkArboles.value = 1 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Saco Arbol con doble grafico :" & MapData(X, Y).Graphic( _
                                3).grhindex
                        MapData(X, Y).Graphic(3).grhindex = 0
                        MapInfo.Changed = 1
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Arbol con doble grafico " & MapData(X, Y).Graphic( _
                                3).grhindex

                    End If

                End If

            End If

            '******************************************************************************************
            ' saco bloq Especifico busqueda especial y consultas
            '******************************************************************************************
            If MapData(X, Y).blocked = 16 Then
                If chkReparar.value = 1 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: BLOQUEO 16"
                    MapData(X, Y).blocked = 0
                    MapInfo.Changed = 1

                End If

            End If

            '******************************************************************************************
            '  busqueda especial y consultas
            '******************************************************************************************
            '               Dim igraf As Integer
            '
            '               Dim PrimerGraficoOLD As Long
            '               Dim PrimerGraficoNEW As Long
            '
            '               PrimerGraficoOLD = 60924
            '               PrimerGraficoNEW = 62309
            '
            '               For igraf = 0 To 1023
            '
            '                           If MapData(X, y).Graphic(1).grhindex = (PrimerGraficoOLD + igraf) Then
            '                                   Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion camino : " & X & ", " & y & " ; " & MapData(X, y).Graphic(1).grhindex
            '                                   Debug.Print igraf
            '
            '                                   MapData(X, y).Graphic(1).grhindex = (PrimerGraficoNEW + igraf)
            '
            '                                   MapInfo.Changed = 1
            '
            '                           End If
            '                       Next igraf
            '********************************************************************************************************
            '***************************************************************************************************
            '            If MapData(X, y).Trigger = 8 Then
            ''                If (MapData(X, y).Graphic(1).grhindex >= 1505 And MapData(X, y).Graphic(1).grhindex <= 1520) Then
            ''                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Triggers: " & X & ", " & y
            ''                End If
            '                MapData(X, y).Trigger = 11
            '                MapInfo.Changed = 1
            ''
            '
            '            End If
            '**************************************************************************************************
            'Busqueda de GRHs
            '**************************************************************************************************
            Dim Capa As Byte

            If FrmRender.chkBuscarGrafico.value = 1 Then

                For Capa = 1 To 4

                    If MapData(X, Y).Graphic(Capa).grhindex = txtBuscoGrafico.Text And controls("chkCapa" & Capa).value = 1 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: El Grh " & txtBuscoGrafico.Text & " se encuentra en: " & X & ", " & Y & " y en Capa " & Capa

                    End If

                Next Capa

            End If

            '******************************************************************************************
            'Arbol total en X,Y X-1,Y X-3,Y X-3,Y
            '******************************************************************************************
            If MapData(X, Y).Graphic(3).grhindex = 50988 Or MapData(X, Y).Graphic(3).grhindex = 19486 Then  'x 4 a la izq
                If Not FrmRender.IsBlock(X, Y) Or Not FrmRender.IsBlock(X - 1, Y) Or Not FrmRender.IsBlock(X - 2, Y) Or Not FrmRender.IsBlock(X - 3, Y) Then
                    If FrmRender.chkArboles.value = 1 Then
                        If (X - 1 > 0 And Y > 0) Then MapData(X - 1, Y).blocked = 15
                        If (X - 2 > 0 And Y > 0) Then MapData(X - 2, Y).blocked = 15
                        If (X - 3 > 0 And Y > 0) Then MapData(X - 3, Y).blocked = 15
                        MapData(X, Y).blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X - 4 & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, _
                                Y).Graphic(3).grhindex & " ya fue puesto."
                    Else

                        If (X - 1 > 0 And Y > 0) Then MapData(X - 1, Y).blocked = 15
                        If (X - 2 > 0 And Y > 0) Then MapData(X - 2, Y).blocked = 15
                        If (X - 3 > 0 And Y > 0) Then MapData(X - 3, Y).blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, Y).Graphic( _
                                3).grhindex & "."

                    End If

                End If

            End If

            '******************************************************************************************
            'Objetos bloq total  X,Y X-1,Y X-2,Y
            '******************************************************************************************
            If MapData(X, Y).Graphic(3).grhindex = 12754 Or MapData(X, Y).Graphic(3).grhindex = 19487 Or MapData(X, Y).Graphic(3).grhindex = 12755 Or MapData(X, Y).Graphic( _
                    3).grhindex = 19485 Or MapData(X, Y).Graphic(3).grhindex = 19491 Or MapData(X, Y).Graphic(3).grhindex = 19489 Then
                If Not FrmRender.IsBlock(X, Y) Or Not FrmRender.IsBlock(X - 1, Y) Or Not FrmRender.IsBlock(X - 2, Y) Then
                    If chkCarteles.value = 1 Then
                        If (X > 0 And Y > 0) Then MapData(X, Y).blocked = 15
                        If (X - 1 > 0 And Y > 0) Then MapData(X - 1, Y).blocked = 15
                        If (X - 2 > 0 And Y > 0) Then MapData(X - 2, Y).blocked = 15
                        MapData(X, Y).blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Palmera: " & X & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, _
                                Y).Graphic(3).grhindex & " ya fue puesto."
                    Else

                        If (X - 1 > 0 And Y > 0) Then MapData(X - 1, Y).blocked = 15
                        If (X - 2 > 0 And Y > 0) Then MapData(X - 2, Y).blocked = 15
                        If (X - 3 > 0 And Y > 0) Then MapData(X - 3, Y).blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Palmera: " & X & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, _
                                Y).Graphic(3).grhindex & "."

                    End If

                End If

            End If

            '******************************************************************************************
            'Arbol total en X-3,Y
            '******************************************************************************************
            'palmeras en x-3
            If MapData(X, Y).Graphic(3).grhindex = 1879 Then
                If Not FrmRender.IsBlock(X - 3, Y) Then
                    If FrmRender.chkArboles.value = 1 Then
                        MapData(X - 3, Y).blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Palmera: " & X - 3 & ", " & Y & " :::: Falta bloqueos al grafico " & MapData(X, _
                                Y).Graphic(3).grhindex
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Palmera: " & X - 3 & ", " & Y & " :::: Falta bloqueos al grafico " & MapData(X, _
                                Y).Graphic(3).grhindex

                    End If

                End If

            End If

            '*******************************************************************************************
            'Palmeras en X-2,Y-1  X-2,Y-1 X-1,Y-2 X-1,Y-2
            '*******************************************************************************************
            If MapData(X, Y).Graphic(3).grhindex = 12174 Then
                If Not FrmRender.IsBlock(X - 2, Y) Or Not FrmRender.IsBlock(X - 2, Y - 1) Or Not FrmRender.IsBlock(X - 2, Y - 2) Or Not FrmRender.IsBlock(X - 1, Y - 2) Or Not _
                        FrmRender.IsBlock(X - 1, Y - 1) Then
                    If FrmRender.chkArboles.value = 1 Then
                        MapData(X - 2, Y).blocked = 15
                        MapInfo.Changed = 1

                        If (X - 2 > 0 And Y - 1 > 0) Then MapData(X - 2, Y - 1).blocked = 15
                        If (X - 2 > 0 And Y - 2 > 0) Then MapData(X - 2, Y - 2).blocked = 15
                        If (X - 1 > 0 And Y - 1 > 0) Then MapData(X - 1, Y - 1).blocked = 15
                        If (X - 1 > 0 And Y - 2 > 0) Then MapData(X - 1, Y - 2).blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Palmera: " & X - 1 & ", " & Y & " :::: Faltaba el bloqueos al grafico " & MapData(X, _
                                Y).Graphic(3).grhindex & " ya fue puesto."
                    Else

                        If (X - 2 > 0 And Y - 1 > 0) Then MapData(X - 2, Y - 1).blocked = 15
                        If (X - 2 > 0 And Y - 2 > 0) Then MapData(X - 2, Y - 2).blocked = 15
                        If (X - 1 > 0 And Y - 1 > 0) Then MapData(X - 1, Y - 1).blocked = 15
                        If (X - 1 > 0 And Y - 2 > 0) Then MapData(X - 1, Y - 2).blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Palmera: " & X - 1 & ", " & Y & " :::: Faltaba el bloqueos al grafico " & MapData(X, _
                                Y).Graphic(3).grhindex & "."

                    End If

                End If

            End If

            '**********************************************************************************************
            'Palmeras en X-1,Y
            '**********************************************************************************************
            If MapData(X, Y).Graphic(3).grhindex = 433 Or MapData(X, Y).Graphic(3).grhindex = 460 Or MapData(X, Y).Graphic(3).grhindex = 461 Or MapData(X, Y).Graphic(3).grhindex _
                    = 1892 Or MapData(X, Y).Graphic(3).grhindex = 1877 Or MapData(X, Y).Graphic(3).grhindex = 1890 Or MapData(X, Y).Graphic(3).grhindex = 1891 Or MapData(X, _
                    Y).Graphic(3).grhindex = 1881 Then
                If Not FrmRender.IsBlock(X - 1, Y) Then
                    If FrmRender.chkArboles.value = 1 Then
                        MapData(X - 1, Y).blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Palmera: " & X - 1 & ", " & Y & " :::: Faltaba el bloqueos al grafico " & MapData(X, _
                                Y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Palmera: " & X - 1 & ", " & Y & " :::: Faltaba el bloqueos al grafico " & MapData(X, _
                                Y).Graphic(3).grhindex

                    End If

                End If

            End If

            '**************************************************************************************************
            'Pinos del Polo
            '**************************************************************************************************
            If MapData(X, Y).Graphic(3).grhindex = 12581 Or MapData(X, Y).Graphic(3).grhindex = 12170 Or MapData(X, Y).Graphic(3).grhindex = 12175 Or MapData(X, Y).Graphic( _
                    3).grhindex = 12166 Or MapData(X, Y).Graphic(3).grhindex = 12168 Or MapData(X, Y).Graphic(3).grhindex = 12165 Or MapData(X, Y).Graphic(3).grhindex = 12169 _
                    Then

                Dim isBlocked As Boolean

                isBlocked = FrmRender.IsBlock(X, Y) And FrmRender.IsBlock(X - 1, Y) And FrmRender.IsBlock(X + 1, Y) And FrmRender.IsBlock(X, Y - 1) And FrmRender.IsBlock(X - 1, _
                        Y - 1) And FrmRender.IsBlock(X + 1, Y - 1)

                If Not isBlocked Then
                    If FrmRender.chkArboles.value = 1 Then
                        If X - 1 > 0 And MapData(X - 1, Y).blocked = 0 Then MapData(X - 1, Y).blocked = 15
                        If X + 1 < 100 And MapData(X + 1, Y).blocked = 0 Then MapData(X + 1, Y).blocked = 15
                        If Y - 1 > 0 And MapData(X, Y).blocked = 0 Then MapData(X, Y).blocked = 15
                        If X - 1 > 0 And MapData(X - 1, Y - 1).blocked = 0 Then MapData(X - 1, Y - 1).blocked = 15
                        If X + 1 < 100 And MapData(X + 1, Y - 1).blocked = 0 Then MapData(X + 1, Y - 1).blocked = 15
                        If Y - 1 > 0 And MapData(X, Y - 1).blocked = 0 Then MapData(X, Y - 1).blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Pino: " & X & ", " & Y & " :::: Pinos del Polo Faltaban varios Bloqueos al grafico " & _
                                MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                    Else

                        Dim printString As String

                        If X - 1 > 0 And MapData(X - 1, Y).blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posicion del Pino: " & X - 1 & ", " & Y & " :::: Pinos del Polo Faltan Bloqueos al grafico " & _
                                    MapData(X, Y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If X + 1 < 100 And MapData(X + 1, Y).blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posicion del Pino: " & X + 1 & ", " & Y & " :::: Pinos del Polo Faltan Bloqueos al grafico " & _
                                    MapData(X, Y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If Y - 1 > 0 And MapData(X, Y).blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posicion del Pino: " & X & ", " & Y & " :::: Pinos del Polo Faltan Bloqueos al grafico " & MapData( _
                                    X, Y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If X - 1 > 0 And MapData(X - 1, Y - 1).blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posicion del Pino: " & X - 1 & ", " & Y - 1 & " :::: Pinos del Polo Faltan Bloqueos al grafico " & _
                                    MapData(X, Y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If X + 1 < 100 And MapData(X + 1, Y - 1).blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posicion del Pino: " & X + 1 & ", " & Y - 1 & " :::: Pinos del Polo Faltan Bloqueos al grafico " & _
                                    MapData(X, Y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If Y - 1 > 0 And MapData(X, Y - 1).blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posicion del Pino: " & X & ", " & Y - 1 & " :::: Pinos del Polo Faltan Bloqueos al grafico " & _
                                    MapData(X, Y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                    End If

                End If

            End If

            '**************************************************************************************************
            'Palmeras desiereto
            '**************************************************************************************************
            If MapData(X, Y).Graphic(3).grhindex = 1880 Or MapData(X, Y).Graphic(3).grhindex = 16191 Or MapData(X, Y).Graphic(3).grhindex = 16193 Or MapData(X, Y).Graphic( _
                    3).grhindex = 19495 Or MapData(X, Y).Graphic(3).grhindex = 1878 Or MapData(X, Y).Graphic(3).grhindex = 55635 Or MapData(X, Y).Graphic(3).grhindex = 1887 Or _
                    MapData(X, Y).Graphic(3).grhindex = 1886 Then
                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                    If Not FrmRender.IsBlock(X, Y) Then
                        If FrmRender.chkArboles.value = 1 Then
                            MapData(X, Y).blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Arbol o arbusto: " & X & ", " & Y & " :::: Faltaban Bloqueos al grafico " & MapData( _
                                    X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion de la Arbol o arbusto: " & X & ", " & Y & " :::: Faltaban Bloqueos al grafico " & MapData( _
                                    X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

            '**************************************************************************************************
            'Palmeras desiereto
            '**************************************************************************************************
            If MapData(X, Y).Graphic(3).grhindex = 12581 Or MapData(X, Y).Graphic(3).grhindex = 32145 Or MapData(X, Y).Graphic(3).grhindex = 32160 Then 'bloques de 3 y 3 arriba
                If Not FrmRender.IsBlock(X, Y) Or Not FrmRender.IsBlock(X - 1, Y) Or Not FrmRender.IsBlock(X + 1, Y) Or Not FrmRender.IsBlock(X, Y - 1) Or Not FrmRender.IsBlock( _
                        X - 1, Y - 1) Or Not FrmRender.IsBlock(X + 1, Y - 1) Then
                    If FrmRender.chkArboles.value = 1 Then
                        MapData(X, Y).blocked = 15
                        MapInfo.Changed = 1

                        If X - 1 > 0 Then MapData(X - 1, Y).blocked = 15
                        If X + 1 < 100 Then MapData(X + 1, Y).blocked = 15
                        If Y - 1 > 0 Then MapData(X, Y - 1).blocked = 15
                        If (X - 1 > 0 And Y - 1 > 0) Then MapData(X - 1, Y - 1).blocked = 15
                        If (X + 1 < 100 And Y - 1 > 0) Then MapData(X + 1, Y - 1).blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, Y).Graphic( _
                                3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: FALTA Bloqueos al grafico " & MapData(X, Y).Graphic( _
                                3).grhindex

                    End If

                End If

            End If

            If MapData(X, Y).Graphic(3).grhindex = 463 Then 'bloques de 3 y 3 arriba
                If Not FrmRender.IsBlock(X, Y) Or Not FrmRender.IsBlock(X - 1, Y) Or Not FrmRender.IsBlock(X - 2, Y) Or Not FrmRender.IsBlock(X, Y - 1) Or Not FrmRender.IsBlock( _
                        X - 1, Y - 1) Or Not FrmRender.IsBlock(X - 2, Y - 1) Then
                    If FrmRender.chkArboles.value = 1 Then
                        MapData(X, Y).blocked = 15
                        MapInfo.Changed = 1

                        If X - 1 > 0 Then MapData(X - 1, Y).blocked = 15
                        If X - 2 > 0 Then MapData(X - 2, Y).blocked = 15
                        If Y - 1 > 0 Then MapData(X, Y - 1).blocked = 15
                        If (X - 1 > 0 And Y - 1 > 0) Then MapData(X - 1, Y - 1).blocked = 15
                        If (X - 2 > 0 And Y - 1 > 0) Then MapData(X - 2, Y - 1).blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Faltaban Bloqueos al grafico " & MapData(X, Y).Graphic( _
                                3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: FALTA Bloqueos al grafico " & MapData(X, Y).Graphic( _
                                3).grhindex & "."

                    End If

                End If

            End If

            'Arboles x,y y x+1,y
            If MapData(X, Y).Graphic(3).grhindex = 6598 Or MapData(X, Y).Graphic(3).grhindex = 2549 Then
                If Not FrmRender.IsBlock(X, Y) Or MapData(X + 1, Y).blocked = 0 Then
                    If FrmRender.chkArboles.value = 1 Then
                        MapData(X, Y).blocked = 15
                        MapData(X + 1, Y).blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Faltaba bloqueos al grafico " & MapData(X, Y).Graphic( _
                                3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: FALTA bloqueos al grafico " & MapData(X, Y).Graphic( _
                                3).grhindex & "."

                    End If

                End If

            End If

            'Arboles x,y y x+1,y
            'Arboles x,y y x-1,y
            If MapData(X, Y).Graphic(3).grhindex = 1888 Or MapData(X, Y).Graphic(3).grhindex = 19490 Or MapData(X, Y).Graphic(3).grhindex = 19492 Then
                If Not FrmRender.IsBlock(X, Y) Or MapData(X - 1, Y).blocked = 0 Then
                    If FrmRender.chkArboles.value = 1 Then
                        MapData(X, Y).blocked = 15
                        MapData(X - 1, Y).blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Faltaba bloqueos al grafico " & MapData(X, Y).Graphic( _
                                3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: FALTA bloqueos al grafico " & MapData(X, Y).Graphic( _
                                3).grhindex & "."

                    End If

                End If

            End If

            '******************************************************************************************
            ' Tronco de rbol con con doble Bloqueo X,Y X-1,Y
            '******************************************************************************************
            If X >= 14 And X < 87 And Y >= 11 And Y <= 90 Then
                If MapData(X, Y).Graphic(3).grhindex = 12579 Or MapData(X, Y).Graphic(3).grhindex = 12395 Then

                    Dim needsUpdate As Boolean

                    needsUpdate = ((MapData(X, Y).blocked And 2) = 0) Or ((MapData(X - 1, Y).blocked And 8) = 0)

                    If Not FrmRender.IsBlock(X, Y) Or Not FrmRender.IsBlock(X - 1, Y) Then needsUpdate = True
                    If FrmRender.chkArboles.value = 1 Then
                        If needsUpdate Then
                            MapData(X, Y).blocked = MapData(X, Y).blocked Or 2
                            MapData(X - 1, Y).blocked = MapData(X - 1, Y).blocked Or 8
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicin del rbol: " & X & ", " & Y & " :::: Faltaba un bloq :" & MapData(X, Y).Graphic(3).grhindex

                        End If

                    Else

                        If needsUpdate Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicin del rbol: " & X & ", " & Y & " :::: Falta un bloq " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

            '*******************************************************************************************************
            ' Objetos para bloquear en el X,Y lugar
            '*******************************************************************************************************
            If MapData(X, Y).objInfo.objindex Then
                If ObjData(MapData(X, Y).objInfo.objindex).objType = 4 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                        If Not FrmRender.IsBlock(X, Y) And Not ((MapData(X, Y).blocked And 1) <> 0) Then
                            If FrmRender.chkArboles.value = 1 Then
                                MapData(X, Y).blocked = 15
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic( _
                                        3).grhindex&; " ya fue puesto."
                            Else
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: FALTA Bloqueo " & MapData(X, Y).Graphic(3).grhindex

                            End If

                        End If

                    End If

                End If

            End If

            'Arbol en su lugar
            '*******************************************************************************************************
            ' Objetos para bloquear en el X,Y Agregar en BloqGrafXY.ini
            '*******************************************************************************************************
            If IndexOf(validGrhIndexDoble, MapData(X, Y).Graphic(3).grhindex) > -1 And MapData(X, Y).Graphic(3).grhindex <> 0 Then
                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                    If Not FrmRender.IsBlock(X, Y) And Not ((MapData(X, Y).blocked And 1) <> 0) Then
                        If FrmRender.chkArboles.value = 1 Then
                            MapData(X, Y).blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion Sin Bloq : " & X & ", " & Y & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic(3).grhindex _
                                    & " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion Sin Bloq : " & X & ", " & Y & " :::: FALTA Bloqueo " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

            '*******************************************************************************************
            'Tiles sin bloquear
            '*******************************************************************************************
            If Not FrmRender.IsBlock(X, Y) Then
                If FrmRender.IsBlock(X - 1, Y) And FrmRender.IsBlock(X + 1, Y) And FrmRender.IsBlock(X, Y + 1) And FrmRender.IsBlock(X, Y - 1) Then
                    If chkBloqueosSin.value = 1 Then
                        MapData(X, Y).blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: Fue bloqueado el title sin acceso se Bloqueo ."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: Falta Bloqueo."

                    End If

                End If

            End If

            '*************************************************************************************************
            'NPCS Sin Body
            '*************************************************************************************************
            If FrmRender.chkNPCsSin.value = 1 Then
                If MapData(X, Y).npcIndex Then
                    If NpcData(MapData(X, Y).npcIndex).body = 0 Then
                        Call EraseChar(MapData(X, Y).charIndex)
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: NPC BODY 0 "; MapData(X, Y).npcIndex & " se borro."

                    End If

                Else

                    If BodyData(NpcData(MapData(X, Y).npcIndex).body).Walk(1).grhindex = 0 Then

                        '                        Call EraseChar(MapData(X, y).CharIndex)
                        '                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & y & " :::: NPC BODY SIN GRH "; MapData(X, y).NPCIndex
                    End If

                End If

            End If

            '************************************************************************************
            'Prueba de arboles que aparecen de golpe SUBO UN LUGAR
            '************************************************************************************
            ' subo 2 lugares el arbol o lo borro si no puedo
            If MapData(X, Y).objInfo.objindex Then
                If ObjData(MapData(X, Y).objInfo.objindex).objType = 4 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y = 21 Then
                        If chkGraficosDe.value = 1 And chkSoloMapa.value = 1 Then
                            If (MapData(X, Y - 1).objInfo.objindex = 0 And MapData(X, Y - 2).objInfo.objindex = 0 And Not MapData(X, Y - 1).blocked > 0 And Not MapData(X, Y - _
                                    2).blocked > 0 And Not MapData(X - 1, Y - 2).blocked > 0 And Not MapData(X + 1, Y - 2).blocked > 0) Then
                                MapData(X, Y - 2).objInfo.objindex = MapData(X, Y).objInfo.objindex
                                MapData(X, Y - 2).blocked = 15
                                MapData(X, Y).blocked = 0
                                MapData(X, Y).objInfo.objindex = 0
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Subo el Arbol para que no desaparesca " & MapData( _
                                        X, Y).objInfo.objindex
                                MapInfo.Changed = 1
                            Else
                                MapData(X, Y).blocked = 0
                                MapData(X, Y).objInfo.objindex = 0
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Borro el Arbol para que no desaparesca " & _
                                        MapData(X, Y).objInfo.objindex

                            End If

                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & _
                                    " :::: Mover o borrar este Arbol desaparece al cambiar de mapa, Arbol = " & MapData(X, Y).objInfo.objindex

                        End If

                    End If

                End If

            End If

            If MapData(X, Y).objInfo.objindex Then
                If ObjData(MapData(X, Y).objInfo.objindex).objType = 4 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y = 22 Then
                        If chkGraficosDe.value = 1 And chkSoloMapa.value = 1 Then
                            If (MapData(X, Y - 1).objInfo.objindex = 0 And MapData(X, Y - 2).objInfo.objindex = 0 And Not MapData(X, Y - 1).blocked > 0 And Not MapData(X, Y - _
                                    2).blocked > 0 And Not MapData(X + 1, Y - 1).blocked > 0 And Not MapData(X - 1, Y - 2).blocked > 0) Then
                                MapData(X, Y - 2).objInfo.objindex = MapData(X, Y).objInfo.objindex
                                MapData(X, Y - 2).blocked = 15
                                MapData(X, Y).blocked = 0
                                MapData(X, Y).objInfo.objindex = 0
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: subo el Arbol para que no desaparesca " & MapData( _
                                        X, Y).objInfo.objindex
                                MapInfo.Changed = 1
                            Else
                                MapData(X, Y).blocked = 0
                                MapData(X, Y).objInfo.objindex = 0
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Borro el Arbol para que no desaparesca " & _
                                        MapData(X, Y).objInfo.objindex

                            End If

                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & _
                                    " :::: Mover o borrar este Arbol desaparece al cambiar de mapa, Arbol = " & MapData(X, Y).objInfo.objindex

                        End If

                    End If

                End If

            End If

            If MapData(X, Y).objInfo.objindex Then
                If ObjData(MapData(X, Y).objInfo.objindex).objType = 4 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And (Y >= 23 And Y <= 26) Then
                        If chkGraficosDe.value = 1 And chkSoloMapa.value = 1 Then
                            If (MapData(X, Y + 1).objInfo.objindex = 0 And MapData(X, Y + 2).objInfo.objindex = 0 And MapData(X, Y + 3).objInfo.objindex = 0 And Not MapData(X, Y _
                                    + 1).blocked > 0 And Not MapData(X, Y + 2).blocked > 0 And Not MapData(X, Y + 3).blocked > 0 And Not MapData(X - 1, Y + 3).blocked > 0 And _
                                    Not MapData(X + 1, Y + 3).blocked > 0) Then
                                MapData(X, Y + 3).objInfo.objindex = MapData(X, Y).objInfo.objindex
                                MapData(X, Y + 3).blocked = 15
                                MapData(X, Y).blocked = 0
                                MapData(X, Y).objInfo.objindex = 0
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Bajo el Arbol para que no desaparesca " & MapData( _
                                        X, Y).objInfo.objindex
                                MapInfo.Changed = 1
                            Else
                                MapData(X, Y).blocked = 0
                                MapData(X, Y).objInfo.objindex = 0
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Borro el Arbol para que no desaparesca " & _
                                        MapData(X, Y).objInfo.objindex

                            End If

                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & _
                                    " :::: Mover o borrar este Arbol desaparece al cambiar de mapa, Arbol = " & MapData(X, Y).objInfo.objindex

                        End If

                    End If

                End If

            End If

            '******************************************************************************************
            ' Arbol en Agua
            '******************************************************************************************
            If MapData(X, Y).objInfo.objindex Then
                If (ObjData(MapData(X, Y).objInfo.objindex).objType = 4 And (MapData(X, Y).Graphic(1).grhindex >= 1505 And MapData(X, Y).Graphic(1).grhindex <= 1520) And MapData( _
                        X, Y).Graphic(2).grhindex = 0) Then
                    If FrmRender.chkArboles.value = 1 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Arbol en el agua lo saco :" & MapData(X, Y).objInfo.objindex
                        MapData(X, Y).blocked = 0
                        MapData(X, Y).objInfo.objindex = 0
                        MapInfo.Changed = 1
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Arbol en el agua " & MapData(X, Y).objInfo.objindex

                    End If

                End If

            End If

            '***********************************************************************************************************************************
            'Arbol en su lugar solo grafico para mover estan en BloqArbolMoverXY
            '***********************************************************************************************************************************
            If IndexOf(validGrhIndexCuatro, MapData(X, Y).Graphic(3).grhindex) > -1 And MapData(X, Y).Graphic(3).grhindex <> 0 Then
                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                    If Not FrmRender.IsBlock(X, Y) Then
                        If FrmRender.chkArboles.value = 1 Then
                            MapData(X, Y).blocked = 15
                            MapInfo.Changed = 1
                            'espejar
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic( _
                                    3).grhindex&; " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: FALTA Bloqueo " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

                '**********************************************************
                'Arbol en zona de desaparecer
                '**********************************************************
                MapSup = 0
                Call VerMapaArriba

                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And (Y = 21 Or Y = 22) Then
                    If (chkGraficosDe.value = 1 And chkSoloMapa.value = 1 And MapSup = 1) Then
                        If (MapData(X, Y - 2).Graphic(3).grhindex = 0 And Not MapData(X, Y - 1).blocked > 0 And Not MapData(X, Y - 2).blocked > 0 And Not MapData(X - 1, Y - _
                                2).blocked > 0 And Not MapData(X + 1, Y - 2).blocked > 0) And Not (MapData(X, Y).Graphic(1).grhindex >= 1505 And MapData(X, Y).Graphic( _
                                1).grhindex <= 1520) Then
                            MapData(X, Y - 2).Graphic(3).grhindex = MapData(X, Y).Graphic(3).grhindex
                            MapData(X, Y - 2).blocked = 15
                            MapData(X, Y).blocked = 0
                            MapData(X, Y).Graphic(3).grhindex = 0
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Subo el Arbol para que no desaparesca " & MapData(X, _
                                    Y).Graphic(3).grhindex
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).blocked = 0
                            MapData(X, Y).Graphic(3).grhindex = 0
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Borro el Arbol para que no desaparesca " & MapData(X, _
                                    Y).Graphic(3).grhindex

                        End If

                    Else

                        If MapSup = 1 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & _
                                    " :::: Mover o borrar este Arbol desaparece al cambiar de mapa, Arbol = " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

                MapSup = 0
                Call VerMapaArriba

                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And (Y >= 23 And Y <= 26) Then
                    If (chkGraficosDe.value = 1 And chkSoloMapa.value = 1 And MapSup = 1) Then
                        If (MapData(X, Y + 1).Graphic(3).grhindex = 0 And MapData(X, Y + 2).Graphic(3).grhindex = 0 And MapData(X, Y + 3).Graphic(3).grhindex = 0 And Not MapData( _
                                X, Y + 1).blocked > 0 And Not MapData(X, Y + 2).blocked > 0 And Not MapData(X, Y + 3).blocked > 0 And Not MapData(X - 1, Y + 3).blocked > 0 And _
                                Not MapData(X + 1, Y + 3).blocked > 0 And Not (MapData(X, Y).Graphic(1).grhindex >= 1505 And MapData(X, Y).Graphic(1).grhindex <= 1520)) Then
                            MapData(X, Y + 3).Graphic(3).grhindex = MapData(X, Y).Graphic(3).grhindex
                            MapData(X, Y + 3).blocked = 15
                            MapData(X, Y).blocked = 0
                            MapData(X, Y).Graphic(3).grhindex = 0
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Bajo el Arbol para que no desaparesca " & MapData(X, _
                                    Y).Graphic(3).grhindex
                            MapInfo.Changed = 1
                        Else
                            MapData(X, Y).blocked = 0
                            MapData(X, Y).Graphic(3).grhindex = 0
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & " :::: Borro el Arbol para que no desaparesca " & MapData(X, _
                                    Y).Graphic(3).grhindex

                        End If

                    Else

                        If MapSup = 1 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & Y & _
                                    " :::: Mover o borrar este Arbol desaparece al cambiar de mapa, Arbol = " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

            '************************************************************************************
            'Flores y plantas bloq parcial en X,Y y X,Y+1
            '************************************************************************************
            If (MapData(X, Y).Graphic(3).grhindex >= 5298 And MapData(X, Y).Graphic(3).grhindex <= 5304) Or (MapData(X, Y).Graphic(3).grhindex >= 14399 And MapData(X, Y).Graphic( _
                    3).grhindex <= 14401) Or MapData(X, Y).Graphic(3).grhindex = 14407 Or MapData(X, Y).Graphic(3).grhindex = 14430 Or MapData(X, Y).Graphic(3).grhindex = 14431 _
                    Or MapData(X, Y).Graphic(3).grhindex = 4459 Or MapData(X, Y).Graphic(3).grhindex = 4705 Or MapData(X, Y).Graphic(3).grhindex = 5204 Or MapData(X, Y).Graphic( _
                    3).grhindex = 4704 Or MapData(X, Y).Graphic(3).grhindex = 12526 Or MapData(X, Y).Graphic(3).grhindex = 4703 Or MapData(X, Y).Graphic(3).grhindex = 4693 Or _
                    MapData(X, Y).Graphic(3).grhindex = 643 Or MapData(X, Y).Graphic(3).grhindex = 18526 Or MapData(X, Y).Graphic(3).grhindex = 548 Or MapData(X, Y).Graphic( _
                    3).grhindex = 4179 Then
                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                    Call FloresPlantas(X, Y)

                End If

            End If

            iz = 0
            de = 0
            ar = 0
            ab = 0
        Next
    Next

    '///////////////////////////////////////////////////////////////////////////////////////////////
    '
    If Not FrmMain.MapPest(5).visible Then
        SaveAllErrores.Enabled = False
        Call CerrarArchivoErrores
        Call MostrarTareaFinalizadaYCerrarReparador
        Exit Sub

    End If

    If MapInfo.Changed = 1 Then
        Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

    End If

    If FrmRender.chkSoloMapa.value = 0 Then
        Call FrmMain.NextMap
    Else
        modMapIO.AbrirMapa PATH_Save & FrmMain.MapPest(4).Caption & ".csm"
        FrmRender.SaveAllErrores.Enabled = False
        Call CerrarArchivoErrores
        Call MostrarTareaFinalizadaYCerrarReparador
        Exit Sub

    End If

End Sub '

Public Sub ListadoNpcs_Timer()

    Dim X        As Integer, Y As Integer

    Dim BordeX   As Integer, BordeY As Integer

    Dim npcIndex As Integer

    ' Iterar sobre el mapa excluyendo bordes (si BordeX/Y > 0 en algun momento)
    For Y = YMinMapSize + BordeY To YMaxMapSize - BordeY
        For X = XMinMapSize + BordeX To XMaxMapSize - BordeX
            npcIndex = MapData(X, Y).npcIndex

            If npcIndex > 0 Then
                If npcIndex <= UBound(NpcData) Then
                    Print #handle, FrmMain.MapPest(4).Caption & ";" & FrmMain.txtnamemapa.Text & ";Posicion;" & X & "," & Y & ";NPC Nro;" & npcIndex & ";Nombre;" & NpcData( _
                            npcIndex).name
                Else
                    Print #handle, FrmMain.MapPest(4).Caption & ";" & FrmMain.txtnamemapa.Text & ";Posicion;" & X & "," & Y & ";NPC Nro invalido:" & npcIndex

                End If

            End If

        Next
    Next
    ' Separador
    Print #handle, FrmMain.MapPest(4).Caption & " :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::"

    ' Cierre del proceso si no se requiere mas
    If Not FrmMain.MapPest(5).visible Then
        ListadoNPCs.Enabled = False
        Close #handle
        Call MostrarTareaFinalizadaYCerrarReparador
        Exit Sub

    End If

    ' Guardar mapa si fue modificado
    If MapInfo.Changed = 1 Then
        Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

    End If

    ' Ir al siguiente mapa
    Call FrmMain.NextMap

End Sub

Public Sub SaveallMapaFix_Timer()

    '<EhHeader>
    On Error Resume Next

    '</EhHeader>
    Dim X As Integer, Y As Integer, BordeX As Integer, BordeY As Integer

    If OptInformarSonidos.value = True Then
        If FrmMain.TxtWav.Text <> "" Then
            Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa tiene Sonido ambiente y es wav " & FrmMain.TxtWav.Text

        End If

        If FrmMain.TxtMp3.Text <> "0" Then
            Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa tiene Sonido y es el mp3 " & FrmMain.TxtMp3.Text

        End If

        If FrmMain.TxtMidi.Text <> "0" Then
            Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa tiene midi y es mid  " & FrmMain.TxtMidi.Text

        End If

    End If

    '   Sotanos
    '    If FrmMain.Label16.Caption >= 600 And FrmMain.Label16.Caption <= 749 Then ' Sotamos
    '        Debug.Print "Es un sotano"; FrmMain.MapPest(4).Caption
    '        '  pongo luz a la arena del sotano
    '                 With MapData(40, 80).luz
    '                     .Rango = 102
    '                     .color = 16777215
    '                End With
    '
    '                With MapData(48, 80).luz
    '                     .Rango = 102
    '                     .color = 16777215
    '                End With
    '
    '                With MapData(35, 57).luz
    '                     .Rango = 106
    '                     .color = 16777215
    '                End With
    '            MapData(30, 25).NPCIndex = 692
    '            MapData(77, 25).NPCIndex = 692
    '            MapData(77, 69).NPCIndex = 692
    '            MapData(30, 69).NPCIndex = 692
    '
    '            MapData(39, 11).NPCIndex = 596
    '            MapData(86, 11).NPCIndex = 596
    '            MapData(86, 55).NPCIndex = 596
    '            MapData(40, 55).NPCIndex = 596
    '
    '            MapData(30, 36).NPCIndex = 650
    '            MapData(77, 36).NPCIndex = 650
    '            MapData(77, 80).NPCIndex = 650
    '            MapData(30, 80).NPCIndex = 650
    '           MapData(36, 75).Graphic(4).grhindex = 0
    '           MapData(59, 59).particle_Index = 303
    '           MapData(52, 50).particle_Index = 303
    '           MapData(62, 50).particle_Index = 303
    '           MapData(36, 75).Graphic(4).grhindex = 0
    '
    '           MapData(17, 21).Blocked = 15
    '           MapData(17, 22).Blocked = 15
    '           MapData(36, 75).Blocked = 4
    '
    '         ' Cambio Traslados
    '            MapData(36, 75).TileExit.Map = -1
    '            MapData(36, 75).TileExit.X = 1
    '            MapData(36, 75).TileExit.y = 1
    '
    '        MapInfo.Changed = 1
    '    End If
    '    If FrmMain.InviCata.Value = 1 Then
    '        FrmMain.InviCata.Value = 0
    '        Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Saco el Back up de mapa."
    '        MapInfo.Changed = 1
    '    End If
    '
    '    If FrmMain.Seguro = 1 Then
    '        Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Mapas Seguros donde se permite /Sum a usuarios."
    '    End If
    Call AplicarReemplazoNPCSotanosEnMapa(handle)
    Call AplicarMoverNPCSotanosEnMapa(handle)

    If OptVerError.value = True Then
        If FrmMain.txtnamemapa.Text = "" Then
            Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa no tiene Nombre."

        End If

        If (FrmMain.txtMapZona.Text = "CAMPO" And FrmMain.txtMapTerreno.Text = "BOSQUE") And FrmMain.check1.value = 0 Then
            Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa es Campo de Bosque y no llueve?"

            If FrmMain.check1.value = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Deberia tener luz Climatica?"

            End If

        End If

        If (FrmMain.txtMapZona.Text = "CAMPO" And FrmMain.txtMapTerreno.Text = "NIEVE") And FrmMain.Check2.value = 0 Then
            Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa es Campo con Nieve y no cae Nieve?"

        End If

        If FrmMain.txtMapZona.Text = "DUNGEON" And FrmMain.check1.value = 1 Then
            Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa es dungueon y llueve"

        End If

        If FrmMain.lvlMax > 0 Then
            If FrmMain.OutMap = 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Nivel Maximo = " & FrmMain.lvlMax & " y no tiene Mapa de salida."

            End If

        End If

        If FrmMain.lvlMax > 0 Then
            If FrmMain.OutMap <> 0 Then
                If FrmMain.OutX.Text < XMinMapSize + (BordeX + 2) Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Salida por Nivel Maximo al mapa" & FrmMain.OutMap.Text & " pero X esta fuera de rango"

                End If

                If FrmMain.OutX.Text > XMaxMapSize - (BordeX + 2) Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Salida por Nivel Maximo al mapa" & FrmMain.OutMap.Text & " pero X esta fuera de rango"

                End If

                If FrmMain.OutY.Text < YMinMapSize + (BordeY + 2) Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Salida por Nivel Maximo al mapa" & FrmMain.OutMap.Text & " pero Y esta fuera de rango"

                End If

                If FrmMain.OutY.Text > YMaxMapSize - (BordeY + 2) Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Salida por Nivel Maximo al mapa" & FrmMain.OutMap.Text & " pero Y esta fuera de rango"

                End If

            End If

        End If

    End If

    If Not FrmMain.MapPest(5).visible Then
        SaveallMapaFix.Enabled = False
        Call CerrarArchivoErrores
        Call MostrarTareaFinalizadaYCerrarReparador
        Exit Sub

    End If

    If MapInfo.Changed = 1 Then
        Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

    End If

    If chkSoloMapa.value = 0 Then
        Call FrmMain.NextMap
    Else
        modMapIO.AbrirMapa PATH_Save & FrmMain.MapPest(4).Caption & ".csm"
        SaveallMapaFix.Enabled = False
        Call CerrarArchivoErrores
        Call MostrarTareaFinalizadaYCerrarReparador
        Exit Sub

    End If

End Sub

' VB6/encoding-safe: usar nombre ASCII para evitar problemas con ± en distintos codepages.
Public Sub HogarLena(ByVal X As Integer, ByVal Y As Integer, ByVal grafico As Long, ByVal part As Long)

        '*********************************************************************
        'Hogar a lenia de casas grh 2407,2408 by ReyarB
        '*********************************************************************
100     If ((MapData(X, Y).Graphic(3).grhindex = 2407 Or MapData(X, Y).Graphic(3).grhindex = 2408) And MapData(X, Y).trigger < 50) Then
102         If FrmRender.chkCasas.value = 1 Then
104             If MapData(X, Y).particle_Index <> 250 Then
106                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Particula: " & X & ", " & Y & " :::: Se puso la Particula = 250"
108                 MapData(X, Y).particle_Index = 250
110                 MapInfo.Changed = 1

                End If

112             If MapData(X, Y - 4).particle_Index <> 180 Then
114                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Particula: " & X & ", " & Y - 4 & " :::: Se puso la Particula = 180"
116                 MapData(X, Y - 4).particle_Index = 180
118                 MapInfo.Changed = 1

                End If

            Else

120             If MapData(X, Y).particle_Index <> 250 Then
122                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Particula: " & X & ", " & Y & " :::: FALTA la Particula = 250"

                End If

124             If MapData(X, Y - 4).particle_Index <> 180 Then
126                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Particula: " & X & ", " & Y - 4 & " :::: FALTA la Particula = 180"
128                 MapData(X, Y - 4).particle_Index = 180

                End If

            End If

        End If

End Sub

Public Sub VerMapaArriba()

        Dim xmap As Integer

        Dim ymap As Integer

100     ymap = 10

102     For xmap = (14) To (87)

104         If MapData(xmap, ymap).TileExit.Map > 0 Then
106             MapSup = 1
                Exit For
            Else

                'Debug.Print "NO hay traslados"
            End If

        Next

End Sub

Private Sub Puertatipo2(ByVal X As Integer, ByVal Y As Integer, ByVal ObjetoType As Integer, ByVal SuptipoObj As Integer)

        '*********************************************************************************************************
        ' Falta la IA
        '*********************************************************************************************************
100     If ObjData(MapData(X, Y).objInfo.objindex).objType = 6 And ObjData(MapData(X, Y).objInfo.objindex).Subtipo = 2 Then
102         If X > (XMinMapSize) And X < (XMaxMapSize) And Y > (YMinMapSize) And Y < (YMaxMapSize) Then
104             If Not FrmRender.IsBlock(X + 2, Y - 1) And Not ((MapData(X + 2, Y - 1).blocked And 1) <> 0 And (MapData(X + 2, Y + 2).blocked And 4) <> 0) Then
106                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 2 & ", " & Y - 1 & " :::: FALTA BLOQUEO TOTAL"

                End If

108             If Not FrmRender.IsBlock(X - 2, Y - 1) And Not ((MapData(X - 2, Y - 1).blocked And 1) <> 0 And (MapData(X - 2, Y + 2).blocked And 4) <> 0) Then
110                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 2 & ", " & Y - 1 & " :::: FALTA BLOQUEO TOTAL"

                End If

112             If ObjData(MapData(X, Y).objInfo.objindex).Cerrada = 1 Then
114                 If (MapData(X - 1, Y - 1).blocked And 1) = 0 Then
116                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y - 1 & " :::: FALTA BLOQUEO PARCIAL"

                    End If

118                 If (MapData(X, Y - 1).blocked And 1) = 0 Then
120                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y - 1 & " :::: FALTA BLOQUEO PARCIAL"

                    End If

122                 If (MapData(X + 1, Y - 1).blocked And 1) = 0 Then
124                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y - 1 & " :::: FALTA BLOQUEO PARCIAL"

                    End If

126                 If (MapData(X - 1, Y).blocked And 4) = 0 Then
128                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                    End If

130                 If (MapData(X, Y).blocked And 4) = 0 Then
132                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                    End If

134                 If (MapData(X + 1, Y).blocked And 4) = 0 Then
136                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                    End If

                Else

138                 If (MapData(X, Y - 1).blocked And 1) <> 0 Then
140                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y - 1 & " :::: HAY BLOQUEO PARCIAL"

                    End If

142                 If (MapData(X - 1, Y - 1).blocked And 1) <> 0 Then
144                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y - 1 & " :::: HAY BLOQUEO PARCIAL"

                    End If

146                 If (MapData(X - 1, Y).blocked And 4) <> 0 Then
148                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X - 1 & ", " & Y & " :::: HAY BLOQUEO PARCIAL"

                    End If

150                 If (MapData(X + 1, Y - 1).blocked And 1) <> 0 Then
152                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y - 1 & " :::: FALTA BLOQUEO PARCIAL"

                    End If

154                 If (MapData(X + 1, Y).blocked And 4) <> 0 Then
156                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X + 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                    End If

158                 If (MapData(X, Y).blocked And 4) <> 0 Then
160                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: HAY BLOQUEO PARCIAL"

                    End If

                End If

            End If

        End If

End Sub

Private Sub FloresPlantas(ByVal X As Integer, ByVal Y As Integer)

        Dim desiredBlock As Integer
        Dim currentBlock As Integer
        Dim mergedBlock  As Integer

100     If FrmRender.chkArboles.value = 1 Then
102         iz = 0

104         If FrmRender.IsNorte(X, Y - 1) Then iz = iz + Norte
106         If FrmRender.IsEste(X + 1, Y) Then iz = iz + Este
108         If FrmRender.IsOeste(X - 1, Y) Then iz = iz + Oeste
110         desiredBlock = 1 Or iz
112         currentBlock = MapData(X, Y).blocked And &HF
114         mergedBlock = currentBlock Or desiredBlock
116         If currentBlock <> mergedBlock Then
118             MapData(X, Y).blocked = mergedBlock
120             MapInfo.Changed = 1
122             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Grafico: " & X & ", " & Y & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic(3).grhindex & _
                        " ya fue puesto."

            End If

124         iz = 0

126         If FrmRender.IsSur(X, Y + 2) Then iz = iz + Sur
128         If FrmRender.IsOeste(X - 1, Y + 1) Then iz = iz + Oeste
130         If FrmRender.IsEste(X + 1, Y + 1) Then iz = iz + Este
132         desiredBlock = 4 Or iz
134         currentBlock = MapData(X, Y + 1).blocked And &HF
136         mergedBlock = currentBlock Or desiredBlock
138         If currentBlock <> mergedBlock Then
140             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Grafico: " & X & ", " & Y + 1 & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic(3).grhindex & _
                        " ya fue puesto."
142             MapData(X, Y + 1).blocked = mergedBlock
144             MapInfo.Changed = 1

            End If

        Else
146         iz = 0

148         If FrmRender.IsNorte(X, Y - 1) Then iz = iz + Norte
150         If FrmRender.IsEste(X + 1, Y) Then iz = iz + Este
152         If FrmRender.IsOeste(X - 1, Y) Then iz = iz + Oeste
154         desiredBlock = 1 Or iz
156         If ((MapData(X, Y).blocked And &HF) And desiredBlock) <> desiredBlock Then
158             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Grafico: " & X & ", " & Y & " :::: Falta Bloqueo " & MapData(X, Y).Graphic(3).grhindex

            End If

160         iz = 0

162         If FrmRender.IsSur(X, Y + 2) Then iz = iz + Sur
164         If FrmRender.IsOeste(X - 1, Y + 1) Then iz = iz + Oeste
166         If FrmRender.IsEste(X + 1, Y + 1) Then iz = iz + Este
168         desiredBlock = 4 Or iz
170         If ((MapData(X, Y + 1).blocked And &HF) And desiredBlock) <> desiredBlock Then
172             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Grafico: " & X & ", " & Y + 1 & " :::: Falta Bloqueo " & MapData(X, Y).Graphic(3).grhindex

            End If

        End If

End Sub

Private Sub NPCsBordes(ByVal X As Integer, ByVal Y As Integer) 'Mapa completo

100     For Y = YMinMapSize To YMaxMapSize
102         For X = XMinMapSize To XMaxMapSize

                '                If MapData(X, y).Graphic(2).grhindex = 7287 Or MapData(X, y).Graphic(2).grhindex = 7288 Or MapData(X, y).Graphic(2).grhindex = 7289 Then
                '                    MapData(X, y).Graphic(2).grhindex = 0
                '                    MapInfo.Changed = 1
                '                End If
                '           **********************************************************************
                '             pongo grafico doble a arboles
                '            If MapData(X, y).OBJInfo.objindex Then
                '                If (ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 And (MapData(X, y).Graphic(3).grhindex = 0)) Then
                '                    If  frmrender.chkArboles.Value = 1 Then
                '                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & y & " :::: Arbol con doble Grafico :" & MapData(X, y).Graphic(3).grhindex
                '                        MapData(X, y).Graphic(3).grhindex = MapData(X, y).ObjGrh.grhindex
                '                        MapInfo.Changed = 1
                '                    Else
                '                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Arbol: " & X & ", " & y & " :::: Arbol Falta el doble Grafico " & MapData(X, y).Graphic(3).grhindex
                '
                '                    End If
                '                End If
                '            End If
                '            ********************************************************************
                'Remplaso Bloques  4*4
104             If FrmRender.chkRemplazobloqdegrh.value = 1 Then

                    Dim igraf            As Integer

                    Dim PrimerGraficoOLD As Long

                    Dim PrimerGraficoNEW As Long

106                 PrimerGraficoOLD = txtPrimergrh.Text
108                 PrimerGraficoNEW = Primergrhnuevo

110                 For igraf = 0 To 15

112                     If MapData(X, Y).Graphic(1).grhindex = (PrimerGraficoOLD + igraf) Then
114                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion camino : " & X & ", " & Y & " ; " & MapData(X, Y).Graphic(1).grhindex
                            '116                         Debug.Print igraf
116                         MapData(X, Y).Graphic(1).grhindex = 0
118                         MapData(X, Y).Graphic(3).grhindex = (PrimerGraficoNEW + igraf)
120                         MapInfo.Changed = 1

                        End If

122                 Next igraf

                End If

                ' ** Quitar NPCs, Objetos y Translados en los Bordes Exteriores
124             If (X < 12 Or X > 88 Or Y < 10 Or Y > 91) Then

                    '128                 If FrmRender.chkQuitarNPCs.Value = 1 Then
                    'Quitar NPCs
126                 If MapData(X, Y).npcIndex > 0 Then
128                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del NPC: " & X & ", " & Y & " :::: Saco el NPC fuera del Mapa." & MapData(X, Y).npcIndex
130                     EraseChar MapData(X, Y).charIndex
132                     MapData(X, Y).npcIndex = 0
134                     MapInfo.Changed = 1

                    End If

                    ' Quitar Objetos
                    '                MapData(X, Y).OBJInfo.objindex = 0
                    '                MapData(X, Y).OBJInfo.Amount = 0
                    '                MapData(X, Y).ObjGrh.grhindex = 0
                    ' Quitar Translado
136                 If MapData(X, Y).TileExit.Map > 0 Then
138                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del transaldo fuera del mapa: " & X & ", " & Y & " :::: Translado a :" & MapData(X, _
                                Y).TileExit.Map & ", " & MapData(X, Y).TileExit.X & ", " & MapData(X, Y).TileExit.Y & " Eliminado"
140                     MapData(X, Y).TileExit.Map = 0
142                     MapData(X, Y).TileExit.X = 0
144                     MapData(X, Y).TileExit.Y = 0
146                     MapInfo.Changed = 1

                    End If

                    ' Quitar Triggers
148                 If MapData(X, Y).trigger > 0 Then
150                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del fuera del mapa: " & X & ", " & Y & " :::: Trigger's :" & MapData(X, Y).trigger & " Eliminado"
152                     MapData(X, Y).trigger = 0
154                     MapInfo.Changed = 1

                    End If

                    '                    Else
                    '160                     If MapData(X, y).NPCIndex > 0 Then
                    '162                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del NPC: " & X + 1 & ", " & y & " :::: NPC fuera del Mapa." & MapData(X, y).NPCIndex
                    '
                    '                        End If
                    '
                    '164                     If MapData(X, y).TileExit.Map > 0 Then
                    '166                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del transaldo fuera del mapa: " & X & ", " & y & " :::: Translado a : & MapData(X, Y).TileExit.Map & ", " & MapData(X, Y).TileExit.X & ", " & MapData(X, Y).TileExit.Y"
                    '
                    '                        End If
                    '
                    '168                     If MapData(X, y).Trigger > 0 Then
                    '170                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion del Trigger fuera del mapa: " & X & ", " & y & " :::: Trigger's :" & MapData(X, y).Trigger
                    '
                    '                        End If
                    '                    End If
                End If

156         Next X
158     Next Y

End Sub

Private Sub ProcesarBloqueoGraficoEscaneado(ByVal X As Long, _
                                            ByVal Y As Long, _
                                            ByVal handle As Integer, _
                                            ByVal reparar As Boolean, _
                                            ByRef validGrhIndexTriple() As Long, _
                                            ByRef validGrhIndexDoble() As Long, _
                                            ByRef validGrhIndex() As Long)

        Dim grhindex      As Long
        Dim layerIndex    As Integer
        Dim patternFound(1 To 4) As Boolean

100     For layerIndex = 1 To 4
102         grhindex = MapData(X, Y).Graphic(layerIndex).grhindex
104         If grhindex <> 0 Then
106             patternFound(layerIndex) = AplicarPatronBloqueo(X, Y, grhindex, handle, reparar)
            End If
108     Next layerIndex

110     For layerIndex = 1 To 4
112         grhindex = MapData(X, Y).Graphic(layerIndex).grhindex
114         If grhindex <> 0 And Not patternFound(layerIndex) Then
116             Call ProcesarBloqueoLegacyEscaneado(X, Y, handle, reparar, grhindex, validGrhIndexTriple, validGrhIndexDoble, validGrhIndex)
            End If
118     Next layerIndex

End Sub

Private Sub ProcesarBloqueoLegacyEscaneado(ByVal X As Long, _
                                           ByVal Y As Long, _
                                           ByVal handle As Integer, _
                                           ByVal reparar As Boolean, _
                                           ByVal grhindex As Long, _
                                           ByRef validGrhIndexTriple() As Long, _
                                           ByRef validGrhIndexDoble() As Long, _
                                           ByRef validGrhIndex() As Long)

100     If reparar Then
102         If IndexOf(validGrhIndexTriple, grhindex) > -1 Then
104             RepararBloqueo X, Y, handle, "Triple", True, grhindex
106             RepararBloqueo X - 1, Y, handle, "Triple", False, grhindex
108             RepararBloqueo X + 1, Y, handle, "Triple", False, grhindex
110         ElseIf IndexOf(validGrhIndexDoble, grhindex) > -1 Then
112             RepararBloqueo X, Y, handle, "Doble", True, grhindex
114         ElseIf IndexOf(validGrhIndex, grhindex) > -1 Then
116             RepararBloqueo X, Y, handle, "Simple", True, grhindex
            End If
        Else
118         If IndexOf(validGrhIndexTriple, grhindex) > -1 Then
120             VerificarBloqueo X, Y, handle, "Triple", grhindex
122             VerificarBloqueo X - 1, Y, handle, "Triple", grhindex
124             VerificarBloqueo X + 1, Y, handle, "Triple", grhindex
126         ElseIf IndexOf(validGrhIndexDoble, grhindex) > -1 Then
128             VerificarBloqueo X, Y, handle, "Doble", grhindex
130         ElseIf IndexOf(validGrhIndex, grhindex) > -1 Then
132             VerificarBloqueo X, Y, handle, "Simple", grhindex
            End If
        End If

End Sub

Public Sub RepararBloqueo(ByVal X As Long, ByVal Y As Long, ByVal handle As Integer, ByVal tipo As String, ByVal mostrarGrh As Boolean, Optional ByVal grhindex As Long = 0)

100     If X < XMinMapSize Or X > XMaxMapSize Or Y < YMinMapSize Or Y > YMaxMapSize Then Exit Sub
102     If grhindex = 0 Then grhindex = MapData(X, Y).Graphic(3).grhindex

104     If MapData(X, Y).blocked <> 15 Then
106         MapData(X, Y).blocked = 15
108         MapInfo.Changed = 1
110         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: Se coloca bloqueo" & IIf(mostrarGrh, " en el grafico " & grhindex, "")

        End If

End Sub

Public Sub VerificarBloqueo(ByVal X As Long, ByVal Y As Long, ByVal handle As Integer, ByVal tipo As String, Optional ByVal grhindex As Long = 0)

100     If X < XMinMapSize Or X > XMaxMapSize Or Y < YMinMapSize Or Y > YMaxMapSize Then Exit Sub
102     If grhindex = 0 Then grhindex = MapData(X, Y).Graphic(3).grhindex

104     If MapData(X, Y).blocked <> 15 Then
106         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posicion: " & X & ", " & Y & " :::: Falta bloqueo en el grafico " & grhindex

        End If

End Sub
