VERSION 5.00
Begin VB.Form FrmRender 
   Appearance      =   0  'Flat
   BackColor       =   &H80000016&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   12120
   ClientLeft      =   3525
   ClientTop       =   315
   ClientWidth     =   18960
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   808
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1264
   Visible         =   0   'False
   Begin VB.Timer ListadoObjetos 
      Enabled         =   0   'False
      Left            =   9960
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
      Left            =   15720
      TabIndex        =   48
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
      Left            =   15720
      TabIndex        =   47
      Top             =   8520
      Width           =   3045
   End
   Begin VB.OptionButton InfoTrasladoSotano 
      BackColor       =   &H80000016&
      Caption         =   "Informe de traslados de sotanos"
      Height          =   255
      Left            =   15840
      TabIndex        =   46
      Top             =   8160
      Width           =   2775
   End
   Begin VB.OptionButton InfoClaves 
      BackColor       =   &H80000016&
      Caption         =   "Inforrme de Claves de llaves"
      Height          =   255
      Left            =   15840
      TabIndex        =   45
      Top             =   7680
      Width           =   2655
   End
   Begin VB.CheckBox chkDesdeActual 
      BackColor       =   &H80000016&
      Caption         =   "Desde actual"
      Height          =   255
      Left            =   15720
      TabIndex        =   44
      Top             =   5040
      Width           =   2175
   End
   Begin VB.OptionButton OptVerError 
      BackColor       =   &H80000016&
      Caption         =   "Ver error en Info de mapas"
      Height          =   255
      Left            =   15720
      TabIndex        =   43
      Top             =   3240
      Width           =   3015
   End
   Begin VB.OptionButton OptInformarSonidos 
      BackColor       =   &H80000016&
      Caption         =   "Informar Sonidos de los mapas"
      Height          =   255
      Left            =   15720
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
      Left            =   15720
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
      Left            =   15720
      TabIndex        =   21
      Top             =   4680
      Width           =   2055
   End
   Begin VB.OptionButton OptMapasMundo 
      BackColor       =   &H80000016&
      Caption         =   "Mapas Grandes"
      Height          =   255
      Left            =   15720
      TabIndex        =   20
      Top             =   4320
      Width           =   1575
   End
   Begin VB.OptionButton OptMinimapasWE 
      BackColor       =   &H80000016&
      Caption         =   "Mapa Mundo WE"
      Height          =   255
      Left            =   15720
      TabIndex        =   19
      Top             =   3960
      Value           =   -1  'True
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
      Left            =   15720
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
      Left            =   15720
      TabIndex        =   13
      Top             =   960
      Width           =   3045
   End
   Begin VB.CheckBox chkCasas 
      BackColor       =   &H80000016&
      Caption         =   "Cabañas New"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   1080
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.CheckBox chkFaroles 
      BackColor       =   &H80000016&
      Caption         =   "Faroles y particulas - Hogar a leña de Comercios"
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
      Height          =   360
      Left            =   15720
      TabIndex        =   4
      Top             =   480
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
      Left            =   15720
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
      Left            =   15720
      TabIndex        =   2
      Top             =   6000
      Width           =   3045
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "Render"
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
      Left            =   15720
      TabIndex        =   1
      Top             =   6480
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
      Height          =   360
      Left            =   15720
      TabIndex        =   0
      Top             =   6960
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
      Height          =   11520
      Left            =   120
      ScaleHeight     =   768
      ScaleMode       =   0  'User
      ScaleWidth      =   840.205
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   480
      Width           =   15360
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
' Función BitBlt para copiar la imagen del control en un picturebox
Private Declare Function BitBlt _
                Lib "gdi32" (ByVal hDestDC As Long, _
                             ByVal X As Long, _
                             ByVal y As Long, _
                             ByVal nWidth As Long, _
                             ByVal nHeight As Long, _
                             ByVal hSrcDC As Long, _
                             ByVal xSrc As Long, _
                             ByVal ySrc As Long, _
                             ByVal dwRop As Long) As Long
' Recupera la imagen del área del control
Private Declare Function GetWindowDC Lib "user32" (ByVal hWnd As Long) As Long
Dim handle As Integer
Dim iz     As Integer
Dim de     As Integer
Dim ar     As Integer
Dim ab     As Integer
Dim Norte  As Integer
Dim Sur    As Integer
Dim Este   As Integer
Dim Oeste  As Integer
Dim MapSup
Private Declare Function GetPrivateProfileString _
                Lib "kernel32" _
                Alias "GetPrivateProfileStringA" (ByVal lpAppName As String, _
                                                  ByVal lpKeyName As Any, _
                                                  ByVal lpDefault As String, _
                                                  ByVal lpReturnedString As String, _
                                                  ByVal nSize As Long, _
                                                  ByVal lpFileName As String) As Long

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
106     returnedString = Space$(4096) ' Tamaño máximo esperado del valor
108     GetPrivateProfileString sectionName, keyName, defaultValue, returnedString, Len(returnedString), iniFilePath
110     returnedString = Left$(returnedString, InStr(returnedString, vbNullChar) - 1) ' Eliminar caracteres nulos
112     numberStrings = Split(returnedString, ",")
114     ReDim numbers(0 To UBound(numberStrings))

116     For i = 0 To UBound(numberStrings)

118         If IsNumeric(Trim(numberStrings(i))) Then
120             numbers(i) = CLng(Trim(numberStrings(i)))
            Else

                '122             Debug.Print "Valor problemático en el índice " & i & ": " & numberStrings(i)
            End If

122     Next i

124     ReadNumbersFromIni = numbers

End Function

Private Function ReadIniFile(ByVal Section As String, _
                             ByVal key As String, _
                             ByVal defaultValue As String, _
                             ByVal FileName As String) As String
        Dim ReturnValue As String * 255
        Dim Length      As Long
100     Length = GetPrivateProfileString(Section, key, defaultValue, ReturnValue, 255, FileName)

102     If Length > 0 Then
104         ReadIniFile = Left(ReturnValue, Length)
        Else
106         ReadIniFile = ""

        End If

End Function

Public Function IndexOf(arr As Variant, Value As Variant) As Long
        Dim i As Long

100     For i = LBound(arr) To UBound(arr)

102         If arr(i) = Value Then
104             IndexOf = i
                Exit Function

            End If

106     Next i

108     IndexOf = -1 ' Valor no encontrado

End Function

Private Sub chkArreglarTodo_Click()

100     If chkArreglarTodo.Value = 1 Then
102         chkGraficosDe.Value = 1
104         chkBloqueosSin.Value = 1
106         chkArboles.Value = 1
108         chkNPCsSin.Value = 1
110         chkPuertas.Value = 1
112         chkCarteles.Value = 1
114         chkFaroles.Value = 1
116         chkCasas.Value = 1
118         chkLuzFalor.Value = 1
120         chkQuitarNPCs.Value = 1
122         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
124         chkGraficosDe.Value = 0
126         chkBloqueosSin.Value = 0
128         chkArboles.Value = 0
130         chkNPCsSin.Value = 0
132         chkPuertas.Value = 0
134         chkCarteles.Value = 0
136         chkFaroles.Value = 0
138         chkCasas.Value = 0
140         chkLuzFalor.Value = 0
142         chkQuitarNPCs.Value = 0
144         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkArboles_Click()

100     If chkLuzFalor.Value = 1 Or chkBloqueosSin.Value = 1 Or chkArboles.Value = 1 Or chkNPCsSin.Value = 1 Or chkPuertas.Value = 1 Or chkCarteles.Value = 1 Or chkFaroles.Value = 1 Or chkCasas.Value = 1 Or chkSoloMapa.Value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkBloqueosSin_Click()

100     If chkLuzFalor.Value = 1 Or chkBloqueosSin.Value = 1 Or chkArboles.Value = 1 Or chkNPCsSin.Value = 1 Or chkPuertas.Value = 1 Or chkCarteles.Value = 1 Or chkFaroles.Value = 1 Or chkCasas.Value = 1 Or chkSoloMapa.Value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkCarteles_Click()

100     If chkLuzFalor.Value = 1 Or chkBloqueosSin.Value = 1 Or chkArboles.Value = 1 Or chkNPCsSin.Value = 1 Or chkPuertas.Value = 1 Or chkCarteles.Value = 1 Or chkFaroles.Value = 1 Or chkCasas.Value = 1 Or chkSoloMapa.Value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkCasas_Click()

100     If chkLuzFalor.Value = 1 Or chkBloqueosSin.Value = 1 Or chkArboles.Value = 1 Or chkNPCsSin.Value = 1 Or chkPuertas.Value = 1 Or chkCarteles.Value = 1 Or chkFaroles.Value = 1 Or chkCasas.Value = 1 Or chkSoloMapa.Value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkFaroles_Click()

100     If chkBloqueosSin.Value = 1 Or chkArboles.Value = 1 Or chkNPCsSin.Value = 1 Or chkPuertas.Value = 1 Or chkCarteles.Value = 1 Or chkFaroles.Value = 1 Or chkCasas.Value = 1 Or chkSoloMapa.Value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkLuzFalor_Click()

100     If chkLuzFalor.Value = 1 Or chkBloqueosSin.Value = 1 Or chkArboles.Value = 1 Or chkNPCsSin.Value = 1 Or chkPuertas.Value = 1 Or chkCarteles.Value = 1 Or chkFaroles.Value = 1 Or chkCasas.Value = 1 Or chkSoloMapa.Value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkNPCsSin_Click()

100     If chkLuzFalor.Value = 1 Or chkBloqueosSin.Value = 1 Or chkArboles.Value = 1 Or chkNPCsSin.Value = 1 Or chkPuertas.Value = 1 Or chkCarteles.Value = 1 Or chkFaroles.Value = 1 Or chkCasas.Value = 1 Or chkSoloMapa.Value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkPuertas_Click()

100     If chkLuzFalor.Value = 1 Or chkBloqueosSin.Value = 1 Or chkArboles.Value = 1 Or chkNPCsSin.Value = 1 Or chkPuertas.Value = 1 Or chkCarteles.Value = 1 Or chkFaroles.Value = 1 Or chkCasas.Value = 1 Or chkSoloMapa.Value = 1 Then
102         cmdBuscarErrores.Caption = "Reparar Errores"
        Else
104         cmdBuscarErrores.Caption = "Buscar Errores"

        End If

End Sub

Private Sub chkReparar_Click()

100     Select Case chkReparar

            Case 0
                'FrmRender.Height = 2900
102             FrmRender.Top = 2900
104             cmdAceptar.Visible = True
106             Command2.Visible = True
108             Command3.Visible = True
110             OptMinimapasWE.Visible = True
112             OptMapasMundo.Visible = True
114             OptMinimapas100.Visible = True
116             lblHerramienta.Visible = False
118             chkBuscarGrafico.Visible = False
120             txtBuscoGrafico.Visible = False
122             lblEn(0).Visible = False
124             lblEn(1).Visible = False
126             lblEn(2).Visible = False
128             lblEn(3).Visible = False
130             chkCapa1.Visible = False
132             chkCapa2.Visible = False
134             chkCapa3.Visible = False
136             chkCapa4.Visible = False
138             chkRemplazobloqdegrh.Visible = False
140             lblPrimerGRH.Visible = False
142             lblRemplazarPor.Visible = False
144             Primergrhnuevo.Visible = False
146             txtPrimergrh.Visible = False
148             chkBloqueosSin.Visible = False
150             chkArboles.Visible = False
152             chkQuitarNPCs.Visible = False
154             chkLuzFalor.Visible = False
156             chkNPCsSin.Visible = False
158             chkPuertas.Visible = False
160             chkCarteles.Visible = False
162             chkFaroles.Visible = False
164             chkCasas.Visible = False
166             chkGraficosDe.Visible = False
168             chkArreglarTodo.Visible = False
170             cmdBuscarErrores.Caption = "Buscar Errores"
172             cmdArbolesFix.Caption = "Informar error del mapa"
174             chkBloqueosSin.Value = False
176             chkArboles.Value = False
178             chkNPCsSin.Value = False
180             chkPuertas.Value = False
182             chkCarteles.Value = False
184             chkFaroles.Value = False
186             chkCasas.Value = False
188             chkGraficosDe.Value = 0
190             chkQuitarNPCs.Value = 0
192             chkArreglarTodo.Value = 0
194             chkBloqueosSin.Value = 0
196             chkArboles.Value = 0
198             chkLuzFalor.Value = 0
200             chkNPCsSin.Value = 0
202             chkPuertas.Value = 0
204             chkCarteles.Value = 0
206             chkFaroles.Value = 0
208             chkCasas.Value = 0
210             chkGraficosDe.Value = 0
212             cmdBuscarErrores.Caption = "Buscar Errores"

214         Case 1
                'FrmRender.Height = 2900
216             FrmRender.Top = 2900
                'FrmRender.picMap.Visible = False
218             lblHerramienta.Visible = True
220             chkBuscarGrafico.Visible = True
222             txtBuscoGrafico.Visible = True
224             lblEn(0).Visible = True
226             lblEn(1).Visible = True
228             lblEn(2).Visible = True
230             lblEn(3).Visible = True
232             chkCapa1.Visible = True
234             chkCapa2.Visible = True
236             chkCapa3.Visible = True
238             chkCapa4.Visible = True
240             chkRemplazobloqdegrh.Visible = True
242             lblPrimerGRH.Visible = True
244             lblRemplazarPor.Visible = True
246             Primergrhnuevo.Visible = True
248             txtPrimergrh.Visible = True
250             OptMinimapasWE.Visible = False
252             OptMinimapas100.Visible = False
254             OptMapasMundo.Visible = False
256             cmdAceptar.Visible = False
258             Command2.Visible = False
260             Command3.Visible = False
262             cmdBuscarErrores.Caption = "Reparar Errores"
264             cmdArbolesFix.Caption = "Informar error del mapa"
266             chkBloqueosSin.Visible = True
268             chkNPCsSin.Visible = True
270             chkPuertas.Visible = True
272             chkCarteles.Visible = True
274             chkFaroles.Visible = True
276             chkCasas.Visible = True
278             chkArreglarTodo.Visible = True
280             chkQuitarNPCs.Visible = True
282             chkGraficosDe.Visible = True
284             chkArboles.Visible = True
286             chkLuzFalor.Visible = True

        End Select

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
100     Call engine.MapCapture(False, True)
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
        ' Si da error es por que el control está dentro de un Frame _
          ya que  los Frame no tiene  dicha propiedad
102     Escala_Anterior = Control.Container.ScaleMode

104     If Err.Number = 438 Then
            ' Si el control está en un Frame, convierte la escala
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
        ' Captura el área de pantalla correspondiente al control
116     hdc = GetWindowDC(Control.hWnd)

        ' Copia esa área al picturebox
118     If ToWorldMap2 Then
            'Call BitBlt(Destino.hdc, 0 - 50, 0 - 50, Ancho - 50, Alto - 50, hdc, 0, 0, vbSrcCopy) '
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
            ' Si el control no está en un  Frame, restaura la escala del contenedor
130         Control.Container.ScaleMode = Escala_Anterior

        End If

End Sub

Private Sub cmdArbolesFix_Click()
        On Error GoTo ErrorHandler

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

        ' Definir el nombre del archivo del mapa
        Dim FileName As String

106     If chkSoloMapa.Value = 0 Then
108         FileName = PATH_Save & NameMap_Save & "1.csm"
        Else
110         FileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

        End If

        ' Comprobar si el archivo existe
112     If Not FileExist(FileName, vbArchive) Then
            ' Si el archivo no existe, mostrar un mensaje y salir
114         Unload Me
116         MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If

        ' Mover FrmRender
118     FrmRender.Top = 2900
        ' Abrir el mapa
120     Call AbrirMapa(FileName)
        ' Habilitar la opción para guardar el mapa
122     SaveallMapaFix.Enabled = True
        ' Inicializar el manejador de archivos
124     handle = FreeFile

        ' Eliminar el archivo de errores si existe
126     If Dir(App.Path & "\errores.txt", vbArchive) <> "" Then
128         Kill (App.Path & "\errores.txt")

        End If

        ' Abrir el archivo de errores para agregar texto
130     Open App.Path & "\errores.txt" For Append As #handle
        Exit Sub
ErrorHandler:
        ' Capturar cualquier error y mostrar un mensaje
132     MsgBox "Se produjo un error: " & Err.Description, vbCritical, "Error"

        ' Asegurarse de cerrar el archivo si se ha abierto
134     If handle > 0 Then Close #handle

End Sub

Private Sub cmdGrhSinUso_Click()
        Dim mapaNumero As Integer
        Dim mapaMaximo As Integer
100     mapaNumero = CInt(FrmMain.Label16.Caption)
102     mapaMaximo = 845 ' Definir el número máximo de mapas a procesar

104     Do While mapaNumero <= mapaMaximo
106         Call ProcesarMapa(CStr(mapaNumero))
108         mapaNumero = mapaNumero + 1
        Loop
110     MsgBox "Se han procesado todos los mapas."

End Sub

' Función QuickSort para ordenar el array numéricamente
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
        Dim FileName As String
100     FileName = PATH_Save & NameMap_Save & "1.csm"

102     If FileExist(FileName, vbArchive) = False Then
104         Unload Me
106         MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If

        'FrmRender.Height = 2900
108     FrmRender.Top = 2900
110     Call AbrirMapa(FileName)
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
        Dim FileName As String
100     FrmMain.cVerBloqueos.Value = (FrmMain.cVerBloqueos.Value = False)
        'FrmMain.mnuVerBloqueos.Checked = FrmMain.cVerBloqueos.Value
102     FrmMain.mnuVerTranslados.Checked = (FrmMain.mnuVerTranslados.Checked = False)
104     FrmMain.cVerTriggers.Value = (FrmMain.cVerTriggers.Value = False)

        'FrmMain.mnuVerTriggers.Checked = FrmMain.cVerTriggers.Value
106     If chkSoloMapa.Value = 0 Then
108         If chkDesdeActual.Value = 1 Then
110             FileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"
            Else
112             FileName = PATH_Save & NameMap_Save & "1.csm"

            End If


        Else
114         FileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

        End If

116     If FileExist(FileName, vbArchive) = False Then
118         Unload Me
120         MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If

122     If MapInfo.Changed = 1 Then
124         Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

        End If

126     Call AbrirMapa(FileName)
128     SaveAll.Enabled = True

End Sub

Public Function IsNorte(ByVal X As Integer, ByVal y As Integer) As Boolean

100     If MapData(X, y).Blocked = 1 Or MapData(X, y).Blocked = 3 Or MapData(X, y).Blocked = 5 Or MapData(X, y).Blocked = 7 Or MapData(X, y).Blocked = 9 Or MapData(X, y).Blocked = 11 Or MapData(X, y).Blocked = 13 Or MapData(X, y).Blocked = 15 Then
102         IsNorte = True
104         Norte = 4
            Exit Function
            Else:
106         IsNorte = False
            Exit Function

        End If

End Function

Public Function IsSur(ByVal X As Integer, ByVal y As Integer) As Boolean

100     If MapData(X, y).Blocked = 4 Or MapData(X, y).Blocked = 5 Or MapData(X, y).Blocked = 6 Or MapData(X, y).Blocked = 7 Or MapData(X, y).Blocked = 12 Or MapData(X, y).Blocked = 13 Or MapData(X, y).Blocked = 14 Or MapData(X, y).Blocked = 15 Then
102         Sur = 1
104         IsSur = True
            Exit Function
        Else
106         IsSur = False
            Exit Function

        End If

End Function

Public Function IsEste(ByVal X As Integer, ByVal y As Integer) As Boolean

100     If MapData(X, y).Blocked = 2 Or MapData(X, y).Blocked = 3 Or MapData(X, y).Blocked = 6 Or MapData(X, y).Blocked = 7 Or MapData(X, y).Blocked = 10 Or MapData(X, y).Blocked = 11 Or MapData(X, y).Blocked = 14 Or MapData(X, y).Blocked = 15 Then
102         Este = 8
104         IsEste = True
            Exit Function
        Else
106         IsEste = False
            Exit Function

        End If

End Function

Public Function IsOeste(ByVal X As Integer, ByVal y As Integer) As Boolean

100     If MapData(X, y).Blocked = 8 Or MapData(X, y).Blocked = 9 Or MapData(X, y).Blocked = 10 Or MapData(X, y).Blocked = 11 Or MapData(X, y).Blocked = 12 Or MapData(X, y).Blocked = 13 Or MapData(X, y).Blocked = 14 Or MapData(X, y).Blocked = 15 Then
102         Oeste = 2
104         IsOeste = True
            Exit Function
        Else
106         IsOeste = False
            Exit Function

        End If

End Function

Public Function IsBlock(ByVal X As Integer, ByVal y As Integer) As Boolean

100     If X - 1 < XMinMapSize Or X + 1 > XMaxMapSize Then
102         IsBlock = True
            Exit Function

        End If

104     If y - 1 < YMinMapSize Or y + 1 > YMaxMapSize Then
106         IsBlock = True
            Exit Function

        End If

108     IsBlock = (MapData(X, y).Blocked And &HF) >= 1

        'IsBlock = (MapData(X, y).Blocked And &HF) = &HF
End Function

Private Sub SaveAll_Timer()
    Call engine.MapCapture(False, False)

    If Not FrmMain.MapPest(5).Visible Then
        SaveAll.Enabled = False
        Exit Sub

    End If

    If FrmRender.chkSoloMapa = 1 Then
        SaveAll.Enabled = False
        Exit Sub

    End If

    Call FrmMain.NextMap

End Sub

Private Sub SaveAllErrores_Timer()
    '<EhHeader>
    On Error Resume Next
    '</EhHeader>
    'Call FixMapas.FixAllErrores
    Dim X As Integer, y As Integer, BordeX As Integer, BordeY As Integer
    Call NPCsBordes(X, y)
    BordeX = 11
    BordeY = 8
    Dim iniFilePath1 As String
    Dim numbers1()   As Long
    ' Ruta del primer archivo INI
    iniFilePath1 = (App.Path & "\BloqEnXY.ini")
    ' Leer los números del primer archivo INI
    numbers1 = ReadNumbersFromIni(iniFilePath1)
    Dim validGrhIndex() As Long
    validGrhIndex = numbers1
    '***************************************************
    Dim iniFilePath2 As String
    Dim numbers2()   As Long
    ' Ruta del segundo archivo INI
    iniFilePath2 = (App.Path & "\BloqGrafXY.ini")
    ' Leer los números del segundo archivo INI
    numbers2 = ReadNumbersFromIni(iniFilePath2)
    Dim validGrhIndexDoble() As Long
    validGrhIndexDoble = numbers2
    '*****************************************
    Dim iniFilePath3 As String
    Dim numbers3()   As Long
    ' Ruta del segundo archivo INI
    iniFilePath3 = (App.Path & "\BloqEnXYEspeciales.ini")
    ' Leer los números del tercer archivo INI
    numbers3 = ReadNumbersFromIni(iniFilePath3)
    Dim validGrhIndexTriple() As Long
    validGrhIndexTriple = numbers3
    '*****************************************************
    Dim iniFilePath4 As String
    Dim numbers4()   As Long
    ' Ruta del segundo archivo INI
    iniFilePath4 = (App.Path & "\BloqArbolMoverXY.ini")
    ' Leer los números del tercer archivo INI
    numbers4 = ReadNumbersFromIni(iniFilePath4)
    Dim validGrhIndexCuatro() As Long
    validGrhIndexCuatro = numbers4
    '******************************************************
    '*****************************************************
    Dim iniFilePath5 As String
    Dim numbers5()   As Long
    ' Ruta del segundo archivo INI
    iniFilePath5 = (App.Path & "\BloqParticulas.ini")
    ' Leer los números del tercer archivo INI
    numbers5 = ReadNumbersFromIni(iniFilePath5)
    Dim validGrhIndex5() As Long
    validGrhIndex5 = numbers5

    '******************************************************
    '*****************************************************************************************************
    '*****************************************************************************************************
    'Grhs y Objetos en el mapa
    '*****************************************************************************************************
    '*****************************************************************************************************
    '******************************************************************************************************
    ' Autocompletar Faroles y hogar a leña By ReyarB
    '******************************************************************************************************
    For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
        For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

            ' borrar  Call ModParticulas.FixLuces(X, y, handle, MapData(X, y).luz.Rango, MapData(X, y).luz.color, MapData(X, y).Graphic(3).grhindex, MapData(X, y).particle_Index)
            'Call cabañas(X, y, MapData(X, y).Graphic(3).grhindex)
            If FrmRender.chkReparar.Value = 1 Then

                '**********************************************************************************************************************
                'Bloqueos Triple Doble y comun
                '**********************************************************************************************************************
                If IndexOf(validGrhIndexTriple, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0 Then
                    If MapData(X, y).Blocked <> 15 Then
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: Se coloca bloqueo."

                    End If

                    If MapData(X - 1, y).Blocked <> 15 Then
                        MapData(X - 1, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: Se coloca bloqueo."

                    End If

                    If MapData(X + 1, y).Blocked <> 15 Then
                        MapData(X + 1, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y & " :::: Se coloca bloqueo en el Grafico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

                If IndexOf(validGrhIndexDoble, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0 Then
                    If MapData(X, y).Blocked <> 15 Then
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: Se coloca bloqueo en el Grafico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

                If IndexOf(validGrhIndex, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0 Then
                    If MapData(X, y).Blocked <> 15 Then
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: Se coloca bloqueo en el Grafico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

                If (IndexOf(validGrhIndex5, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0) Or (IndexOf(validGrhIndex5, MapData(X, y).Graphic(4).grhindex) > -1 And MapData(X, y).Graphic(4).grhindex <> 0) Then
                    Call modBloqEspecial.Particulas(X, y, handle, MapData(X, y).luz.Rango, MapData(X, y).luz.color, MapData(X, y).Graphic(3).grhindex, MapData(X, y).particle_Index, Norte, Sur, Este, Oeste)

                End If

            Else

                If IndexOf(validGrhIndexTriple, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0 Then
                    If MapData(X, y).Blocked <> 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: Falta bloqueo en el grafico." & MapData(X, y).Graphic(3).grhindex

                    End If

                    If MapData(X - 1, y).Blocked <> 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: Falta bloqueo en el grafico." & MapData(X, y).Graphic(3).grhindex

                    End If

                    If MapData(X + 1, y).Blocked <> 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y & " :::: Falta bloqueo en el grafico." & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

                If IndexOf(validGrhIndexDoble, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0 Then
                    If MapData(X, y).Blocked <> 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: Falta bloqueo en el grafico." & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

                If IndexOf(validGrhIndex, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0 Then
                    If MapData(X, y).Blocked <> 15 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: Falta bloqueo en el grafico." & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

                If (IndexOf(validGrhIndex5, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0) Or (IndexOf(validGrhIndex5, MapData(X, y).Graphic(4).grhindex) > -1 And MapData(X, y).Graphic(4).grhindex <> 0) Then
                    Call modBloqEspecial.Particulas(X, y, handle, MapData(X, y).luz.Rango, MapData(X, y).luz.color, MapData(X, y).Graphic(3).grhindex, MapData(X, y).particle_Index, Norte, Sur, Este, Oeste)

                End If

            End If

            ModCasas.FixCasas X, y, handle, Norte, Sur, Este, Oeste

            '**********************************************************************************************************************
            'Bloqueos Triple Doble y comun
            '**********************************************************************************************************************
            '**********************************************************************************************************************
            'Puertas Comunes
            '**********************************************************************************************************************
            If MapData(X, y).OBJInfo.objindex Then
                If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 6 And InfoClaves.Value = True Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " ," & "Clave ," & ObjData(MapData(X, y).OBJInfo.objindex).clave & ", " & ObjData(MapData(X, y).OBJInfo.objindex).Name

                End If

            End If

            '**********************************************************************************************************************
            'Puertas Comunes
            '**********************************************************************************************************************
            If MapData(X, y).OBJInfo.objindex Then
                If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, y).OBJInfo.objindex).Subtipo = 0 Then
                    If FrmRender.chkPuertas.Value = 1 Then
                        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                            If FrmRender.IsNorte(X + 1, y - 1) Then iz = iz + Norte

                            'If FrmRender.IsSur(X + 1, y + 1) Then iz = iz + Sur
                            If FrmRender.IsOeste(X, y) Then iz = iz + Oeste
                            If FrmRender.IsEste(X + 2, y) Then iz = iz + Este
                            If iz = 16 Then iz = 0
                            If Not FrmRender.IsBlock(X + 1, y) And Not MapData(X + 1, y).Blocked = iz + 1 Then
                                MapData(X + 1, y).Blocked = iz + 1
                                MapInfo.Changed = 1

                            End If

                            If ObjData(MapData(X, y).OBJInfo.objindex).Cerrada = 1 Then
                                If MapData(X, y).Blocked <> 1 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: Falto bloqueo parcial al Norte"
                                    MapData(X, y).Blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X - 1, y).Blocked <> 1 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: Falto bloqueo parcial al Norte"
                                    MapData(X - 1, y).Blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If Not (MapData(X - 1, y + 1).Blocked = 6 Or MapData(X - 1, y + 1).Blocked = 4) Then
                                    If MapData(X - 1, y + 1).Blocked < 0 Then
                                        MapData(X - 1, y + 1).Blocked = 6
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y + 1 & " :::: Falto bloqueo parcial al Sur"
                                    Else
                                        MapData(X - 1, y + 1).Blocked = 4
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y + 1 & " :::: Falto bloqueo parcial al Sur"

                                    End If

                                    MapInfo.Changed = 1

                                End If

                                If Not (MapData(X, y + 1).Blocked = 12 Or MapData(X, y + 1).Blocked = 4) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y + 1 & " :::: Falto bloqueo parcial al Sur"

                                    If MapData(X, y + 1).Blocked < 0 Then
                                        MapData(X, y + 1).Blocked = 12
                                    Else
                                        MapData(X, y + 1).Blocked = 4

                                    End If

                                    MapInfo.Changed = 1

                                End If

                                If Not (MapData(X + 1, y + 1).Blocked = 15 Or MapData(X + 1, y + 1).Blocked = 4) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y + 1 & " :::: Falto bloqueo parcial al Sur"

                                    If MapData(X + 1, y + 1).Blocked < 0 Then
                                        MapData(X + 1, y + 1).Blocked = 15
                                    Else
                                        MapData(X + 1, y + 1).Blocked = 4

                                    End If

                                    MapInfo.Changed = 1

                                End If

                            Else ' Puerta abierta

                                If MapData(X, y).Blocked <> 0 Then
                                    MapData(X, y).Blocked = 16
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X - 1, y).Blocked <> 0 Then
                                    MapData(X - 1, y).Blocked = 0
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X - 1, y + 1).Blocked <> 0 Then
                                    MapData(X - 1, y + 1).Blocked = 0
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X, y + 1).Blocked <> 0 Then
                                    MapData(X, y + 1).Blocked = 0
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                            End If

                        End If

                    Else

                        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                            If Not FrmRender.IsBlock(X + 1, y) And Not (MapData(X + 1, y).Blocked And 1) <> 0 And ((MapData(X + 1, y + 1).Blocked And 4) <> 0) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y & " :::: FALTA BLOQUEO TOTAL"

                            End If

                            If ObjData(MapData(X, y).OBJInfo.objindex).Cerrada = 1 Then
                                If (MapData(X, y).Blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, y).Blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, y + 1).Blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X, y + 1).Blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                            Else

                                If (MapData(X, y).Blocked And 1) <> 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: HAY BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, y).Blocked And 1) <> 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: HAY BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, y + 1).Blocked And 4) <> 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y + 1 & " :::: HAY BLOQUEO PARCIAL"

                                End If

                                If (MapData(X, y + 1).Blocked And 4) <> 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y + 1 & " :::: HAY BLOQUEO PARCIAL"

                                End If

                                If Not (MapData(X, y + 1).Blocked = 4 Or Not MapData(X, y + 1).Blocked = 15) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y + 1 & " :::: HAY BLOQUEO "

                                End If

                            End If

                        End If

                    End If

                End If

                '*********************************************************************************************************
                ' Falta la IA
                '*********************************************************************************************************
                If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, y).OBJInfo.objindex).Subtipo = 2 Then

                    'Call Puertatipo2
                End If

                '************************************************************************************************************
                'PUERTA DUCTO
                '************************************************************************************************************
                If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, y).OBJInfo.objindex).Subtipo = 3 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                        If FrmRender.chkPuertas.Value = 1 Then
                            If Not FrmRender.IsBlock(X + 2, y) And Not ((MapData(X + 2, y).Blocked And 1) <> 0 And (MapData(X + 2, y).Blocked And 4) <> 0) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 2 & ", " & y & " :::: FALTA BLOQUEO TOTAL"
                                MapData(X + 2, y).Blocked = 15
                                MapInfo.Changed = 1

                            End If

                            If Not FrmRender.IsBlock(X - 2, y) And Not ((MapData(X - 2, y).Blocked And 1) <> 0 And (MapData(X - 2, y).Blocked And 4) <> 0) Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 2 & ", " & y & " :::: FALTA BLOQUEO TOTAL"
                                MapData(X - 2, y).Blocked = 15
                                MapInfo.Changed = 1

                            End If

                            If ObjData(MapData(X, y).OBJInfo.objindex).Cerrada = 1 Then
                                If (MapData(X - 1, y).Blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X - 1, y).Blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X, y).Blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X, y).Blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X + 1, y).Blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X + 1, y).Blocked = 1
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X - 1, y + 1).Blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y + 1 & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X - 1, y + 1).Blocked = 4
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X, y + 1).Blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y + 1 & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X, y + 1).Blocked = 4
                                    MapInfo.Changed = 1

                                End If

                                If (MapData(X + 1, y + 1).Blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y + 1 & " :::: FALTA BLOQUEO PARCIAL"
                                    MapData(X + 1, y + 1).Blocked = 4
                                    MapInfo.Changed = 1

                                End If

                            Else

                                If Not FrmRender.IsBlock(X + 2, y) And Not ((MapData(X + 2, y).Blocked And 1) <> 0 And (MapData(X + 2, y).Blocked And 4) <> 0) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 2 & ", " & y & " :::: FALTA BLOQUEO TOTAL"

                                End If

                                If Not FrmRender.IsBlock(X - 2, y) And Not ((MapData(X - 2, y).Blocked And 1) <> 0 And (MapData(X - 2, y).Blocked And 4) <> 0) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 2 & ", " & y & " :::: FALTA BLOQUEO TOTAL"

                                End If

                                If (MapData(X - 1, y).Blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X, y).Blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X + 1, y).Blocked And 1) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X - 1, y + 1).Blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X, y + 1).Blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                                If (MapData(X + 1, y + 1).Blocked And 4) = 0 Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                End If

                            End If

                        End If

                    End If

                End If

                '                '***********************************************************************************************************************
                '                'Puerta de una hoja
                '                '***********************************************************************************************************************
                FixMapas.FixPuertas X, y, handle

            End If

            '******************************************************************************************
            ' Árbol con con doble Bloqueo X,Y X-1,Y
            '******************************************************************************************
            If MapData(X, y).OBJInfo.objindex Then
                If (ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 And (ObjData(MapData(X, y).OBJInfo.objindex).grhindex = 55638)) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
                            MapData(X, y).Blocked = 15
                            MapData(X - 1, y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaba un bloq :" & MapData(X, y).Graphic(3).grhindex

                        End If

                    Else

                        If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Falta un bloq " & MapData(X, y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

            '******************************************************************************************
            ' Árbol con con doble Bloqueo X,Y X-1,Y
            '******************************************************************************************
            If MapData(X, y).OBJInfo.objindex Then
                If (ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 And (ObjData(MapData(X, y).OBJInfo.objindex).grhindex = 463)) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Or MapData(X, y - 1).Blocked <> 15 Or MapData(X - 1, y - 1).Blocked <> 15 Then
                            MapData(X, y).Blocked = 15
                            MapData(X - 1, y).Blocked = 15
                            MapData(X, y - 1).Blocked = 15
                            MapData(X - 1, y - 1).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaba un bloq "

                        End If

                    Else

                        If MapData(X, y).Blocked <> 15 Or MapData(X - 1, y).Blocked <> 15 Or MapData(X, y - 1).Blocked <> 15 Or MapData(X - 1, y - 1).Blocked <> 15 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Falta un bloq "

                        End If

                    End If

                End If

            End If

            '******************************************************************************************
            ' Árbol con con doble grafico
            '******************************************************************************************
            If MapData(X, y).OBJInfo.objindex Then
                If (ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 And MapData(X, y).Graphic(3).grhindex > 0 And MapData(X, y).Graphic(3).grhindex <> 55633 And MapData(X, y).Graphic(3).grhindex <> 55627) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Saco Árbol con doble Gráfico :" & MapData(X, y).Graphic(3).grhindex
                        MapData(X, y).Graphic(3).grhindex = 0
                        MapInfo.Changed = 1
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Árbol con doble Gráfico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

            End If

            '******************************************************************************************
            ' saco bloq Especifico busqueda especial y consultas
            '******************************************************************************************
            If MapData(X, y).Blocked = 16 Then
                If chkReparar.Value = 1 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: BLOQUEO 16"
                    MapData(X, y).Blocked = 0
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
            '                                   Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición camino : " & X & ", " & y & " ; " & MapData(X, y).Graphic(1).grhindex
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
            ''                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Trigger´s: " & X & ", " & y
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

            If FrmRender.chkBuscarGrafico.Value = 1 Then

                For Capa = 1 To 4

                    If MapData(X, y).Graphic(Capa).grhindex = txtBuscoGrafico.Text And Controls("chkCapa" & Capa).Value = 1 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: El Grh " & txtBuscoGrafico.Text & " se encuentra en: " & X & ", " & y & " y en Capa " & Capa

                    End If

                Next Capa

            End If

            '******************************************************************************************
            'Arbol total en X,Y X-1,Y X-3,Y X-3,Y
            '******************************************************************************************
            If MapData(X, y).Graphic(3).grhindex = 50988 Or MapData(X, y).Graphic(3).grhindex = 19486 Then  'x 4 a la izq
                If Not FrmRender.IsBlock(X, y) Or Not FrmRender.IsBlock(X - 1, y) Or Not FrmRender.IsBlock(X - 2, y) Or Not FrmRender.IsBlock(X - 3, y) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        If (X - 1 > 0 And y > 0) Then MapData(X - 1, y).Blocked = 15
                        If (X - 2 > 0 And y > 0) Then MapData(X - 2, y).Blocked = 15
                        If (X - 3 > 0 And y > 0) Then MapData(X - 3, y).Blocked = 15
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del árbol: " & X - 4 & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else

                        If (X - 1 > 0 And y > 0) Then MapData(X - 1, y).Blocked = 15
                        If (X - 2 > 0 And y > 0) Then MapData(X - 2, y).Blocked = 15
                        If (X - 3 > 0 And y > 0) Then MapData(X - 3, y).Blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del árbol: " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & "."

                    End If

                End If

            End If

            '******************************************************************************************
            'Objetos bloq total  X,Y X-1,Y X-2,Y
            '******************************************************************************************
            If MapData(X, y).Graphic(3).grhindex = 12754 Or MapData(X, y).Graphic(3).grhindex = 19487 Or MapData(X, y).Graphic(3).grhindex = 12755 Or MapData(X, y).Graphic(3).grhindex = 19485 Or MapData(X, y).Graphic(3).grhindex = 19491 Or MapData(X, y).Graphic(3).grhindex = 19489 Then
                If Not FrmRender.IsBlock(X, y) Or Not FrmRender.IsBlock(X - 1, y) Or Not FrmRender.IsBlock(X - 2, y) Then
                    If chkCarteles.Value = 1 Then
                        If (X > 0 And y > 0) Then MapData(X, y).Blocked = 15
                        If (X - 1 > 0 And y > 0) Then MapData(X - 1, y).Blocked = 15
                        If (X - 2 > 0 And y > 0) Then MapData(X - 2, y).Blocked = 15
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else

                        If (X - 1 > 0 And y > 0) Then MapData(X - 1, y).Blocked = 15
                        If (X - 2 > 0 And y > 0) Then MapData(X - 2, y).Blocked = 15
                        If (X - 3 > 0 And y > 0) Then MapData(X - 3, y).Blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & "."

                    End If

                End If

            End If

            '******************************************************************************************
            'Arbol total en X-3,Y
            '******************************************************************************************
            'palmeras en x-3
            If MapData(X, y).Graphic(3).grhindex = 1879 Then
                If Not FrmRender.IsBlock(X - 3, y) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X - 3, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 3 & ", " & y & " :::: Falta bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 3 & ", " & y & " :::: Falta bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

            End If

            '*******************************************************************************************
            'Palmeras en X-2,Y-1  X-2,Y-1 X-1,Y-2 X-1,Y-2
            '*******************************************************************************************
            If MapData(X, y).Graphic(3).grhindex = 12174 Then
                If Not FrmRender.IsBlock(X - 2, y) Or Not FrmRender.IsBlock(X - 2, y - 1) Or Not FrmRender.IsBlock(X - 2, y - 2) Or Not FrmRender.IsBlock(X - 1, y - 2) Or Not FrmRender.IsBlock(X - 1, y - 1) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X - 2, y).Blocked = 15
                        MapInfo.Changed = 1

                        If (X - 2 > 0 And y - 1 > 0) Then MapData(X - 2, y - 1).Blocked = 15
                        If (X - 2 > 0 And y - 2 > 0) Then MapData(X - 2, y - 2).Blocked = 15
                        If (X - 1 > 0 And y - 1 > 0) Then MapData(X - 1, y - 1).Blocked = 15
                        If (X - 1 > 0 And y - 2 > 0) Then MapData(X - 1, y - 2).Blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 1 & ", " & y & " :::: Faltaba el bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else

                        If (X - 2 > 0 And y - 1 > 0) Then MapData(X - 2, y - 1).Blocked = 15
                        If (X - 2 > 0 And y - 2 > 0) Then MapData(X - 2, y - 2).Blocked = 15
                        If (X - 1 > 0 And y - 1 > 0) Then MapData(X - 1, y - 1).Blocked = 15
                        If (X - 1 > 0 And y - 2 > 0) Then MapData(X - 1, y - 2).Blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 1 & ", " & y & " :::: Faltaba el bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & "."

                    End If

                End If

            End If

            '**********************************************************************************************
            'Palmeras en X-1,Y
            '**********************************************************************************************
            If MapData(X, y).Graphic(3).grhindex = 433 Or MapData(X, y).Graphic(3).grhindex = 460 Or MapData(X, y).Graphic(3).grhindex = 461 Or MapData(X, y).Graphic(3).grhindex = 1892 Or MapData(X, y).Graphic(3).grhindex = 1877 Or MapData(X, y).Graphic(3).grhindex = 1890 Or MapData(X, y).Graphic(3).grhindex = 1891 Or MapData(X, y).Graphic(3).grhindex = 1881 Then
                If Not FrmRender.IsBlock(X - 1, y) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X - 1, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 1 & ", " & y & " :::: Faltaba el bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 1 & ", " & y & " :::: Faltaba el bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

            End If

            '**************************************************************************************************
            'Pinos del Polo
            '**************************************************************************************************
            If MapData(X, y).Graphic(3).grhindex = 12581 Or MapData(X, y).Graphic(3).grhindex = 12170 Or MapData(X, y).Graphic(3).grhindex = 12175 Or MapData(X, y).Graphic(3).grhindex = 12166 Or MapData(X, y).Graphic(3).grhindex = 12168 Or MapData(X, y).Graphic(3).grhindex = 12165 Or MapData(X, y).Graphic(3).grhindex = 12169 Then
                Dim isBlocked As Boolean
                isBlocked = FrmRender.IsBlock(X, y) And FrmRender.IsBlock(X - 1, y) And FrmRender.IsBlock(X + 1, y) And FrmRender.IsBlock(X, y - 1) And FrmRender.IsBlock(X - 1, y - 1) And FrmRender.IsBlock(X + 1, y - 1)

                If Not isBlocked Then
                    If FrmRender.chkArboles.Value = 1 Then
                        If X - 1 > 0 And MapData(X - 1, y).Blocked = 0 Then MapData(X - 1, y).Blocked = 15
                        If X + 1 < 100 And MapData(X + 1, y).Blocked = 0 Then MapData(X + 1, y).Blocked = 15
                        If y - 1 > 0 And MapData(X, y).Blocked = 0 Then MapData(X, y).Blocked = 15
                        If X - 1 > 0 And MapData(X - 1, y - 1).Blocked = 0 Then MapData(X - 1, y - 1).Blocked = 15
                        If X + 1 < 100 And MapData(X + 1, y - 1).Blocked = 0 Then MapData(X + 1, y - 1).Blocked = 15
                        If y - 1 > 0 And MapData(X, y - 1).Blocked = 0 Then MapData(X, y - 1).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X & ", " & y & " :::: Pinos del Polo Faltaban varios Bloqueos al gráfico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Dim printString As String

                        If X - 1 > 0 And MapData(X - 1, y).Blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X - 1 & ", " & y & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If X + 1 < 100 And MapData(X + 1, y).Blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X + 1 & ", " & y & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If y - 1 > 0 And MapData(X, y).Blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X & ", " & y & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If X - 1 > 0 And MapData(X - 1, y - 1).Blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X - 1 & ", " & y - 1 & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If X + 1 < 100 And MapData(X + 1, y - 1).Blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X + 1 & ", " & y - 1 & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                        If y - 1 > 0 And MapData(X, y - 1).Blocked = 0 Then
                            printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X & ", " & y - 1 & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, y).Graphic(3).grhindex & "."
                            Print #handle, printString

                        End If

                    End If

                End If

            End If

            '**************************************************************************************************
            'Palmeras desiereto
            '**************************************************************************************************
            If MapData(X, y).Graphic(3).grhindex = 1880 Or MapData(X, y).Graphic(3).grhindex = 16191 Or MapData(X, y).Graphic(3).grhindex = 16193 Or MapData(X, y).Graphic(3).grhindex = 19495 Or MapData(X, y).Graphic(3).grhindex = 1878 Or MapData(X, y).Graphic(3).grhindex = 55635 Or MapData(X, y).Graphic(3).grhindex = 1887 Or MapData(X, y).Graphic(3).grhindex = 1886 Then
                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                    If Not FrmRender.IsBlock(X, y) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X, y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Árbol o arbusto: " & X & ", " & y & " :::: Faltaban Bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Árbol o arbusto: " & X & ", " & y & " :::: Faltaban Bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

            '**************************************************************************************************
            'Palmeras desiereto
            '**************************************************************************************************
            If MapData(X, y).Graphic(3).grhindex = 12581 Or MapData(X, y).Graphic(3).grhindex = 32145 Or MapData(X, y).Graphic(3).grhindex = 32160 Then 'bloques de 3 y 3 arriba
                If Not FrmRender.IsBlock(X, y) Or Not FrmRender.IsBlock(X - 1, y) Or Not FrmRender.IsBlock(X + 1, y) Or Not FrmRender.IsBlock(X, y - 1) Or Not FrmRender.IsBlock(X - 1, y - 1) Or Not FrmRender.IsBlock(X + 1, y - 1) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1

                        If X - 1 > 0 Then MapData(X - 1, y).Blocked = 15
                        If X + 1 < 100 Then MapData(X + 1, y).Blocked = 15
                        If y - 1 > 0 Then MapData(X, y - 1).Blocked = 15
                        If (X - 1 > 0 And y - 1 > 0) Then MapData(X - 1, y - 1).Blocked = 15
                        If (X + 1 < 100 And y - 1 > 0) Then MapData(X + 1, y - 1).Blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: FALTA Bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

            End If

            If MapData(X, y).Graphic(3).grhindex = 463 Then 'bloques de 3 y 3 arriba
                If Not FrmRender.IsBlock(X, y) Or Not FrmRender.IsBlock(X - 1, y) Or Not FrmRender.IsBlock(X - 2, y) Or Not FrmRender.IsBlock(X, y - 1) Or Not FrmRender.IsBlock(X - 1, y - 1) Or Not FrmRender.IsBlock(X - 2, y - 1) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1

                        If X - 1 > 0 Then MapData(X - 1, y).Blocked = 15
                        If X - 2 > 0 Then MapData(X - 2, y).Blocked = 15
                        If y - 1 > 0 Then MapData(X, y - 1).Blocked = 15
                        If (X - 1 > 0 And y - 1 > 0) Then MapData(X - 1, y - 1).Blocked = 15
                        If (X - 2 > 0 And y - 1 > 0) Then MapData(X - 2, y - 1).Blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaban Bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: FALTA Bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & "."

                    End If

                End If

            End If

            'Arboles x,y y x+1,y
            If MapData(X, y).Graphic(3).grhindex = 6598 Or MapData(X, y).Graphic(3).grhindex = 2549 Then
                If Not FrmRender.IsBlock(X, y) Or MapData(X + 1, y).Blocked = 0 Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X, y).Blocked = 15
                        MapData(X + 1, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaba bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: FALTA bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & "."

                    End If

                End If

            End If

            'Arboles x,y y x+1,y
            'Arboles x,y y x-1,y
            If MapData(X, y).Graphic(3).grhindex = 1888 Or MapData(X, y).Graphic(3).grhindex = 19490 Or MapData(X, y).Graphic(3).grhindex = 19492 Then
                If Not FrmRender.IsBlock(X, y) Or MapData(X - 1, y).Blocked = 0 Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X, y).Blocked = 15
                        MapData(X - 1, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaba bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: FALTA bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & "."

                    End If

                End If

            End If

            '*******************************************************************************************************
            ' Objetos para bloquear en el X,Y lugar
            '*******************************************************************************************************
            If MapData(X, y).OBJInfo.objindex Then
                If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                        If Not FrmRender.IsBlock(X, y) And Not ((MapData(X, y).Blocked And 1) <> 0) Then
                            If FrmRender.chkArboles.Value = 1 Then
                                MapData(X, y).Blocked = 15
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex&; " ya fue puesto."
                            Else
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: FALTA Bloqueo " & MapData(X, y).Graphic(3).grhindex

                            End If

                        End If

                    End If

                End If

            End If

            'Arbol en su lugar
            '*******************************************************************************************************
            ' Objetos para bloquear en el X,Y Agregar en BloqGrafXY.ini
            '*******************************************************************************************************
            If IndexOf(validGrhIndexDoble, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0 Then
                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                    If Not FrmRender.IsBlock(X, y) And Not ((MapData(X, y).Blocked And 1) <> 0) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X, y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición Sin Bloq : " & X & ", " & y & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición Sin Bloq : " & X & ", " & y & " :::: FALTA Bloqueo " & MapData(X, y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

            '*******************************************************************************************
            'Tiles sin bloquear
            '*******************************************************************************************
            If Not FrmRender.IsBlock(X, y) Then
                If FrmRender.IsBlock(X - 1, y) And FrmRender.IsBlock(X + 1, y) And FrmRender.IsBlock(X, y + 1) And FrmRender.IsBlock(X, y - 1) Then
                    If chkBloqueosSin.Value = 1 Then
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: Fue bloqueado el title sin acceso se Bloqueo ."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: Falta Bloqueo."

                    End If

                End If

            End If

            '*************************************************************************************************
            'NPCS Sin Body
            '*************************************************************************************************
            If FrmRender.chkNPCsSin.Value = 1 Then
                If MapData(X, y).NPCIndex Then
                    If NpcData(MapData(X, y).NPCIndex).Body = 0 Then
                        Call EraseChar(MapData(X, y).CharIndex)
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: NPC BODY 0 "; MapData(X, y).NPCIndex & " se borro."

                    End If

                Else

                    If BodyData(NpcData(MapData(X, y).NPCIndex).Body).Walk(1).grhindex = 0 Then

                        '                        Call EraseChar(MapData(X, y).CharIndex)
                        '                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: NPC BODY SIN GRH "; MapData(X, y).NPCIndex
                    End If

                End If

            End If

            '************************************************************************************
            'Prueba de arboles que aparecen de golpe SUBO UN LUGAR
            '************************************************************************************
            ' subo 2 lugares el arbol o lo borro si no puedo
            If MapData(X, y).OBJInfo.objindex Then
                If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y = 21 Then
                        If chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 Then
                            If (MapData(X, y - 1).OBJInfo.objindex = 0 And MapData(X, y - 2).OBJInfo.objindex = 0 And Not MapData(X, y - 1).Blocked > 0 And Not MapData(X, y - 2).Blocked > 0 And Not MapData(X - 1, y - 2).Blocked > 0 And Not MapData(X + 1, y - 2).Blocked > 0) Then
                                MapData(X, y - 2).OBJInfo.objindex = MapData(X, y).OBJInfo.objindex
                                MapData(X, y - 2).Blocked = 15
                                MapData(X, y).Blocked = 0
                                MapData(X, y).OBJInfo.objindex = 0
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Subo el Árbol para que no desaparesca " & MapData(X, y).OBJInfo.objindex
                                MapInfo.Changed = 1
                            Else
                                MapData(X, y).Blocked = 0
                                MapData(X, y).OBJInfo.objindex = 0
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Borro el Árbol para que no desaparesca " & MapData(X, y).OBJInfo.objindex

                            End If

                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, y).OBJInfo.objindex

                        End If

                    End If

                End If

            End If

            If MapData(X, y).OBJInfo.objindex Then
                If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y = 22 Then
                        If chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 Then
                            If (MapData(X, y - 1).OBJInfo.objindex = 0 And MapData(X, y - 2).OBJInfo.objindex = 0 And Not MapData(X, y - 1).Blocked > 0 And Not MapData(X, y - 2).Blocked > 0 And Not MapData(X + 1, y - 1).Blocked > 0 And Not MapData(X - 1, y - 2).Blocked > 0) Then
                                MapData(X, y - 2).OBJInfo.objindex = MapData(X, y).OBJInfo.objindex
                                MapData(X, y - 2).Blocked = 15
                                MapData(X, y).Blocked = 0
                                MapData(X, y).OBJInfo.objindex = 0
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: subo el árbol para que no desaparesca " & MapData(X, y).OBJInfo.objindex
                                MapInfo.Changed = 1
                            Else
                                MapData(X, y).Blocked = 0
                                MapData(X, y).OBJInfo.objindex = 0
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Borro el árbol para que no desaparesca " & MapData(X, y).OBJInfo.objindex

                            End If

                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, y).OBJInfo.objindex

                        End If

                    End If

                End If

            End If

            If MapData(X, y).OBJInfo.objindex Then
                If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And (y >= 23 And y <= 26) Then
                        If chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 Then
                            If (MapData(X, y + 1).OBJInfo.objindex = 0 And MapData(X, y + 2).OBJInfo.objindex = 0 And MapData(X, y + 3).OBJInfo.objindex = 0 And Not MapData(X, y + 1).Blocked > 0 And Not MapData(X, y + 2).Blocked > 0 And Not MapData(X, y + 3).Blocked > 0 And Not MapData(X - 1, y + 3).Blocked > 0 And Not MapData(X + 1, y + 3).Blocked > 0) Then
                                MapData(X, y + 3).OBJInfo.objindex = MapData(X, y).OBJInfo.objindex
                                MapData(X, y + 3).Blocked = 15
                                MapData(X, y).Blocked = 0
                                MapData(X, y).OBJInfo.objindex = 0
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Bajo el árbol para que no desaparesca " & MapData(X, y).OBJInfo.objindex
                                MapInfo.Changed = 1
                            Else
                                MapData(X, y).Blocked = 0
                                MapData(X, y).OBJInfo.objindex = 0
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Borro el árbol para que no desaparesca " & MapData(X, y).OBJInfo.objindex

                            End If

                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, y).OBJInfo.objindex

                        End If

                    End If

                End If

            End If

            '******************************************************************************************
            ' Arbol en Agua
            '******************************************************************************************
            If MapData(X, y).OBJInfo.objindex Then
                If (ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 And (MapData(X, y).Graphic(1).grhindex >= 1505 And MapData(X, y).Graphic(1).grhindex <= 1520) And MapData(X, y).Graphic(2).grhindex = 0) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Árbol en el agua lo saco :" & MapData(X, y).OBJInfo.objindex
                        MapData(X, y).Blocked = 0
                        MapData(X, y).OBJInfo.objindex = 0
                        MapInfo.Changed = 1
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Árbol en el agua " & MapData(X, y).OBJInfo.objindex

                    End If

                End If

            End If

            '***********************************************************************************************************************************
            'Arbol en su lugar solo grafico para mover estan en BloqArbolMoverXY
            '***********************************************************************************************************************************
            If IndexOf(validGrhIndexCuatro, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0 Then
                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                    If Not FrmRender.IsBlock(X, y) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X, y).Blocked = 15
                            MapInfo.Changed = 1
                            'espejar
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex&; " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: FALTA Bloqueo " & MapData(X, y).Graphic(3).grhindex

                        End If

                    End If

                End If

                '**********************************************************
                'Árbol en zona de desaparecer
                '**********************************************************
                MapSup = 0
                Call VerMapaArriba

                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And (y = 21 Or y = 22) Then
                    If (chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 And MapSup = 1) Then
                        If (MapData(X, y - 2).Graphic(3).grhindex = 0 And Not MapData(X, y - 1).Blocked > 0 And Not MapData(X, y - 2).Blocked > 0 And Not MapData(X - 1, y - 2).Blocked > 0 And Not MapData(X + 1, y - 2).Blocked > 0) And Not (MapData(X, y).Graphic(1).grhindex >= 1505 And MapData(X, y).Graphic(1).grhindex <= 1520) Then
                            MapData(X, y - 2).Graphic(3).grhindex = MapData(X, y).Graphic(3).grhindex
                            MapData(X, y - 2).Blocked = 15
                            MapData(X, y).Blocked = 0
                            MapData(X, y).Graphic(3).grhindex = 0
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Subo el Árbol para que no desaparesca " & MapData(X, y).Graphic(3).grhindex
                            MapInfo.Changed = 1
                        Else
                            MapData(X, y).Blocked = 0
                            MapData(X, y).Graphic(3).grhindex = 0
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Borro el Árbol para que no desaparesca " & MapData(X, y).Graphic(3).grhindex

                        End If

                    Else

                        If MapSup = 1 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, y).Graphic(3).grhindex

                        End If

                    End If

                End If

                MapSup = 0
                Call VerMapaArriba

                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And (y >= 23 And y <= 26) Then
                    If (chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 And MapSup = 1) Then
                        If (MapData(X, y + 1).Graphic(3).grhindex = 0 And MapData(X, y + 2).Graphic(3).grhindex = 0 And MapData(X, y + 3).Graphic(3).grhindex = 0 And Not MapData(X, y + 1).Blocked > 0 And Not MapData(X, y + 2).Blocked > 0 And Not MapData(X, y + 3).Blocked > 0 And Not MapData(X - 1, y + 3).Blocked > 0 And Not MapData(X + 1, y + 3).Blocked > 0 And Not (MapData(X, y).Graphic(1).grhindex >= 1505 And MapData(X, y).Graphic(1).grhindex <= 1520)) Then
                            MapData(X, y + 3).Graphic(3).grhindex = MapData(X, y).Graphic(3).grhindex
                            MapData(X, y + 3).Blocked = 15
                            MapData(X, y).Blocked = 0
                            MapData(X, y).Graphic(3).grhindex = 0
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Bajo el árbol para que no desaparesca " & MapData(X, y).Graphic(3).grhindex
                            MapInfo.Changed = 1
                        Else
                            MapData(X, y).Blocked = 0
                            MapData(X, y).Graphic(3).grhindex = 0
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Borro el árbol para que no desaparesca " & MapData(X, y).Graphic(3).grhindex

                        End If

                    Else

                        If MapSup = 1 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, y).Graphic(3).grhindex

                        End If

                    End If

                End If

            End If

            '************************************************************************************
            'Flores y plantas bloq parcial en X,Y y X,Y+1
            '************************************************************************************
            If (MapData(X, y).Graphic(3).grhindex >= 5298 And MapData(X, y).Graphic(3).grhindex <= 5304) Or (MapData(X, y).Graphic(3).grhindex >= 14399 And MapData(X, y).Graphic(3).grhindex <= 14401) Or MapData(X, y).Graphic(3).grhindex = 14407 Or MapData(X, y).Graphic(3).grhindex = 14430 Or MapData(X, y).Graphic(3).grhindex = 14431 Or MapData(X, y).Graphic(3).grhindex = 4459 Or MapData(X, y).Graphic(3).grhindex = 4705 Or MapData(X, y).Graphic(3).grhindex = 5204 Or MapData(X, y).Graphic(3).grhindex = 4704 Or MapData(X, y).Graphic(3).grhindex = 12526 Or MapData(X, y).Graphic(3).grhindex = 4703 Or MapData(X, y).Graphic(3).grhindex = 4693 Or MapData(X, y).Graphic(3).grhindex = 643 Or MapData(X, y).Graphic(3).grhindex = 18526 Or MapData(X, y).Graphic(3).grhindex = 548 Or MapData(X, y).Graphic(3).grhindex = 4179 Then
                If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                    Call FloresPlantas(X, y)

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
    If Not FrmMain.MapPest(5).Visible Then
        SaveAllErrores.Enabled = False
        Call MsgBox("Tarea finalizada")
        Close #handle
        Exit Sub

    End If

    If MapInfo.Changed = 1 Then
        Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

    End If

    If FrmRender.chkSoloMapa.Value = 0 Then
        Call FrmMain.NextMap
    Else
        modMapIO.AbrirMapa PATH_Save & FrmMain.MapPest(4).Caption & ".csm"
        FrmRender.SaveAllErrores.Enabled = False
        Call MsgBox("Tarea finalizada")
        Close #handle
        Exit Sub

    End If

End Sub '

Public Sub ListadoNpcs_Timer()
    Dim X       As Integer, y As Integer
    Dim BordeX  As Integer, BordeY As Integer
    Dim npcInfo As String
    ' Inicializar valores de BordeX y BordeY
    BordeX = 8  ' Asume un valor de borde para X
    BordeY = 11  ' Asume un valor de borde para Y
    On Error GoTo ErrorHandler

    ' Iterar sobre el mapa
    For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
        For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

            ' Verificar si existe un NPC en esa posición
            If MapData(X, y).NPCIndex > 0 Then
                ' Obtener el NPC y registrar la información
                npcInfo = FrmMain.MapPest(4).Caption & ";" & FrmMain.txtnamemapa.Text & ";Posición; " & X & "," & y & "; NPC Nº; " & MapData(X, y).NPCIndex & "; Nombre; " & NpcData(MapData(X, y).NPCIndex).Name
                Call EscribirEnArchivo(npcInfo)

            End If

        Next X
    Next y

    ' Marcar el final del listado
    Call EscribirEnArchivo(FrmMain.MapPest(4).Caption & " :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::")

    ' Verificar si el mapa está visible y si la tarea ha terminado
    If Not FrmMain.MapPest(5).Visible Then
        ListadoNPCs.Enabled = False
        Close #handle
        MsgBox "Tarea finalizada"
        Exit Sub

    End If

    ' Guardar el mapa si ha sido modificado
    If MapInfo.Changed = 1 Then
        Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

    End If

    ' Avanzar al siguiente mapa
    Call FrmMain.NextMap
    Exit Sub
ErrorHandler:
    MsgBox "Error en ListadoNpcs_Timer: " & Err.Description, vbCritical
    ' Proceder a cerrar el archivo y deshabilitar la tarea si ocurre un error
    Close #handle
    ListadoNPCs.Enabled = False

End Sub

Private Sub EscribirEnArchivo(ByVal linea As String)
        ' Función para escribir la línea en el archivo
100     Print #handle, linea

End Sub

Private Sub SaveallMapaFix_Timer()
    On Error GoTo ErrorHandler

    ' Verificar y registrar la información de sonidos
    If OptInformarSonidos.Value = True Then
        VerificarSonidos

    End If

    ' Verificar errores en el mapa
    If OptVerError.Value = True Then
        VerificarErroresMapa

    End If

    ' Si el mapa no está visible, finalizar la tarea
    If Not FrmMain.MapPest(5).Visible Then
        FinalizarTarea
        Exit Sub

    End If

    ' Si el mapa ha sido modificado, guardarlo
    If MapInfo.Changed = 1 Then
        Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

    End If

    ' Abrir el siguiente mapa o volver a abrir el mapa si está marcado para solo mapa
    If chkSoloMapa.Value = 0 Then
        Call FrmMain.NextMap
    Else
        modMapIO.AbrirMapa PATH_Save & FrmMain.MapPest(4).Caption & ".csm"
        FinalizarTarea
        Exit Sub

    End If

    Exit Sub
ErrorHandler:
    MsgBox "Error: " & Err.Description & " en la subrutina SaveallMapaFix_Timer", vbCritical
    ' Aquí podrías hacer otras acciones como registrar el error o finalizar la tarea
    FinalizarTarea

End Sub

Private Sub VerificarSonidos()

        ' Verificar y registrar sonidos en el mapa
100     If FrmMain.TxtWav.Text <> "" Then
102         Call ImprimirSonido("wav", FrmMain.TxtWav.Text)

        End If

104     If FrmMain.TxtMp3.Text <> "0" Then
106         Call ImprimirSonido("mp3", FrmMain.TxtMp3.Text)

        End If

108     If FrmMain.TxtMidi.Text <> "0" Then
110         Call ImprimirSonido("midi", FrmMain.TxtMidi.Text)

        End If

End Sub

Private Sub ImprimirSonido(tipo As String, sonido As String)
        ' Función para imprimir el mensaje del sonido
100     Print #handle, FrmMain.MapPest(4).Caption & " ::: Este mapa tiene Sonido ambiente y es " & tipo & " " & sonido

End Sub

Private Sub VerificarErroresMapa()

        ' Verificar si el mapa tiene nombre
100     If FrmMain.txtnamemapa.Text = "" Then
102         Print #handle, FrmMain.MapPest(4).Caption & " ::: Este mapa no tiene Nombre."

        End If

        ' Verificar clima para "CAMPO de Bosque"
104     If FrmMain.txtMapZona.Text = "CAMPO" And FrmMain.txtMapTerreno.Text = "BOSQUE" Then
106         If FrmMain.check1.Value = 0 Then
108             Print #handle, FrmMain.MapPest(4).Caption & " ::: Este mapa es Campo de Bosque y no llueve?"
110             Print #handle, FrmMain.MapPest(4).Caption & " ::: Debería tener luz climática?"

            End If

        End If

        ' Verificar clima para "CAMPO con Nieve"
112     If FrmMain.txtMapZona.Text = "CAMPO" And FrmMain.txtMapTerreno.Text = "NIEVE" Then
114         If FrmMain.Check2.Value = 0 Then
116             Print #handle, FrmMain.MapPest(4).Caption & " ::: Este mapa es Campo con Nieve y no cae Nieve?"

            End If

        End If

        ' Verificar si el mapa es un "DUNGEON" y si llueve
118     If FrmMain.txtMapZona.Text = "DUNGEON" And FrmMain.check1.Value = 1 Then
120         Print #handle, FrmMain.MapPest(4).Caption & " ::: Este mapa es Dungeon y llueve"

        End If

        ' Verificar nivel máximo y mapa de salida
122     If FrmMain.lvlMax > 0 Then
124         If FrmMain.OutMap = 0 Then
126             Print #handle, FrmMain.MapPest(4).Caption & " ::: Nivel Máximo = " & FrmMain.lvlMax & " y no tiene Mapa de salida."
            Else
128             VerificarRangoSalida ' Verificar si la salida está dentro del rango permitido

            End If

        End If

End Sub

Private Sub VerificarRangoSalida()
        ' Definir BordeX y BordeY si no están definidas previamente
        Dim BordeX As Integer
        Dim BordeY As Integer
        ' Inicializar las variables BordeX y BordeY
100     BordeX = 11  ' Ajusta este valor según tus necesidades
102     BordeY = 8  ' Ajusta este valor según tus necesidades

        ' Verificar el rango de salida del mapa
104     If FrmMain.OutX.Text < XMinMapSize + (BordeX + 2) Then
106         Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Salida por Nivel Máximo al mapa " & FrmMain.OutMap.Text & " pero X está fuera de rango"

        End If

108     If FrmMain.OutX.Text > XMaxMapSize - (BordeX + 2) Then
110         Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Salida por Nivel Máximo al mapa " & FrmMain.OutMap.Text & " pero X está fuera de rango"

        End If

112     If FrmMain.OutY.Text < YMinMapSize + (BordeY + 2) Then
114         Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Salida por Nivel Máximo al mapa " & FrmMain.OutMap.Text & " pero Y está fuera de rango"

        End If

116     If FrmMain.OutY.Text > YMaxMapSize - (BordeY + 2) Then
118         Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Salida por Nivel Máximo al mapa " & FrmMain.OutMap.Text & " pero Y está fuera de rango"

        End If

End Sub

Private Sub FinalizarTarea()
        ' Finalizar la tarea, deshabilitar el botón y cerrar el archivo
100     SaveallMapaFix.Enabled = False
102     MsgBox "Tarea finalizada"
104     Close #handle

End Sub

Public Sub HogarLeña(ByVal X As Integer, ByVal y As Integer, ByVal grafico As Long, ByVal part As Long)

        '*********************************************************************
        ' Hogar a leña de casas grh 2407,2408 by ReyarB
        '*********************************************************************
        ' Verifica si el gráfico es el esperado y si el trigger es menor que 50
100     If ((MapData(X, y).Graphic(3).grhindex = 2407 Or MapData(X, y).Graphic(3).grhindex = 2408) And MapData(X, y).Trigger < 50) Then

            ' Verifica si las casas están activadas
102         If FrmRender.chkCasas.Value = 1 Then
                ' Verifica y actualiza la partícula en la posición (X, y)
104             Call VerificarYActualizarParticula(X, y, 250)
                ' Verifica y actualiza la partícula en la posición (X, y - 4)
106             Call VerificarYActualizarParticula(X, y - 4, 180)
            Else
                ' Si no está activada la opción de casas, se imprimen los mensajes correspondientes
108             Call VerificarYMostrarFaltaParticula(X, y, 250)
110             Call VerificarYMostrarFaltaParticula(X, y - 4, 180)

            End If

        End If

End Sub

' Función para verificar y actualizar la partícula en la posición especificada
Private Sub VerificarYActualizarParticula(ByVal X As Integer, _
                                          ByVal y As Integer, _
                                          ByVal partIndex As Long)

100     If MapData(X, y).particle_Index <> partIndex Then
102         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = " & partIndex
104         MapData(X, y).particle_Index = partIndex
106         MapInfo.Changed = 1

        End If

End Sub

' Función para mostrar si falta una partícula en la posición especificada
Private Sub VerificarYMostrarFaltaParticula(ByVal X As Integer, _
                                            ByVal y As Integer, _
                                            ByVal partIndex As Long)

100     If MapData(X, y).particle_Index <> partIndex Then
102         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: FALTA la Particula = " & partIndex

        End If

End Sub

Public Sub VerMapaArriba()
        Dim xmap As Integer
        Dim ymap As Integer
        ' Definir la posición inicial en Y del mapa (10)
100     ymap = 10

        ' Iterar en el rango de X (desde 14 hasta 87)
102     For xmap = 14 To 87

            ' Verificar si hay un traslado en la casilla actual (xmap, ymap)
104         If MapData(xmap, ymap).TileExit.Map > 0 Then
                ' Si hay un traslado, establecer MapSup a 1 y salir del ciclo
106             MapSup = 1
                Exit For
            Else

                ' Si no hay traslado, puedes imprimir un mensaje de depuración si lo deseas
                ' Debug.Print "No hay traslados en la casilla: " & xmap & "," & ymap
            End If

108     Next xmap

End Sub

Private Sub Puertatipo2(ByVal X As Integer, _
                        ByVal y As Integer, _
                        ByVal ObjetoType As Integer, _
                        ByVal SuptipoObj As Integer)

100     If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, y).OBJInfo.objindex).Subtipo = 2 Then

            ' Verificar si está dentro de los límites del mapa
102         If X > XMinMapSize And X < XMaxMapSize And y > YMinMapSize And y < YMaxMapSize Then
                ' Verificación de bloqueos en las posiciones alrededor de X, y
104             Call VerificarBloqueo(X + 2, y - 1, 1, "FALTA BLOQUEO TOTAL")
106             Call VerificarBloqueo(X - 2, y - 1, 1, "FALTA BLOQUEO TOTAL")

                ' Verificar si la puerta está cerrada y realizar bloqueos parciales si es necesario
108             If ObjData(MapData(X, y).OBJInfo.objindex).Cerrada = 1 Then
110                 Call VerificarBloqueo(X - 1, y - 1, 1, "FALTA BLOQUEO PARCIAL")
112                 Call VerificarBloqueo(X, y - 1, 1, "FALTA BLOQUEO PARCIAL")
114                 Call VerificarBloqueo(X + 1, y - 1, 1, "FALTA BLOQUEO PARCIAL")
116                 Call VerificarBloqueo(X - 1, y, 4, "FALTA BLOQUEO PARCIAL")
118                 Call VerificarBloqueo(X, y, 4, "FALTA BLOQUEO PARCIAL")
120                 Call VerificarBloqueo(X + 1, y, 4, "FALTA BLOQUEO PARCIAL")
                Else
                    ' Si la puerta no está cerrada, solo verificar si hay bloqueo parcial
122                 Call VerificarBloqueo(X, y - 1, 1, "HAY BLOQUEO PARCIAL")
124                 Call VerificarBloqueo(X - 1, y - 1, 1, "HAY BLOQUEO PARCIAL")
126                 Call VerificarBloqueo(X - 1, y, 4, "HAY BLOQUEO PARCIAL")
128                 Call VerificarBloqueo(X + 1, y - 1, 1, "HAY BLOQUEO PARCIAL")
130                 Call VerificarBloqueo(X + 1, y, 4, "HAY BLOQUEO PARCIAL")
132                 Call VerificarBloqueo(X, y, 4, "HAY BLOQUEO PARCIAL")

                End If

            End If

        End If

End Sub

' Función para verificar y actualizar el bloqueo en las posiciones alrededor de X, y
Private Sub VerificarBloqueo(ByVal X As Integer, _
                             ByVal y As Integer, _
                             ByVal tipoBloqueo As Long, _
                             ByVal mensaje As String)

100     If (MapData(X, y).Blocked And tipoBloqueo) = 0 Then
102         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: " & mensaje
104         MapData(X, y).Blocked = MapData(X, y).Blocked Or tipoBloqueo
106         MapInfo.Changed = 1

        End If

End Sub

Private Sub FloresPlantas(ByVal X As Integer, ByVal y As Integer)
        Dim iz As Integer

        ' Verificar y actualizar bloqueo en las posiciones alrededor de X, y
100     If FrmRender.chkArboles.Value = 1 Then
            ' Verificar Bloqueo en el Norte, Este, Oeste
102         iz = 0

104         If FrmRender.IsNorte(X, y - 1) Then iz = iz + Norte
106         If FrmRender.IsEste(X + 1, y) Then iz = iz + Este
108         If FrmRender.IsOeste(X - 1, y) Then iz = iz + Oeste
            ' Llamar a la función para verificar y actualizar bloqueo
110         Call VerificarYActualizarBloqueo(X, y, 1 + iz, MapData(X, y).Graphic(3).grhindex)
            ' Verificar Bloqueo en el Sur
112         iz = 0

114         If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
116         If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
118         If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este
            ' Llamar a la función para verificar y actualizar bloqueo
120         Call VerificarYActualizarBloqueo(X, y + 1, 4 + iz, MapData(X, y).Graphic(3).grhindex)
        Else
            ' Si no está activado, aplicar el bloqueo sin la verificación adicional
122         iz = 0

124         If FrmRender.IsNorte(X, y - 1) Then iz = iz + Norte
126         If FrmRender.IsEste(X + 1, y) Then iz = iz + Este
128         If FrmRender.IsOeste(X - 1, y) Then iz = iz + Oeste
            ' Llamar a la función para verificar y actualizar bloqueo
130         Call VerificarYActualizarBloqueo(X, y, 1 + iz, MapData(X, y).Graphic(3).grhindex)
            ' Verificar Bloqueo en el Sur
132         iz = 0

134         If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
136         If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
138         If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este
            ' Llamar a la función para verificar y actualizar bloqueo
140         Call VerificarYActualizarBloqueo(X, y + 1, 4 + iz, MapData(X, y).Graphic(3).grhindex)

        End If

End Sub

' Nueva función para verificar y actualizar bloqueo
Private Sub VerificarYActualizarBloqueo(ByVal X As Integer, _
                                        ByVal y As Integer, _
                                        ByVal bloqueo As Long, _
                                        ByVal grhindex As Long)

100     If (MapData(X, y).Blocked <> bloqueo) And Not MapData(X, y).Blocked = 15 Then
102         MapData(X, y).Blocked = bloqueo
104         MapInfo.Changed = 1
106         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Grafico: " & X & ", " & y & " :::: Faltaba Bloqueo " & grhindex & " ya fue puesto."

        End If

End Sub

Private Sub NPCsBordes(ByVal X As Integer, ByVal y As Integer) 'Mapa completo
        ' Definir los límites para bordes
100     Dim BordeX As Integer: BordeX = 11
102     Dim BordeY As Integer: BordeY = 8

        ' Recorrer el mapa completo
104     For y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize

                ' Remplazar gráficos 4x4
108             If FrmRender.chkRemplazobloqdegrh.Value = 1 Then
110                 Call ReemplazarGrficos(X, y)

                End If

                ' Quitar NPCs, Objetos y Translados en los bordes exteriores
112             If (X < 12 Or X > 88 Or y < 10 Or y > 91) Then
114                 Call EliminarElementosFueraDelMapa(X, y)

                End If

116         Next X
118     Next y

End Sub

' Subprocedimiento para reemplazar gráficos
Private Sub ReemplazarGrficos(ByVal X As Integer, ByVal y As Integer)
        Dim PrimerGraficoOLD As Long
        Dim PrimerGraficoNEW As Long
        Dim igraf            As Integer
100     PrimerGraficoOLD = txtPrimergrh.Text
102     PrimerGraficoNEW = Primergrhnuevo

        ' Iterar sobre los gráficos
104     For igraf = 0 To 15

106         If MapData(X, y).Graphic(1).grhindex = (PrimerGraficoOLD + igraf) Then
108             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición camino : " & X & ", " & y & " ; " & MapData(X, y).Graphic(1).grhindex
110             MapData(X, y).Graphic(1).grhindex = 0
112             MapData(X, y).Graphic(3).grhindex = (PrimerGraficoNEW + igraf)
114             MapInfo.Changed = 1

            End If

116     Next igraf

End Sub

' Subprocedimiento para eliminar NPCs, objetos y translados en los bordes exteriores
Private Sub EliminarElementosFueraDelMapa(ByVal X As Integer, ByVal y As Integer)

        ' Eliminar NPCs
100     If MapData(X, y).NPCIndex > 0 Then
102         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del NPC: " & X & ", " & y & " :::: Saco el NPC fuera del Mapa." & MapData(X, y).NPCIndex
104         EraseChar MapData(X, y).CharIndex
106         MapData(X, y).NPCIndex = 0
108         MapInfo.Changed = 1

        End If

        ' Eliminar Translado
110     If MapData(X, y).TileExit.Map > 0 Then
112         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del transaldo fuera del mapa: " & X & ", " & y & " :::: Translado a :" & MapData(X, y).TileExit.Map & ", " & MapData(X, y).TileExit.X & ", " & MapData(X, y).TileExit.y & " Eliminado"
114         MapData(X, y).TileExit.Map = 0
116         MapData(X, y).TileExit.X = 0
118         MapData(X, y).TileExit.y = 0
120         MapInfo.Changed = 1

        End If

        ' Eliminar Triggers
122     If MapData(X, y).Trigger > 0 Then
124         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Trigger fuera del mapa: " & X & ", " & y & " :::: Trigger's :" & MapData(X, y).Trigger & " Eliminado"
126         MapData(X, y).Trigger = 0
128         MapInfo.Changed = 1

        End If

End Sub

Private Sub ProcesarMapa(ByVal mapaNombre As String, _
                         Optional eliminarNoUtilizados As Boolean = False)
        On Error GoTo ErrorHandler
        ' Construir la ruta completa del archivo del mapa
        Dim rutaMapa As String
100     rutaMapa = App.Path & "\..\Recursos\Mapas\mapa" & mapaNombre & ".csm"
        ' Llamar a la función MapaV2_Cargar para cargar los datos del mapa
102     MapaV2_Cargar rutaMapa
        ' Crear una lista para almacenar los grhIndex en uso
        Dim grhIndices   As New Collection
        Dim grhIndexdata As Long
        Dim X            As Integer, y As Integer, i As Integer

        ' Iterar sobre la matriz MapData para encontrar los gráficos en uso
104     For y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize
108             For i = 1 To 4
110                 grhIndexdata = MapData(X, y).Graphic(i).grhindex

112                 If grhIndexdata > 0 Then
                        ' Agregar el grhIndex a la colección si no está presente
                        On Error Resume Next
114                     grhIndices.Add grhIndexdata, CStr(grhIndexdata)
                        On Error GoTo 0

                    End If

116             Next i
118         Next X
120     Next y

        ' Ordenar los grhIndices numéricamente
        Dim sortedGrhIndices() As Long
122     ReDim sortedGrhIndices(grhIndices.Count - 1)
        Dim Index As Integer

124     For Index = 1 To grhIndices.Count
126         sortedGrhIndices(Index - 1) = grhIndices(Index)
128     Next Index

130     Call QuickSort(sortedGrhIndices, LBound(sortedGrhIndices), UBound(sortedGrhIndices))
        ' Convertir la colección ordenada a una cadena
        Dim grhEnUso As String
132     grhEnUso = ""

134     For Index = LBound(sortedGrhIndices) To UBound(sortedGrhIndices)
136         grhEnUso = grhEnUso & "Grh" & sortedGrhIndices(Index) & "=" & vbCrLf
138     Next Index

        ' Guardar los grhIndex en uso en un archivo temporal
        Dim rutaTempGrhEnUso As String
140     rutaTempGrhEnUso = App.Path & "\..\Recursos\init\temp_grh_en_uso.txt"
142     Call GuardarTextoEnArchivo(rutaTempGrhEnUso, grhEnUso)

        ' Si se desea eliminar gráficos no utilizados
144     If eliminarNoUtilizados Then
            ' Filtrar el contenido de graficos.txt para eliminar los gráficos que no están en uso en este mapa
            Dim contenidoTemp As String
146         contenidoTemp = LeerArchivo(rutaTempGrhEnUso)
            ' Filtrar el contenido de graficos.txt
            Dim rutaGraficos As String
148         rutaGraficos = App.Path & "\..\Recursos\init\graficos.txt"
            Dim contenido As String
150         contenido = LeerArchivo(rutaGraficos)
            Dim lineas()       As String
            Dim nuevoContenido As String
            Dim lineaTemp      As Variant
            Dim clave          As Variant

152         If Len(contenido) > 0 Then
154             lineas = Split(contenido, vbCrLf)
156             nuevoContenido = ""

158             For Each lineaTemp In lineas

160                 If Trim(lineaTemp) <> "" Then
                        Dim prefijoLinea As String
162                     prefijoLinea = Left(lineaTemp, InStr(lineaTemp, "=") - 1)
                        Dim encontrado As Boolean
164                     encontrado = False

166                     For Each clave In Split(contenidoTemp, vbCrLf)

                            Dim prefijoClave As String
168                         prefijoClave = Left(clave, InStr(clave, "=") - 1)

170                         If Trim(prefijoLinea) = Trim(prefijoClave) Then
172                             encontrado = True
                                Exit For

                            End If

174                     Next clave

176                     If Not encontrado Then
178                         nuevoContenido = nuevoContenido & lineaTemp & vbCrLf

                        End If

                    End If

180             Next lineaTemp

                ' Escribir el contenido actualizado de vuelta al archivo graficos.txt
182             Call GuardarTextoEnArchivo(rutaGraficos, nuevoContenido)

            End If

        End If

184     MsgBox "Proceso completado."
        Exit Sub
ErrorHandler:
186     MsgBox "Se produjo un error: " & Err.Description, vbCritical, "Error"

End Sub

' Función para leer el contenido de un archivo
Private Function LeerArchivo(rutaArchivo As String) As String
        On Error GoTo ErrorHandler
        Dim contenido As String
        Dim handle    As Integer
100     handle = FreeFile
102     Open rutaArchivo For Input As #handle
104     contenido = Input(LOF(handle), #handle)
106     Close #handle
108     LeerArchivo = contenido
        Exit Function
ErrorHandler:
110     MsgBox "Error al leer el archivo: " & rutaArchivo, vbCritical, "Error"
112     LeerArchivo = ""

End Function

' Función para guardar texto en un archivo
Private Sub GuardarTextoEnArchivo(rutaArchivo As String, texto As String)
        On Error GoTo ErrorHandler
        Dim handle As Integer
100     handle = FreeFile
102     Open rutaArchivo For Output As #handle
104     Print #handle, texto
106     Close #handle
        Exit Sub
ErrorHandler:
108     MsgBox "Error al guardar el archivo: " & rutaArchivo, vbCritical, "Error"

End Sub
