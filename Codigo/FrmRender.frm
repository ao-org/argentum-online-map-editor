VERSION 5.00
Begin VB.Form FrmRender 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   10155
   ClientLeft      =   8460
   ClientTop       =   3210
   ClientWidth     =   12390
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   677
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   826
   Visible         =   0   'False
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
      Left            =   9240
      TabIndex        =   22
      Top             =   1560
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
      Left            =   9840
      TabIndex        =   21
      Top             =   3720
      Width           =   2055
   End
   Begin VB.OptionButton OptMapasMundo 
      BackColor       =   &H80000016&
      Caption         =   "Mapas Grandes"
      Height          =   255
      Left            =   10920
      TabIndex        =   20
      Top             =   3240
      Width           =   1575
   End
   Begin VB.OptionButton OptMinimapasWE 
      BackColor       =   &H80000016&
      Caption         =   "MapaMundo WE"
      Height          =   255
      Left            =   9240
      TabIndex        =   19
      Top             =   3240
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
      Width           =   2295
   End
   Begin VB.Timer ListadoNPCs 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   3480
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
      Left            =   9240
      TabIndex        =   16
      Top             =   1080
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
      Left            =   9240
      TabIndex        =   13
      Top             =   600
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
      Left            =   9240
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
      Left            =   9240
      TabIndex        =   3
      Top             =   3960
      Width           =   3015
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
      Left            =   9240
      TabIndex        =   2
      Top             =   4920
      Width           =   3015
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
      Left            =   9240
      TabIndex        =   1
      Top             =   5520
      Width           =   3015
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
      Left            =   9240
      TabIndex        =   0
      Top             =   2040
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
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   600
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   480
      Width           =   9000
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
         Left            =   5040
         TabIndex        =   41
         Top             =   3600
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox Primergrhnuevo 
         Height          =   285
         Left            =   7080
         TabIndex        =   40
         Text            =   "0"
         Top             =   4560
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox txtPrimergrh 
         Height          =   285
         Left            =   7080
         TabIndex        =   38
         Text            =   "0"
         Top             =   4080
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
         Left            =   5760
         TabIndex        =   39
         Top             =   4560
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.Label lblPrimerGRH 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Primer GRH a remplazar"
         Height          =   195
         Left            =   5040
         TabIndex        =   37
         Top             =   4080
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

Private Function ReadNumbersFromIni(ByVal iniFilePath As String) As Long()

        Dim sectionName     As String

        Dim keyName         As String

        Dim DefaultValue    As String

        Dim returnedString  As String

        Dim numberStrings() As String

        Dim numbers()       As Long

        Dim i               As Long

100     sectionName = "Numeros"
102     keyName = "Valores"
104     DefaultValue = ""

106     returnedString = ReadIniFile(sectionName, keyName, DefaultValue, iniFilePath)
108     numberStrings = Split(returnedString, ",")
110     ReDim numbers(0 To UBound(numberStrings))

112     If IsNumeric(Trim(numberStrings(i))) Then
114         numbers(i) = CLng(Trim(numberStrings(i)))
        Else
            ' Depurar el valor en el índice problemático
116         Debug.Print "Valor problemático en el índice " & i & ": " & numberStrings(i)

            ' Asignar un valor predeterminado o manejar el error según sea necesario
            'numbers(i) = 0 ' Valor predeterminado en caso de error
        End If

118     ReadNumbersFromIni = numbers

End Function

'Private Function ReadNumbersFromIniDos(ByVal iniFilePath As String) As Long()
'    Dim sectionName As String
'    Dim keyName As String
'    Dim DefaultValue As String
'    Dim returnedStringDos As String
'    Dim numberStringsDos() As String
'    Dim numbers() As Long
'    Dim i As Long
'
'    sectionName = "Numeros"
'    keyName = "Valores"
'    DefaultValue = ""
'
'    returnedStringDos = ReadIniFile(sectionName, keyName, DefaultValue, iniFilePath)
'    numberStringsDos = Split(returnedStringDos, ",")
'    ReDim numbers(0 To UBound(numberStringsDos))
'
'        If IsNumeric(Trim(numberStringsDos(i))) Then
'            numbers(i) = CLng(Trim(numberStringsDos(i)))
'        Else
'            ' Depurar el valor en el índice problemático
'            Debug.Print "Valor problemático en el índice " & i & ": " & numberStringsDos(i)
'            ' Asignar un valor predeterminado o manejar el error según sea necesario
'            'numbers(i) = 0 ' Valor predeterminado en caso de error
'        End If
'
'    ReadNumbersFromIniDos = numbers
'End Function
'Private Function ReadNumbersFromIniTres(ByVal iniFilePath As String) As Long()
'    Dim sectionName As String
'    Dim keyName As String
'    Dim DefaultValue As String
'    Dim returnedStringTres As String
'    Dim numberStringsTres() As String
'    Dim numbers() As Long
'    Dim i As Long
'
'    sectionName = "Numeros"
'    keyName = "Valores"
'    DefaultValue = ""
'
'    returnedStringTres = ReadIniFile(sectionName, keyName, DefaultValue, iniFilePath)
'    numberStringsTres = Split(returnedStringTres, ",")
'    ReDim numbers(0 To UBound(numberStringsTres))
'
'        If IsNumeric(Trim(numberStringsTres(i))) Then
'            numbers(i) = CLng(Trim(numberStringsTres(i)))
'        Else
'            ' Depurar el valor en el índice problemático
'            Debug.Print "Valor problemático en el índice " & i & ": " & numberStringsTres(i)
'            ' Asignar un valor predeterminado o manejar el error según sea necesario
'            'numbers(i) = 0 ' Valor predeterminado en caso de error
'        End If
'
'    ReadNumbersFromIniTres = numbers
'End Function
Private Function ReadIniFile(ByVal Section As String, _
                             ByVal key As String, _
                             ByVal DefaultValue As String, _
                             ByVal FileName As String) As String

        Dim ReturnValue As String * 255

        Dim Length      As Long

100     Length = GetPrivateProfileString(Section, key, DefaultValue, ReturnValue, 255, FileName)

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

100     If MapInfo.Changed = 1 Then
102         If MsgBox("Este mapa fue modificado. ¿Guardo los cambios?", vbYesNo, "Reparar") = vbYes Then
104             Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
            Else
                Exit Sub

            End If

        End If
   
        Dim FileName As String
    
106     If chkSoloMapa.Value = 0 Then
108         FileName = PATH_Save & NameMap_Save & "1.csm"
        Else
110         FileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

        End If

112     If FileExist(FileName, vbArchive) = False Then
114         Unload Me
116         MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If
    
        'FrmRender.Height = 2900
118     FrmRender.Top = 2900
    
120     Call AbrirMapa(FileName)
    
122     SaveallMapaFix.Enabled = True
    
124     handle = FreeFile

126     If Dir(App.Path & "\errores.txt", vbArchive) <> "" Then
128         Kill (App.Path & "\errores.txt")

        End If

130     Open App.Path & "\errores.txt" For Append As #handle

End Sub

Private Sub cmdBuscarErrores_Click()

100     If MapInfo.Changed = 1 Then
102         If MsgBox("Este mapa fue modificado. ¿Guardo los cambios?", vbYesNo, "Reparar") = vbYes Then
104             Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
            Else
                Exit Sub

            End If

        End If
   
        Dim FileName As String
    
106     If chkSoloMapa.Value = 0 Then
108         FileName = PATH_Save & NameMap_Save & "1.csm"
        Else
110         FileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

        End If

112     If FileExist(FileName, vbArchive) = False Then
114         Unload Me
116         MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If
    
        'FrmRender.Height = 2900
118     FrmRender.Top = 2900
    
120     Call AbrirMapa(FileName)
    
122     SaveAllErrores.Enabled = True
    
124     handle = FreeFile

126     If Dir(App.Path & "\errores.txt", vbArchive) <> "" Then
128         Kill (App.Path & "\errores.txt")

        End If

130     Open App.Path & "\errores.txt" For Append As #handle
    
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
108         FileName = PATH_Save & NameMap_Save & "1.csm"
        Else
110         FileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

        End If

112     If FileExist(FileName, vbArchive) = False Then
114         Unload Me
116         MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
            Exit Sub

        End If

118     If MapInfo.Changed = 1 Then
120         Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

        End If

122     Call AbrirMapa(FileName)
    
124     SaveAll.Enabled = True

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

    'Call FixMapas.FixAllErrores
    Dim X As Integer, y As Integer, BordeX As Integer, BordeY As Integer

    Call NPCsBordes(X, y)

    BordeX = 11
    BordeY = 8
    
    Dim iniFilePath1 As String

    Dim numbers1()   As Long
    
    Dim iniFilePath2 As String

    Dim numbers2()   As Long
    
    Dim iniFilePath3 As String

    Dim numbers3()   As Long

    ' Ruta del primer archivo INI
    iniFilePath1 = (App.Path & "\BloqEnXY.ini")
    
    ' Ruta del segundo archivo INI
    iniFilePath2 = (App.Path & "\BloqGrafXY.ini")
    
    ' Ruta del segundo archivo INI
    iniFilePath3 = (App.Path & "\BloqEnXYEspeciales.ini")
    
    ' Leer los números del primer archivo INI
    numbers1 = ReadNumbersFromIni(iniFilePath1)
    
    ' Leer los números del segundo archivo INI
    numbers2 = ReadNumbersFromIni(iniFilePath2)
        
    ' Leer los números del tercer archivo INI
    numbers3 = ReadNumbersFromIni(iniFilePath3)
    
    Dim validGrhIndex() As Long

    validGrhIndex = numbers1
    
    Dim validGrhIndexDoble() As Long

    validGrhIndexDoble = numbers2

    Dim validGrhIndexTriple() As Long

    validGrhIndexTriple = numbers3
    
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

            Call ModParticulas.FixLuces(X, y, handle, MapData(X, y).luz.Rango, MapData(X, y).luz.color, MapData(X, y).Graphic(3).grhindex, MapData(X, y).particle_Index)
            
            ModCasas.FixCasas X, y, handle, Norte, Sur, Este, Oeste

            'Call cabañas(X, y, MapData(X, y).Graphic(3).grhindex)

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
                                    MapData(X - 1, y).Blocked = 16
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X - 1, y + 1).Blocked <> 0 Then
                                    MapData(X - 1, y + 1).Blocked = 16
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: BLOQUEO 16"
                                    MapInfo.Changed = 1

                                End If

                                If MapData(X, y + 1).Blocked <> 0 Then
                                    MapData(X, y + 1).Blocked = 16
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
                If (ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 And (MapData(X, y).Graphic(3).grhindex > 0)) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Saco Árbol con doble Grafico :" & MapData(X, y).Graphic(3).grhindex
                        MapData(X, y).Graphic(3).grhindex = 0
                        MapInfo.Changed = 1
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Árbol con doble Grafico " & MapData(X, y).Graphic(3).grhindex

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
                Else
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: BLOQUEO 16"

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
            If FrmRender.chkBuscarGrafico.Value = 1 Then

                If MapData(X, y).Graphic(1).grhindex = txtBuscoGrafico.Text And chkCapa1.Value = 1 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: El Grh " & txtBuscoGrafico.Text & "  se encuentra en : " & X & ", " & y & " y en Capa 1"

                End If

                If MapData(X, y).Graphic(2).grhindex = txtBuscoGrafico.Text And chkCapa2.Value = 1 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: El Grh " & txtBuscoGrafico.Text & "  se encuentra en : " & X & ", " & y & " y en Capa 2"

                End If

                If MapData(X, y).Graphic(3).grhindex = txtBuscoGrafico.Text And chkCapa3.Value = 1 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: El Grh " & txtBuscoGrafico.Text & "  se encuentra en : " & X & ", " & y & " y en Capa 3"

                End If

                If MapData(X, y).Graphic(4).grhindex = txtBuscoGrafico.Text And chkCapa4.Value = 1 Then
                    Print #handle, FrmMain.MapPest(4).Caption & " ::: El Grh " & txtBuscoGrafico.Text & "  se encuentra en : " & X & ", " & y & " y en Capa 4"

                End If

            End If

            '******************************************************************************************
            'Bloq total en X-1, X, X+1, y en Y gregarlos en BloqEnXYEspeciales.ini
            '******************************************************************************************

            If IndexOf(validGrhIndexTriple, MapData(X, y).Graphic(3).grhindex) > -1 And MapData(X, y).Graphic(3).grhindex <> 0 Then
            
                If MapData(X - 1, y).Blocked <> 15 Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X - 1, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición Sin bloqueo  : " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición Sin bloqueo  : " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If
                
                If MapData(X, y).Blocked <> 15 Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición Sin bloqueo  : " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición Sin bloqueo  : " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If
            
                If MapData(X + 1, y).Blocked <> 15 Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X + 1, y).Blocked = 15
                        MapInfo.Changed = 1
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X & ", " & y & " :::: Faltaban bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex

                    End If

                End If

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
            If MapData(X, y).Graphic(3).grhindex = 12166 Or MapData(X, y).Graphic(3).grhindex = 12168 Or MapData(X, y).Graphic(3).grhindex = 12165 Or MapData(X, y).Graphic(3).grhindex = 12169 Then  'bloques de 4 y 3 arriba
                If Not FrmRender.IsBlock(X, y) Or Not FrmRender.IsBlock(X - 1, y) Or Not FrmRender.IsBlock(X + 1, y) Or Not FrmRender.IsBlock(X, y - 1) Or Not FrmRender.IsBlock(X - 1, y - 1) Or Not FrmRender.IsBlock(X + 1, y - 1) Or Not FrmRender.IsBlock(X + 2, y - 1) Or Not FrmRender.IsBlock(X - 2, y - 1) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1

                        If X - 1 > 0 And MapData(X - 1, y).Blocked = 0 Then MapData(X - 1, y).Blocked = 15
                        If X + 1 < 100 And MapData(X + 1, y).Blocked = 0 Then MapData(X + 1, y).Blocked = 15
                        If y - 1 > 0 And MapData(X, y - 1).Blocked = 0 Then MapData(X, y - 1).Blocked = 15
                        '                        If (X - 1 > 0 And y - 1 > 0) Then MapData(X - 1, y - 1).Blocked = 15
                        '                        If (X - 2 > 0 And y - 1 > 0) Then MapData(X - 2, y - 1).Blocked = 15
                        '                        If (X + 1 < 100 And y - 1 > 0) Then MapData(X + 1, y - 1).Blocked = 15
                        '                        If (X + 2 < 100 And y - 1 > 0) Then MapData(X + 2, y - 1).Blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X & ", " & y & " :::: Pinos del Polo Faltaban Bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else

                        If X - 1 > 0 And MapData(X - 1, y).Blocked = 0 Or X + 1 < 100 And MapData(X + 1, y).Blocked = 0 Or y - 1 > 0 And MapData(X, y - 1).Blocked = 0 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X - 1 & ", " & y & " :::: Pinos del Polo Faltan Bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & "."

                        End If

                        '                           If (X - 1 > 0 And y - 1 > 0) Then MapData(X - 1, y - 1).Blocked = 15
                        '                           If (X - 2 > 0 And y - 1 > 0) Then MapData(X - 2, y - 1).Blocked = 15
                        '                           If (X + 1 < 100 And y - 1 > 0) Then MapData(X + 1, y - 1).Blocked = 15
                        '                           If (X + 2 < 100 And y - 1 > 0) Then MapData(X + 2, y - 1).Blocked = 15
                    End If

                End If

            End If

            '**************************************************************************************************
            'Pinos del Polo
            '**************************************************************************************************
            If MapData(X, y).Graphic(3).grhindex = 12581 Or MapData(X, y).Graphic(3).grhindex = 12170 Or MapData(X, y).Graphic(3).grhindex = 12175 Then   'bloques de 3 y 3 arriba
                If Not FrmRender.IsBlock(X, y) Or Not FrmRender.IsBlock(X - 1, y) Or Not FrmRender.IsBlock(X + 1, y) Or Not FrmRender.IsBlock(X, y - 1) Or Not FrmRender.IsBlock(X - 1, y - 1) Or Not FrmRender.IsBlock(X + 1, y - 1) Then
                    If FrmRender.chkArboles.Value = 1 Then
                        MapData(X, y).Blocked = 15
                        MapInfo.Changed = 1

                        If X - 1 > 0 Then MapData(X - 1, y).Blocked = 15
                        If X + 1 < 100 Then MapData(X + 1, y).Blocked = 15
                        If y - 1 > 0 Then MapData(X, y - 1).Blocked = 15
                        If (X - 1 > 0 And y - 1 > 0) Then MapData(X - 1, y - 1).Blocked = 15
                        If (X + 1 < 100 And y - 1 > 0) Then MapData(X + 1, y - 1).Blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaban Bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
                    Else

                        If X - 1 > 0 Then MapData(X - 1, y).Blocked = 15
                        If X + 1 < 100 Then MapData(X + 1, y).Blocked = 15
                        If y - 1 > 0 Then MapData(X, y - 1).Blocked = 15
                        If (X - 1 > 0 And y - 1 > 0) Then MapData(X - 1, y - 1).Blocked = 15
                        If (X + 1 < 100 And y - 1 > 0) Then MapData(X + 1, y - 1).Blocked = 15
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaban Bloqueos al grafico " & MapData(X, y).Graphic(3).grhindex & "."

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
            'Arbol en su lugar solo grafico para mover
            '***********************************************************************************************************************************
            If (MapData(X, y).Graphic(3).grhindex >= 15108 And MapData(X, y).Graphic(3).grhindex <= 15110) Or MapData(X, y).Graphic(3).grhindex = 12731 Or MapData(X, y).Graphic(3).grhindex = 304 Or MapData(X, y).Graphic(3).grhindex = 305 Or MapData(X, y).Graphic(3).grhindex = 641 Or MapData(X, y).Graphic(3).grhindex = 644 Or _
               MapData(X, y).Graphic(3).grhindex = 735 Or MapData(X, y).Graphic(3).grhindex = 14972 Or MapData(X, y).Graphic(3).grhindex = 14973 Or MapData(X, y).Graphic(3).grhindex = 1121 Or MapData(X, y).Graphic(3).grhindex = 2931 Or (MapData(X, y).Graphic(3).grhindex = 1161 Or MapData(X, y).Graphic(3).grhindex = 1162) Or (MapData(X, y).Graphic(3).grhindex >= 1164 And MapData(X, y).Graphic(3).grhindex <= 1168) Or (MapData(X, y).Graphic(3).grhindex >= 7001 And MapData(X, y).Graphic(3).grhindex <= 7002) Or _
               (MapData(X, y).Graphic(3).grhindex >= 7222 And MapData(X, y).Graphic(3).grhindex <= 7226) Or MapData(X, y).Graphic(3).grhindex = 12309 Or (MapData(X, y).Graphic(3).grhindex >= 12582 And MapData(X, y).Graphic(3).grhindex <= 12586) Or _
               (MapData(X, y).Graphic(3).grhindex >= 12164 And MapData(X, y).Graphic(3).grhindex <= 12173) Or (MapData(X, y).Graphic(3).grhindex >= 12175 And MapData(X, y).Graphic(3).grhindex <= 12179) Or (MapData(X, y).Graphic(3).grhindex >= 14950 And MapData(X, y).Graphic(3).grhindex <= 14959) Or (MapData(X, y).Graphic(3).grhindex >= 14961 And MapData(X, y).Graphic(3).grhindex <= 14967) Or (MapData(X, y).Graphic(3).grhindex >= 14979 And MapData(X, y).Graphic(3).grhindex <= 14980) Or (MapData(X, y).Graphic(3).grhindex >= 14975 And MapData(X, y).Graphic(3).grhindex <= 14977) Or _
               (MapData(X, y).Graphic(3).grhindex >= 14983 And MapData(X, y).Graphic(3).grhindex <= 14988) Or MapData(X, y).Graphic(3).grhindex = 16833 Or MapData(X, y).Graphic(3).grhindex = 16834 Or _
               (MapData(X, y).Graphic(3).grhindex >= 26075 And MapData(X, y).Graphic(3).grhindex <= 26081) Or MapData(X, y).Graphic(3).grhindex = 26192 Or (MapData(X, y).Graphic(3).grhindex >= 32142 And MapData(X, y).Graphic(3).grhindex <= 32154) Or (MapData(X, y).Graphic(3).grhindex >= 32159 And MapData(X, y).Graphic(3).grhindex <= 32162) Or _
               (MapData(X, y).Graphic(3).grhindex >= 32343 And MapData(X, y).Graphic(3).grhindex <= 32352) Or (MapData(X, y).Graphic(3).grhindex >= 55626 And MapData(X, y).Graphic(3).grhindex <= 55634) Or (MapData(X, y).Graphic(3).grhindex >= 55636 And MapData(X, y).Graphic(3).grhindex <= 55640) Or MapData(X, y).Graphic(3).grhindex = 55642 Or _
               (MapData(X, y).Graphic(3).grhindex >= 50985 And MapData(X, y).Graphic(3).grhindex <= 50991) Or (MapData(X, y).Graphic(3).grhindex >= 2547 And MapData(X, y).Graphic(3).grhindex <= 2549) Or (MapData(X, y).Graphic(3).grhindex >= 6597 And MapData(X, y).Graphic(3).grhindex <= 6598) Or MapData(X, y).Graphic(3).grhindex = 50968 Then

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

    Dim X As Integer, y As Integer, BordeX As Integer, BordeY As Integer

    For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
        For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

            '*************************************************************************************************
            'Listado NPCs
            '*************************************************************************************************

            '                If MapData(X, y).NPCIndex >= 700 And MapData(X, y).NPCIndex <= 720 Then
            '                        Print #handle, FrmMain.MapPest(4).Caption & ";Posición;" & X & ", " & y & ";NPC Nº; " & MapData(X, y).NPCIndex & ";Nombre;" & NpcData(MapData(X, y).NPCIndex).Name
            '                End If

            If MapData(X, y).NPCIndex > 0 Then
                Print #handle, FrmMain.MapPest(4).Caption & ";Posición;" & X & ", " & y & ";NPC Nº; " & MapData(X, y).NPCIndex & ";Nombre;" & NpcData(MapData(X, y).NPCIndex).Name

            End If

            'End If

        Next

    Next

    Print #handle, FrmMain.MapPest(4).Caption & " ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::"

    If Not FrmMain.MapPest(5).Visible Then
        ListadoNPCs.Enabled = False
        Close #handle
        Exit Sub

    End If

    Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
    Call FrmMain.NextMap

End Sub

Public Sub SaveallMapaFix_Timer()

    Dim X As Integer, y As Integer, BordeX As Integer, BordeY As Integer

    '******************************************************************************************************
    'Errores de informacion en el mapa
    '******************************************************************************************************
    '                If FrmMain.BackUp.Value = 1 Then
    '                    FrmMain.BackUp.Value = 0
    '                    Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Saco el Back up de mapa."
    '                    MapInfo.Changed = 1
    '                End If

    '            If FrmMain.Seguro = 1 Then
    '                Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Mapas Seguros donde se permite /Sum a usuarios."
    '            End If

    If FrmMain.txtnamemapa.Text = "" Then
        Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa no tiene Nombre."

    End If

    If (FrmMain.txtMapZona.Text = "CAMPO" And FrmMain.txtMapTerreno.Text = "BOSQUE") And FrmMain.check1.Value = 0 Then
        Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa es Campo de Bosque y no llueve?"

        If FrmMain.check1.Value = 0 Then
            Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Deberia tener luz Climatica?"

        End If

    End If

    If (FrmMain.txtMapZona.Text = "CAMPO" And FrmMain.txtMapTerreno.Text = "NIEVE") And FrmMain.Check2.Value = 0 Then
        Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa es Campo con Nieve y no cae Nieve?"

    End If

    If FrmMain.txtMapZona.Text = "DUNGEON" And FrmMain.check1.Value = 1 Then
        Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Este mapa es dungueon y llueve"

    End If

    If FrmMain.lvlMax > 0 Then
        If FrmMain.OutMap = 0 Then
            Print #handle, FrmMain.MapPest(4).Caption & " ::: " & "Nivel Maximo = " & FrmMain.lvlMax & " y no tiene Mapa de salida."

        End If

    End If

    '************************************************************************************************************************
    'Telepransportar fuera del mapa
    '************************************************************************************************************************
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

    If Not FrmMain.MapPest(5).Visible Then
        SaveallMapaFix.Enabled = False
        Close #handle
        Exit Sub

    End If

    If MapInfo.Changed = 1 Then
        Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

    End If

    If chkSoloMapa.Value = 0 Then
        Call FrmMain.NextMap
    Else
        modMapIO.AbrirMapa PATH_Save & FrmMain.MapPest(4).Caption & ".csm"
        SaveallMapaFix.Enabled = False
        Close #handle
        Exit Sub

    End If

End Sub

Public Sub HogarLeña(ByVal X As Integer, ByVal y As Integer, ByVal grafico As Long, ByVal part As Long)

        '*********************************************************************
        'Hogar a leña de casas grh 2407,2408 by ReyarB
        '*********************************************************************
100     If ((MapData(X, y).Graphic(3).grhindex = 2407 Or MapData(X, y).Graphic(3).grhindex = 2408) And MapData(X, y).Trigger < 50) Then
102         If FrmRender.chkCasas.Value = 1 Then
104             If MapData(X, y).particle_Index <> 250 Then
106                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: Se puso la Particula = 250"
108                 MapData(X, y).particle_Index = 250
110                 MapInfo.Changed = 1

                End If

112             If MapData(X, y - 4).particle_Index <> 180 Then
114                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 4 & " :::: Se puso la Particula = 180"
116                 MapData(X, y - 4).particle_Index = 180
118                 MapInfo.Changed = 1

                End If

            Else

120             If MapData(X, y).particle_Index <> 250 Then
122                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y & " :::: FALTA la Particula = 250"

                End If

124             If MapData(X, y - 4).particle_Index <> 180 Then
126                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Particula: " & X & ", " & y - 4 & " :::: FALTA la Particula = 180"
128                 MapData(X, y - 4).particle_Index = 180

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

Private Sub Puertatipo2(ByVal X As Integer, _
                        ByVal y As Integer, _
                        ByVal ObjetoType As Integer, _
                        ByVal SuptipoObj As Integer)

        '*********************************************************************************************************
        ' Falta la IA
        '*********************************************************************************************************
100     If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, y).OBJInfo.objindex).Subtipo = 2 Then

102         If X > (XMinMapSize) And X < (XMaxMapSize) And y > (YMinMapSize) And y < (YMaxMapSize) Then

104             If Not FrmRender.IsBlock(X + 2, y - 1) And Not ((MapData(X + 2, y - 1).Blocked And 1) <> 0 And (MapData(X + 2, y + 2).Blocked And 4) <> 0) Then
106                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 2 & ", " & y - 1 & " :::: FALTA BLOQUEO TOTAL"

                End If

108             If Not FrmRender.IsBlock(X - 2, y - 1) And Not ((MapData(X - 2, y - 1).Blocked And 1) <> 0 And (MapData(X - 2, y + 2).Blocked And 4) <> 0) Then
110                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 2 & ", " & y - 1 & " :::: FALTA BLOQUEO TOTAL"

                End If

112             If ObjData(MapData(X, y).OBJInfo.objindex).Cerrada = 1 Then

114                 If (MapData(X - 1, y - 1).Blocked And 1) = 0 Then
116                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y - 1 & " :::: FALTA BLOQUEO PARCIAL"

                    End If

118                 If (MapData(X, y - 1).Blocked And 1) = 0 Then
120                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y - 1 & " :::: FALTA BLOQUEO PARCIAL"

                    End If

122                 If (MapData(X + 1, y - 1).Blocked And 1) = 0 Then
124                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y - 1 & " :::: FALTA BLOQUEO PARCIAL"

                    End If

126                 If (MapData(X - 1, y).Blocked And 4) = 0 Then
128                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: FALTA BLOQUEO PARCIAL"

                    End If

130                 If (MapData(X, y).Blocked And 4) = 0 Then
132                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: FALTA BLOQUEO PARCIAL"

                    End If

134                 If (MapData(X + 1, y).Blocked And 4) = 0 Then
136                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y & " :::: FALTA BLOQUEO PARCIAL"

                    End If

                Else

138                 If (MapData(X, y - 1).Blocked And 1) <> 0 Then
140                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y - 1 & " :::: HAY BLOQUEO PARCIAL"

                    End If

142                 If (MapData(X - 1, y - 1).Blocked And 1) <> 0 Then
144                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y - 1 & " :::: HAY BLOQUEO PARCIAL"

                    End If

146                 If (MapData(X - 1, y).Blocked And 4) <> 0 Then
148                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & y & " :::: HAY BLOQUEO PARCIAL"

                    End If

150                 If (MapData(X + 1, y - 1).Blocked And 1) <> 0 Then
152                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y - 1 & " :::: FALTA BLOQUEO PARCIAL"

                    End If

154                 If (MapData(X + 1, y).Blocked And 4) <> 0 Then
156                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & y & " :::: FALTA BLOQUEO PARCIAL"

                    End If

158                 If (MapData(X, y).Blocked And 4) <> 0 Then
160                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: HAY BLOQUEO PARCIAL"

                    End If

                End If

            End If

        End If

End Sub

Private Sub FloresPlantas(ByVal X As Integer, ByVal y As Integer)

100     If FrmRender.chkArboles.Value = 1 Then

102         iz = 0

104         If FrmRender.IsNorte(X, y - 1) Then iz = iz + Norte
106         If FrmRender.IsEste(X + 1, y) Then iz = iz + Este
108         If FrmRender.IsOeste(X - 1, y) Then iz = iz + Oeste

110         If (MapData(X, y).Blocked <> 1 + iz) Then
112             MapData(X, y).Blocked = 1 + iz
114             MapInfo.Changed = 1
116             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."

            End If

118         iz = 0

120         If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
122         If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
124         If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este

126         If (MapData(X, y + 1).Blocked <> 4 + iz) Then
128             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y + 1 & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
130             MapData(X, y + 1).Blocked = 4 + iz
132             MapInfo.Changed = 1

            End If

        Else
134         iz = 0

136         If FrmRender.IsNorte(X, y - 1) Then iz = iz + Norte
138         If FrmRender.IsEste(X + 1, y) Then iz = iz + Este
140         If FrmRender.IsOeste(X - 1, y) Then iz = iz + Oeste
142         If (MapData(X, y).Blocked <> 1 + iz) Then
144             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y & " :::: Falta Bloqueo " & MapData(X, y).Graphic(3).grhindex

            End If

146         iz = 0

148         If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
150         If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
152         If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este
154         If (MapData(X, y + 1).Blocked <> 4 + iz) Then
156             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Cartel: " & X & ", " & y + 1 & " :::: Falta Bloqueo " & MapData(X, y).Graphic(3).grhindex

            End If

        End If

End Sub

Private Sub NPCsBordes(ByVal X As Integer, ByVal y As Integer) 'Mapa completo

100     For y = YMinMapSize To YMaxMapSize
102         For X = XMinMapSize To XMaxMapSize

                '           **********************************************************************
                '             pongo grafico doble a arboles

                '            If MapData(X, y).OBJInfo.objindex Then
                '                If (ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 And (MapData(X, y).Graphic(3).grhindex = 0)) Then
                '                    If  frmrender.chkArboles.Value = 1 Then
                '                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Árbol con doble Grafico :" & MapData(X, y).Graphic(3).grhindex
                '                        MapData(X, y).Graphic(3).grhindex = MapData(X, y).ObjGrh.grhindex
                '                        MapInfo.Changed = 1
                '                    Else
                '                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Árbol Falta el doble Grafico " & MapData(X, y).Graphic(3).grhindex
                '
                '                    End If
                '                End If
                '            End If

                '            ********************************************************************
                'Remplaso Bloques  4*4
104             If FrmRender.chkRemplazobloqdegrh.Value = 1 Then

                    Dim igraf            As Integer

                    Dim PrimerGraficoOLD As Long

                    Dim PrimerGraficoNEW As Long

106                 PrimerGraficoOLD = txtPrimergrh.Text
108                 PrimerGraficoNEW = Primergrhnuevo

110                 For igraf = 0 To 15

112                     If MapData(X, y).Graphic(1).grhindex = (PrimerGraficoOLD + igraf) Then
114                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición camino : " & X & ", " & y & " ; " & MapData(X, y).Graphic(1).grhindex
116                         Debug.Print igraf
118                         MapData(X, y).Graphic(1).grhindex = 0
120                         MapData(X, y).Graphic(3).grhindex = (PrimerGraficoNEW + igraf)

122                         MapInfo.Changed = 1

                        End If

124                 Next igraf

                End If

                ' ** Quitar NPCs, Objetos y Translados en los Bordes Exteriores
126             If (X < 12 Or X > 88 Or y < 10 Or y > 91) Then
128                 If FrmRender.chkQuitarNPCs.Value = 1 Then

                        'Quitar NPCs
130                     If MapData(X, y).NPCIndex > 0 Then
132                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del NPC: " & X & ", " & y & " :::: Saco el NPC fuera del Mapa." & MapData(X, y).NPCIndex
134                         EraseChar MapData(X, y).CharIndex
136                         MapData(X, y).NPCIndex = 0
138                         MapInfo.Changed = 1

                        End If

                        ' Quitar Objetos
                        '                MapData(X, Y).OBJInfo.objindex = 0
                        '                MapData(X, Y).OBJInfo.Amount = 0
                        '                MapData(X, Y).ObjGrh.grhindex = 0
                        ' Quitar Translado
140                     If MapData(X, y).TileExit.Map > 0 Then
142                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del transaldo fuera del mapa: " & X & ", " & y & " :::: Translado a :" & MapData(X, y).TileExit.Map & ", " & MapData(X, y).TileExit.X & ", " & MapData(X, y).TileExit.y & " Eliminado"
144                         MapData(X, y).TileExit.Map = 0
146                         MapData(X, y).TileExit.X = 0
148                         MapData(X, y).TileExit.y = 0
150                         MapInfo.Changed = 1

                        End If

                        ' Quitar Triggers
152                     If MapData(X, y).Trigger > 0 Then
154                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del fuera del mapa: " & X & ", " & y & " :::: Trigger's :" & MapData(X, y).Trigger & " Eliminado"
156                         MapData(X, y).Trigger = 0
158                         MapInfo.Changed = 1

                        End If

                    Else

160                     If MapData(X, y).NPCIndex > 0 Then
162                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del NPC: " & X + 1 & ", " & y & " :::: NPC fuera del Mapa." & MapData(X, y).NPCIndex

                        End If

164                     If MapData(X, y).TileExit.Map > 0 Then
166                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del transaldo fuera del mapa: " & X & ", " & y & " :::: Translado a : & MapData(X, Y).TileExit.Map & ", " & MapData(X, Y).TileExit.X & ", " & MapData(X, Y).TileExit.Y"

                        End If

168                     If MapData(X, y).Trigger > 0 Then
170                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Trigger fuera del mapa: " & X & ", " & y & " :::: Trigger's :" & MapData(X, y).Trigger

                        End If

                    End If

                End If

172         Next X
174     Next y

End Sub

Private Sub cabañas(ByVal X As Integer, ByVal y As Integer, ByVal Grh As Long)

        '***************************************************************************************
        'Bloqeos Cabañas by ReyarB
        '***************************************************************************************
100     If FrmRender.chkCasas.Value = 1 Then
102         If MapData(X, y).Graphic(3).grhindex = 5307 Then
104             If MapData(X - 1, y + 1).Blocked <> 12 Or MapData(X - 1, y).Blocked <> 1 And Not MapData(X, y).Blocked = 15 Then
106                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & y + 1 & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
108                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
110                 MapData(X - 1, y + 1).Blocked = 12
112                 MapData(X - 1, y).Blocked = 1
114                 MapInfo.Changed = 1

                End If

            End If

        Else

116         If MapData(X - 1, y + 1).Blocked <> 12 Or MapData(X - 1, y).Blocked <> 1 And Not MapData(X, y).Blocked = 15 Then
118             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  Se puede entrar falta bloqueo en la Pared de la casa."

            End If

        End If

120     If FrmRender.chkCasas.Value = 1 Then
122         If MapData(X, y).Graphic(3).grhindex = 5309 Then
124             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X - 1, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X - 1, y - 2).Blocked <> 8 And Not MapData(X, y).Blocked = 15 Then
126                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

128                 If FrmRender.IsNorte(X, y - 3) Then iz = iz + Norte

130                 MapData(X, y).Blocked = 2
132                 MapData(X - 1, y).Blocked = 8
134                 MapData(X, y - 1).Blocked = 2
136                 MapData(X - 1, y - 1).Blocked = 8
138                 MapData(X, y - 2).Blocked = 2 + iz
140                 MapData(X - 1, y - 2).Blocked = 8

142                 MapInfo.Changed = 1

                End If

            End If

        Else

144         If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X - 1, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X - 1, y - 2).Blocked <> 8 And Not MapData(X, y).Blocked = 15 Then
146             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

            End If

        End If

148     If FrmRender.chkCasas.Value = 1 Then
150         If MapData(X, y).Graphic(3).grhindex = 5645 Then
152             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X - 1, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X - 1, y - 2).Blocked <> 8 And Not MapData(X, y).Blocked = 15 Then
154                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

156                 If FrmRender.IsNorte(X, y - 3) Then iz = iz + Norte

158                 MapData(X, y).Blocked = 2
160                 MapData(X - 1, y).Blocked = 8
162                 MapData(X, y - 1).Blocked = 2
164                 MapData(X - 1, y - 1).Blocked = 8
166                 MapData(X, y - 2).Blocked = 2 + iz
168                 MapData(X - 1, y - 2).Blocked = 8

170                 MapInfo.Changed = 1

                End If

            End If

        Else

172         If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X - 1, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X - 1, y - 2).Blocked <> 8 And Not MapData(X, y).Blocked = 15 Then
174             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

            End If

        End If

176     If FrmRender.chkCasas.Value = 1 Then
178         If MapData(X, y).Graphic(3).grhindex = 5643 Or MapData(X, y).Graphic(3).grhindex = 5847 Then
180             If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X - 1, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X - 1, y - 2).Blocked <> 8 And Not MapData(X, y).Blocked = 15 Then
182                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

184                 If FrmRender.IsNorte(X - 1, y - 3) Then iz = iz + Norte

186                 MapData(X, y).Blocked = 2
188                 MapData(X - 1, y).Blocked = 8
190                 MapData(X, y - 1).Blocked = 2
192                 MapData(X - 1, y - 1).Blocked = 8
194                 MapData(X, y - 2).Blocked = 2
196                 MapData(X - 1, y - 2).Blocked = 8 + iz

198                 MapInfo.Changed = 1

                End If

            End If

        Else

200         If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X - 1, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X - 1, y - 2).Blocked <> 8 And Not MapData(X, y).Blocked = 15 Then
202             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

            End If

        End If

204     If FrmRender.chkCasas.Value = 1 Then
206         If MapData(X, y).Graphic(3).grhindex = 5682 Then
208             If MapData(X, y).Blocked <> 1 Or MapData(X - 1, y + 1).Blocked <> 4 And Not MapData(X, y).Blocked = 15 Then
210                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
212                 MapData(X, y).Blocked = 1
214                 MapData(X, y + 1).Blocked = 4
216                 MapData(X - 1, y).Blocked = 1
218                 MapData(X - 1, y + 1).Blocked = 4

220                 MapInfo.Changed = 1

                End If

            End If

        Else

222         If MapData(X, y).Blocked <> 1 Or MapData(X - 1, y + 1).Blocked <> 4 And Not MapData(X, y).Blocked = 15 Then
224             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

            End If

        End If

226     If FrmRender.chkCasas.Value = 1 Then
228         If MapData(X, y).Graphic(3).grhindex = 5678 Or MapData(X, y).Graphic(3).grhindex = 5683 Then
230             If MapData(X + 1, y).Blocked <> 1 Or MapData(X + 1, y + 1).Blocked <> 4 And Not MapData(X, y).Blocked = 15 Then
232                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
234                 MapData(X + 1, y).Blocked = 1
236                 MapData(X + 1, y + 1).Blocked = 4

238                 MapInfo.Changed = 1

                End If

            End If

        Else

240         If MapData(X + 1, y).Blocked <> 1 Or MapData(X + 1, y + 1).Blocked <> 4 And Not MapData(X, y).Blocked = 15 Then
242             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

            End If

        End If

244     If FrmRender.chkCasas.Value = 1 Then
246         If MapData(X, y).Graphic(3).grhindex = 5676 Or MapData(X, y).Graphic(3).grhindex = 5681 Then
248             If MapData(X, y).Blocked <> 3 Or MapData(X - 1, y).Blocked <> 8 Or MapData(X + 1, y).Blocked <> 1 Or MapData(X + 1, y + 1).Blocked <> 4 Or MapData(X, y + 1).Blocked <> 4 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X - 1, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X - 1, y - 2).Blocked <> 8 And Not MapData(X, y).Blocked = 15 Then
250                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
252                 MapData(X, y).Blocked = 3
254                 MapData(X - 1, y).Blocked = 8
256                 MapData(X, y + 1).Blocked = 4
258                 MapData(X, y - 1).Blocked = 2
260                 MapData(X - 1, y - 1).Blocked = 8
262                 MapData(X, y - 2).Blocked = 2
264                 MapData(X - 1, y - 2).Blocked = 8
266                 MapData(X + 1, y).Blocked = 1
268                 MapData(X + 1, y + 1).Blocked = 4

270                 MapInfo.Changed = 1

                End If

            End If

        Else

272         If MapData(X, y).Blocked <> 3 Or MapData(X - 1, y).Blocked <> 8 Or MapData(X + 1, y).Blocked <> 1 Or MapData(X + 1, y + 1).Blocked <> 4 Or MapData(X, y + 1).Blocked <> 4 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X - 1, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X - 1, y - 2).Blocked <> 8 And Not MapData(X, y).Blocked = 15 Then
274             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

            End If

        End If

276     If FrmRender.chkCasas.Value = 1 Then
278         If MapData(X, y).Graphic(3).grhindex = 5680 Then
280             If MapData(X - 1, y).Blocked <> 9 Or MapData(X - 1, y + 1).Blocked <> 4 Or MapData(X, y).Blocked <> 2 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 8 And Not MapData(X - 1, y).Blocked = 15 Then
282                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
284                 MapData(X - 1, y).Blocked = 9
286                 MapData(X, y).Blocked = 2
288                 MapData(X - 1, y + 1).Blocked = 4
290                 MapData(X - 1, y - 1).Blocked = 8
292                 MapData(X, y - 1).Blocked = 2
294                 MapData(X - 1, y - 2).Blocked = 8
296                 MapData(X, y - 2).Blocked = 2

298                 MapInfo.Changed = 1

                End If

            End If

        Else

300         If MapData(X - 1, y).Blocked <> 9 Or MapData(X - 1, y + 1).Blocked <> 4 Or MapData(X, y).Blocked <> 2 Or MapData(X, y - 1).Blocked <> 2 Or MapData(X, y - 2).Blocked <> 2 Or MapData(X, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 8 And Not MapData(X - 1, y).Blocked = 15 Then
302             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X - 1 & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

            End If

        End If

304     If FrmRender.chkCasas.Value = 1 Then
306         If MapData(X, y).Graphic(3).grhindex = 5684 Then
308             If MapData(X + 1, y).Blocked <> 9 Or MapData(X + 1, y + 1).Blocked <> 4 Or MapData(X + 2, y).Blocked <> 2 Or MapData(X + 2, y - 1).Blocked <> 2 Or MapData(X + 2, y - 2).Blocked <> 2 Or MapData(X, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 8 And Not MapData(X + 1, y).Blocked = 15 Then
310                 Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
312                 MapData(X + 1, y).Blocked = 9
314                 MapData(X + 2, y).Blocked = 2
316                 MapData(X + 1, y + 1).Blocked = 4
318                 MapData(X + 1, y - 1).Blocked = 8
320                 MapData(X + 2, y - 1).Blocked = 2
322                 MapData(X + 1, y - 2).Blocked = 8
324                 MapData(X + 2, y - 2).Blocked = 2

326                 MapData(X, y).Blocked = 1
328                 MapData(X, y + 1).Blocked = 4
330                 MapData(X - 1, y).Blocked = 1
332                 MapData(X - 1, y + 1).Blocked = 4

334                 MapInfo.Changed = 1

                End If

            End If

        Else

336         If MapData(X + 1, y).Blocked <> 9 Or MapData(X + 1, y + 1).Blocked <> 4 Or MapData(X + 2, y).Blocked <> 2 Or MapData(X + 2, y - 1).Blocked <> 2 Or MapData(X + 2, y - 2).Blocked <> 2 Or MapData(X, y - 1).Blocked <> 8 Or MapData(X, y - 2).Blocked <> 8 And Not MapData(X + 1, y).Blocked = 15 Then
338             Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."

            End If

        End If

340     If MapData(X, y).Graphic(3).grhindex = 5687 Or MapData(X, y).Graphic(3).grhindex = 5688 Or MapData(X, y).Graphic(3).grhindex = 5689 Or MapData(X, y).Graphic(3).grhindex = 5257 Or MapData(X, y).Graphic(3).grhindex = 5305 Or MapData(X, y).Graphic(3).grhindex = 5306 Or MapData(X, y).Graphic(3).grhindex = 5677 Or MapData(X, y).Graphic(3).grhindex = 5679 Then

            Dim Costado As Integer

            Dim i       As Integer

342         If FrmRender.chkCasas.Value = 1 Then
344             iz = 0

346             For i = 1 To 3

348                 If FrmRender.IsNorte(X + 2 - i, y - 1) Then iz = iz + Norte

                    'If FrmRender.IsSur(X + 2 - i, Y + 1) Then iz = iz + Sur
350                 If FrmRender.IsEste(X + 2 - i + 1, y) Then iz = iz + Este
352                 If FrmRender.IsOeste(X - 1 - i + 1, y) Then iz = iz + Oeste
354                 If iz = 16 Then iz = 0
356                 If MapData(X + 2 - i, y).Blocked <> (1 + iz) And Not MapData(X + 2 - i, y).Blocked = 15 Then
358                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 2 - i & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
360                     MapData(X + 2 - i, y).Blocked = (1 + iz)
362                     MapInfo.Changed = 1

                    End If

364                 iz = 0
                Next

366             For i = 1 To 3

                    'If FrmRender.IsNorte(X + 1 - i, Y) Then iz = iz + Norte
368                 If FrmRender.IsSur(X + 2 - i, y + 2) Then iz = iz + Sur
370                 If FrmRender.IsEste(X + 2 - i + 1, y + 1) Then iz = iz + Este
372                 If FrmRender.IsOeste(X - 1 - i + 1, y + 1) Then iz = iz + Oeste
374                 If iz = 16 Then iz = 0
376                 If MapData(X + 2 - i, y + 1).Blocked <> (4 + iz) And Not MapData(X + 2 - i, y + 1).Blocked = 15 Then
378                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 - i & ", " & y + 1 & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
380                     MapData(X + 2 - i, y + 1).Blocked = (4 + iz)
382                     MapInfo.Changed = 1

                    End If

384                 iz = 0
                Next

            Else

386             For i = 1 To 3

388                 If FrmRender.IsNorte(X + 2 - i, y - 1) Then iz = iz + Norte

                    'If FrmRender.IsSur(X + 2 - i, Y + 1) Then iz = iz + Sur
390                 If FrmRender.IsEste(X + 2 - i + 1, y) Then iz = iz + Este
392                 If FrmRender.IsOeste(X - 2 - i + 1, y) Then iz = iz + Oeste
394                 If iz = 16 Then iz = 0
396                 If MapData(X + 2 - i, y).Blocked <> (1 + iz) And Not MapData(X + 2 - i, y).Blocked = 15 Then
398                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 2 - i & ", " & y & " ::::  SE puede entrar falta bloqueo en la Pared de la casa."

                    End If

400                 iz = 0
                Next

402             For i = 1 To 3

                    'If FrmRender.IsNorte(X + 2 - i, Y) Then iz = iz + Norte
404                 If FrmRender.IsSur(X + 2 - i, y + 2) Then iz = iz + Sur
406                 If FrmRender.IsEste(X + 2 - i + 1, y + 1) Then iz = iz + Este
408                 If FrmRender.IsOeste(X - 2 - i + 1, y + 1) Then iz = iz + Oeste
410                 If iz = 16 Then iz = 0
412                 If MapData(X + 2 - i, y + 1).Blocked <> (4 + iz) And Not MapData(X + 2 - i, y + 1).Blocked = 15 Then
414                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 2 - i & ", " & y + 1 & " ::::  SE puede entrar falta bloqueo en la Pared de la casa."

                    End If

416                 iz = 0
                Next

            End If

        End If

418     If MapData(X, y).Graphic(3).grhindex = 5256 Or MapData(X, y).Graphic(3).grhindex = 5576 Or MapData(X, y).Graphic(3).grhindex = 5686 Then

420         If FrmRender.chkCasas.Value = 1 Then
422             iz = 0

424             For i = 1 To 2

                    '                If FrmRender.IsNorte(X + 2 - i, Y - 1) Then iz = iz + Norte
                    '                'If FrmRender.IsSur(X + 2 - i, Y + 1) Then iz = iz + Sur
                    '                If FrmRender.IsEste(X + 2 - i + 1, Y) Then iz = iz + Este
                    '                If FrmRender.IsOeste(X - 1 - i + 1, Y) Then iz = iz + Oeste
                    '                If iz = 16 Then iz = 0
426                 If MapData(X + 2 - i, y).Blocked <> (1 + iz) And Not MapData(X + 2 - i, y).Blocked = 15 Then
428                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 2 - i & ", " & y & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
430                     MapData(X + 2 - i, y).Blocked = (1 + iz)
432                     MapInfo.Changed = 1

                    End If

434                 iz = 0
                Next

436             For i = 1 To 2

                    '                'If FrmRender.IsNorte(X + 2 - i, Y) Then iz = iz + Norte
                    '                If FrmRender.IsSur(X + 2 - i, Y + 2) Then iz = iz + Sur
                    '                If FrmRender.IsEste(X + 2 - i + 1, Y + 1) Then iz = iz + Este
                    '                If FrmRender.IsOeste(X - 2 + 1, Y + 1) Then iz = iz + Oeste
                    '                If iz = 16 Then iz = 0
438                 If MapData(X + 2 - i, y + 1).Blocked <> (4 + iz) And Not MapData(X + 2 - i, y + 1).Blocked = 15 Then
440                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 2 - i & ", " & y + 1 & " ::::  SE podia entrar faltaba bloqueo en la Pared de la casa."
442                     MapData(X + 2 - i, y + 1).Blocked = (4 + iz)
444                     MapInfo.Changed = 1

                    End If

446                 iz = 0
                Next

            Else

448             For i = 1 To 2

                    '                If FrmRender.IsNorte(X + 2 - i, Y - 1) Then iz = iz + Norte
                    '                'If FrmRender.IsSur(X + 2 - i, Y + 1) Then iz = iz + Sur
                    '                If FrmRender.IsEste(X + 2 - i + 1, Y) Then iz = iz + Este
                    '                If FrmRender.IsOeste(X - 2 + 1, Y) Then iz = iz + Oeste
                    '                If iz = 16 Then iz = 0
450                 If MapData(X + 2 - i, y).Blocked <> (1 + iz) And Not MapData(X + 2 - i, y).Blocked = 15 Then
452                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 2 - i & ", " & y & " ::::  SE puede entrar falta bloqueo en la Pared de la casa."

                    End If

454                 iz = 0
                Next

456             For i = 1 To 2

                    '                'If FrmRender.IsNorte(X + 2 - i, Y) Then iz = iz + Norte
                    '                If FrmRender.IsSur(X + 2 - i, Y + 2) Then iz = iz + Sur
                    '                If FrmRender.IsEste(X + 2 - i + 1, Y + 1) Then iz = iz + Este
                    '                If FrmRender.IsOeste(X - 2 - i + 1, Y + 1) Then iz = iz + Oeste
                    '                If iz = 16 Then iz = 0
458                 If MapData(X + 2 - i, y + 1).Blocked <> (4 + iz) And Not MapData(X + 2 - i, y + 1).Blocked = 15 Then
460                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Faltan bloqueos en : " & X + 1 - i & ", " & y + 1 & " ::::  SE puede entrar falta bloqueo en la Pared de la casa."

                    End If

462                 iz = 0
                Next

            End If

        End If

End Sub

