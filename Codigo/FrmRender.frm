VERSION 5.00
Begin VB.Form FrmRender 
   Appearance      =   0  'Flat
   BackColor       =   &H80000016&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   10245
   ClientLeft      =   10980
   ClientTop       =   4320
   ClientWidth     =   12450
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
Private Const BLOCK_PATTERN_SECTION As String = "BloqueosDetallados"

Private Function CreatePatternArray(ParamArray coords() As Variant) As Variant

        On Error GoTo CreatePatternArray_Err

        Dim count  As Long

        Dim i      As Long

        Dim result() As Variant

100     If UBound(coords) < 0 Then

102         CreatePatternArray = Array()

            Exit Function

        End If

104     count = (UBound(coords) + 1) \ 2

106     ReDim result(0 To count - 1)

108     For i = 0 To count - 1

110         result(i) = Array(CLng(coords(i * 2)), CLng(coords(i * 2 + 1)))

        Next i

112     CreatePatternArray = result

        Exit Function

CreatePatternArray_Err:

114     Call RegistrarError(Err.Number, Err.Description, "FrmRender.CreatePatternArray", Erl)

116     CreatePatternArray = Array()

118     Resume Next

End Function

Private Function DefaultSimplePattern() As Variant

100     DefaultSimplePattern = CreatePatternArray(0, 0)

End Function

Private Function DefaultTriplePattern() As Variant

100     DefaultTriplePattern = CreatePatternArray(0, 0, -1, 0, 1, 0)

End Function

Private Function ReadFileContent(ByVal filePath As String) As String

        On Error GoTo ReadFileContent_Err

        Dim fileNumber As Integer

100     If Dir(filePath) = "" Then

102         ReadFileContent = ""

            Exit Function

        End If

104     fileNumber = FreeFile

106     Open filePath For Input As #fileNumber

108     ReadFileContent = Input$(LOF(fileNumber), fileNumber)

110     Close #fileNumber

        Exit Function

ReadFileContent_Err:

112     Call RegistrarError(Err.Number, Err.Description, "FrmRender.ReadFileContent", Erl)

114     ReadFileContent = ""

116     Resume Next

End Function

Private Function NormalizePatternToken(ByVal token As String) As String

        token = Trim$(token)

        token = Replace(token, " ", "")

        NormalizePatternToken = token

End Function

Private Function ParseBlockPattern(ByVal patternString As String) As Variant

        On Error GoTo ParseBlockPattern_Err

        Dim tokens() As String

        Dim result() As Variant

        Dim parts()  As String

        Dim token    As String

        Dim count    As Long

        Dim i        As Long

100     patternString = NormalizePatternToken(patternString)

102     If LenB(patternString) = 0 Then

104         ParseBlockPattern = Array()

            Exit Function

        End If

106     tokens = Split(patternString, ";")

108     count = -1

110     For i = LBound(tokens) To UBound(tokens)

112         token = NormalizePatternToken(tokens(i))

114         If LenB(token) = 0 Then GoTo ContinueLoop

116         parts = Split(token, ",")

118         If UBound(parts) = 1 Then

120             If IsNumeric(parts(0)) And IsNumeric(parts(1)) Then

122                 count = count + 1

124                 ReDim Preserve result(0 To count)

126                 result(count) = Array(CLng(parts(0)), CLng(parts(1)))

            End If

        End If

ContinueLoop:

128     Next i

130     If count = -1 Then

132         ParseBlockPattern = Array()

        Else

134         ParseBlockPattern = result

        End If

        Exit Function

ParseBlockPattern_Err:

136     Call RegistrarError(Err.Number, Err.Description, "FrmRender.ParseBlockPattern", Erl)

138     ParseBlockPattern = Array()

140     Resume Next

End Function

Private Function LoadBlockPatterns(ByVal iniFilePath As String) As Collection

        On Error GoTo LoadBlockPatterns_Err

        Dim patterns    As Collection

        Dim fileContent As String

        Dim lines()     As String

        Dim line        As String

        Dim inSection   As Boolean

        Dim equalsPos   As Long

        Dim key         As String

        Dim value       As String

        Dim i           As Long

100     Set patterns = New Collection

102     fileContent = ReadFileContent(iniFilePath)

104     If LenB(fileContent) = 0 Then

106         Set LoadBlockPatterns = patterns

            Exit Function

        End If

108     lines = Split(fileContent, vbCrLf)

110     For i = LBound(lines) To UBound(lines)

112         line = Trim$(lines(i))

114         If LenB(line) = 0 Then GoTo ContinueLoop

116         If Left$(line, 1) = ";" Then GoTo ContinueLoop

118         If Left$(line, 1) = "[" And Right$(line, 1) = "]" Then

120             inSection = (StrComp(Mid$(line, 2, Len(line) - 2), BLOCK_PATTERN_SECTION, vbTextCompare) = 0)

            ElseIf inSection Then

122             equalsPos = InStr(line, "=")

124             If equalsPos > 0 Then

126                 key = Trim$(Left$(line, equalsPos - 1))

128                 value = Trim$(Mid$(line, equalsPos + 1))

130                 If LenB(key) > 0 Then

132                     On Error Resume Next

134                     patterns.Remove key

136                     On Error GoTo LoadBlockPatterns_Err

138                     patterns.Add ParseBlockPattern(value), key

                    End If

                End If

            End If

ContinueLoop:

140     Next i

142     Set LoadBlockPatterns = patterns

        Exit Function

LoadBlockPatterns_Err:

144     Call RegistrarError(Err.Number, Err.Description, "FrmRender.LoadBlockPatterns", Erl)

146     Set patterns = New Collection

148     Set LoadBlockPatterns = patterns

150     Resume Next

End Function

Private Function GetPatternOffsets(ByVal patterns As Collection, ByVal grh As Long, ByVal defaultPattern As Variant) As Variant

        On Error GoTo GetPatternOffsets_Err

        Dim key     As String

        Dim offsets As Variant

        Dim lowerBound As Long

        Dim upperBound As Long

100     key = CStr(grh)

102     offsets = patterns(key)

104     lowerBound = LBound(offsets)

106     upperBound = UBound(offsets)

108     If lowerBound <= upperBound Then

110         GetPatternOffsets = offsets

        Else

112         GetPatternOffsets = defaultPattern

        End If

        Exit Function

GetPatternOffsets_Err:

114     GetPatternOffsets = defaultPattern

116     Resume Next

End Function

Private Sub ApplyPatternOffsets(ByVal baseX As Long, _
                                ByVal baseY As Long, _
                                ByVal handle As Integer, _
                                ByVal offsets As Variant, _
                                ByVal isRepair As Boolean)

        On Error GoTo ApplyPatternOffsets_Err

        Dim lowerBound As Long

        Dim upperBound As Long

        Dim i          As Long

        Dim offset     As Variant

        Dim targetX    As Long

        Dim targetY    As Long

100     If IsArray(offsets) = False Then

            Exit Sub

        End If

102     lowerBound = LBound(offsets)

104     upperBound = UBound(offsets)

106     For i = lowerBound To upperBound

108         offset = offsets(i)

110         If IsArray(offset) And UBound(offset) >= 1 Then

112             targetX = baseX + CLng(offset(0))

114             targetY = baseY + CLng(offset(1))

116             If isRepair Then

118                 Call RepararBloqueo(targetX, targetY, handle, "", i = lowerBound)

                Else

120                 Call VerificarBloqueo(targetX, targetY, handle, "")

                End If

            End If

        Next i

        Exit Sub

ApplyPatternOffsets_Err:

122     Call RegistrarError(Err.Number, Err.Description, "FrmRender.ApplyPatternOffsets", Erl)

124     Resume Next

End Sub

' Función BitBlt para copiar la imagen del control en un picturebox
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

124     Next i

126     ReadNumbersFromIni = numbers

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
    Dim activar As Boolean
    activar = (chkArreglarTodo.Value = 1)
    
    chkGraficosDe.Value = IIf(activar, 1, 0)
    chkBloqueosSin.Value = IIf(activar, 1, 0)
    chkArboles.Value = IIf(activar, 1, 0)
    chkNPCsSin.Value = IIf(activar, 1, 0)
    chkPuertas.Value = IIf(activar, 1, 0)
    chkCarteles.Value = IIf(activar, 1, 0)
    chkFaroles.Value = IIf(activar, 1, 0)
    chkCasas.Value = IIf(activar, 1, 0)
    chkLuzFalor.Value = IIf(activar, 1, 0)
    chkQuitarNPCs.Value = IIf(activar, 1, 0)
    ' chkRemplazoCostas.Value se deja sin modificar (manual)

    If activar Then
        cmdBuscarErrores.Caption = "Reparar Errores"
    Else
        cmdBuscarErrores.Caption = "Buscar Errores"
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
    FrmRender.Top = 4005

    Select Case chkReparar.Value

        Case 0
            ' Mostrar herramientas normales
            SetControlVisibility True, cmdAceptar, Command2, Command3, _
               OptMinimapasWE, OptMapasMundo, OptMinimapas100
            ' Ocultar herramientas de reparación
            SetControlVisibility False, lblHerramienta, chkBuscarGrafico, txtBuscoGrafico, _
               lblEn(0), lblEn(1), lblEn(2), lblEn(3), _
               chkCapa1, chkCapa2, chkCapa3, chkCapa4, _
               chkRemplazobloqdegrh, lblPrimerGRH, lblRemplazarPor, _
               Primergrhnuevo, txtPrimergrh, chkBloqueosSin, chkArboles, chkQuitarNPCs, _
               chkRemplazoCostas, chkLuzFalor, chkNPCsSin, chkPuertas, chkCarteles, _
               chkFaroles, chkCasas, chkGraficosDe, chkArreglarTodo
            ' Resetear checkboxes
            ResetCheckboxes chkBloqueosSin, chkRemplazoCostas, chkArboles, chkNPCsSin, _
               chkPuertas, chkCarteles, chkFaroles, chkCasas, chkGraficosDe, _
               chkQuitarNPCs, chkArreglarTodo, chkLuzFalor
            ' Botones
            cmdBuscarErrores.Caption = "Buscar Errores"
            cmdArbolesFix.Caption = "Informar error del mapa"

        Case 1
            ' Ocultar herramientas normales
            SetControlVisibility False, cmdAceptar, Command2, Command3, _
               OptMinimapasWE, OptMapasMundo, OptMinimapas100
            ' Mostrar herramientas de reparación
            SetControlVisibility True, lblHerramienta, chkBuscarGrafico, txtBuscoGrafico, _
               lblEn(0), lblEn(1), lblEn(2), lblEn(3), _
               chkCapa1, chkCapa2, chkCapa3, chkCapa4, _
               chkRemplazobloqdegrh, lblPrimerGRH, lblRemplazarPor, _
               Primergrhnuevo, txtPrimergrh, chkBloqueosSin, chkArboles, chkQuitarNPCs, _
               chkRemplazoCostas, chkLuzFalor, chkNPCsSin, chkPuertas, chkCarteles, _
               chkFaroles, chkCasas, chkGraficosDe, chkArreglarTodo
            ' Botones
            cmdBuscarErrores.Caption = "Reparar Errores"
            cmdArbolesFix.Caption = "Informar error del mapa"

    End Select

End Sub

Private Sub SetControlVisibility(visible As Boolean, ParamArray controls())
    Dim ctrl
    For Each ctrl In controls
        ctrl.visible = visible
    Next

End Sub

Private Sub ResetCheckboxes(ParamArray checkboxes())
    Dim chk
    For Each chk In checkboxes
        chk.Value = 0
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
            Call ConvertirTodosLosMapas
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
    If MapInfo.Changed = 1 Then
        If MsgBox("Este mapa fue modificado. ¿Guardo los cambios?", vbYesNo, "Reparar") = vbYes Then
            ' Guardar los cambios
            Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
        Else
            ' Salir si no se desea guardar
            Exit Sub

        End If

    End If

    ' Definir el nombre del archivo del mapa
    Dim FileName As String
    If chkSoloMapa.Value = 0 Then
        FileName = PATH_Save & NameMap_Save & "1.csm"
    Else
        FileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

    End If

    ' Comprobar si el archivo existe
    If Not FileExist(FileName, vbArchive) Then
        ' Si el archivo no existe, mostrar un mensaje y salir
        Unload Me
        MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
        Exit Sub

    End If

    ' Mover FrmRender
    FrmRender.Top = 2900
    ' Abrir el mapa
    Call AbrirMapa(FileName)
    ' Habilitar la opción para guardar el mapa
    SaveallMapaFix.Enabled = True
    ' Inicializar el manejador de archivos
    handle = FreeFile
    ' Eliminar el archivo de errores si existe
    If Dir(App.Path & "\errores.txt", vbArchive) <> "" Then
        Kill (App.Path & "\errores.txt")

    End If

    ' Abrir el archivo de errores para agregar texto
    Open App.Path & "\errores.txt" For Append As #handle
    Exit Sub
ErrorHandler:
    ' Capturar cualquier error y mostrar un mensaje
    MsgBox "Se produjo un error: " & Err.Description, vbCritical, "Error"
    ' Asegurarse de cerrar el archivo si se ha abierto
    If handle > 0 Then Close #handle

End Sub

Private Sub cmdBuscarErrores_Click()
    On Error GoTo ErrorHandler
    ' Comprobar si el mapa ha sido modificado
    If MapInfo.Changed = 1 Then
        If MsgBox("Este mapa fue modificado. ¿Guardo los cambios?", vbYesNo, "Reparar") = vbYes Then
            ' Guardar los cambios
            Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
        Else
            ' Salir si no se desea guardar
            Exit Sub

        End If

    End If

    ' Definir el nombre del archivo del mapa
    Dim FileName As String
    If chkSoloMapa.Value = 0 Then
        FileName = PATH_Save & NameMap_Save & "1.csm"
    Else
        FileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"

    End If

    ' Comprobar si el archivo existe
    If Not FileExist(FileName, vbArchive) Then
        ' Si el archivo no existe, mostrar un mensaje y salir
        Unload Me
        MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
        Exit Sub

    End If

    ' Mover FrmRender
    FrmRender.Top = 4005
    ' Abrir el mapa
    Call AbrirMapa(FileName)
    ' Habilitar la opción para guardar el mapa
    SaveAllErrores.Enabled = True
    ' Inicializar el manejador de archivos
    handle = FreeFile
    ' Eliminar el archivo de errores si existe
    If Dir(App.Path & "\errores.txt", vbArchive) <> "" Then
        Kill (App.Path & "\errores.txt")

    End If

    ' Abrir el archivo de errores para agregar texto
    Open App.Path & "\errores.txt" For Append As #handle
    ' Salir sin errores
    Exit Sub
ErrorHandler:
    ' Capturar cualquier error y mostrar un mensaje
    MsgBox "Se produjo un error: " & Err.Description, vbCritical, "Error"
    ' Asegurarse de cerrar el archivo si se ha abierto
    If handle > 0 Then Close #handle

End Sub

Private Sub ProcesarMapa(mapaNombre As String)
    ' Construir la ruta completa del archivo del mapa
    Dim rutaMapa As String
    rutaMapa = App.Path & "\..\Recursos\Mapas\mapa" & mapaNombre & ".csm"
    ' Llamar a la función MapaV2_Cargar para cargar los datos del mapa
    MapaV2_Cargar rutaMapa

    ' Crear una lista para almacenar los grhIndex en uso
    Static grhEnUso  As String

    Dim grhIndices   As New Collection
    Dim grhIndexdata As Long
    Dim X            As Integer
    Dim Y            As Integer
    Dim i            As Integer

    ' Iterar sobre la matriz MapData para encontrar los gráficos en uso
    For y = YMinMapSize To YMaxMapSize
        For X = XMinMapSize To XMaxMapSize
            For i = 1 To 4
                grhIndexdata = MapData(X, y).Graphic(i).grhindex
                If grhIndexdata > 0 Then
                    ' Agregar el grhIndex a la colección si no está presente
                    On Error Resume Next
                    grhIndices.Add grhIndexdata, CStr(grhIndexdata)
                    On Error GoTo 0

                End If

            Next i
        Next X
    Next y

    ' Ordenar los grhIndices numéricamente
    Dim sortedGrhIndices() As Long
    ReDim sortedGrhIndices(grhIndices.Count - 1)
    Dim Index As Integer

    For Index = 1 To grhIndices.Count
        sortedGrhIndices(Index - 1) = grhIndices(Index)
    Next Index

    Call QuickSort(sortedGrhIndices, LBound(sortedGrhIndices), UBound(sortedGrhIndices))
    ' Convertir la colección ordenada a una cadena
    grhEnUso = ""

    For Index = LBound(sortedGrhIndices) To UBound(sortedGrhIndices)
        grhEnUso = grhEnUso & "Grh" & sortedGrhIndices(Index) & "=" & vbCrLf
    Next Index

    ' Mostrar la lista de grhIndex en uso en un cuadro de mensaje
    If grhEnUso <> "" Then
        'MsgBox "Índices Grh en uso en el mapa:" & vbCrLf & grhEnUso
    Else
        MsgBox "No se encontraron gráficos en uso en el mapa."

    End If

    ' Guardar los grhIndex en uso en un archivo temporal
    Dim rutaTempGrhEnUso As String
    rutaTempGrhEnUso = App.Path & "\..\Recursos\init\temp_grh_en_uso.txt"
    Open rutaTempGrhEnUso For Output As #1
    Print #1, grhEnUso
    Close #1
    'MsgBox "Se ha creado el archivo temporal temp_grh_en_uso.txt con los índices Grh en uso."
    ' Preguntar al usuario si desea eliminar los gráficos no utilizados
    Dim eliminarGrafico As VbMsgBoxResult
    eliminarGrafico = MsgBox("¿Desea eliminar los gráficos no utilizados de graficos.txt?", vbYesNo + vbQuestion, "Eliminar gráficos no utilizados")
    If eliminarGrafico = vbYes Then
        ' Leer el contenido del archivo temporal
        Dim contenidoTemp As String
        Open rutaTempGrhEnUso For Input As #1
        contenidoTemp = Input(LOF(1), #1)
        Close #1
        ' Filtrar el contenido de graficos.txt para eliminar los gráficos que no están en uso en este mapa
        Dim rutaGraficos As String
        rutaGraficos = App.Path & "\..\Recursos\init\graficos.txt"
        Dim contenido As String
        On Error Resume Next
        Open rutaGraficos For Input As #1
        If Err <> 0 Then
            MsgBox "Error al abrir el archivo graficos.txt"
            Exit Sub

        End If

        contenido = Input(LOF(1), #1)
        Close #1
        ' Verificar si se ha producido un error al leer el archivo graficos.txt
        If Err <> 0 Then
            MsgBox "Error al leer el archivo graficos.txt"
            Exit Sub

        End If

        ' Filtrar el contenido de graficos.txt para eliminar los gráficos que no están en uso en este mapa
        Dim lineas()   As String
        Dim encontrado As Boolean
        Dim lineaTemp  As Variant ' Cambiada a Variant
        Dim clave      As Variant ' Nueva variable
        If Len(contenido) > 0 Then
            lineas = Split(contenido, vbCrLf)
            Dim nuevoContenido As String
            For Each lineaTemp In lineas ' Cambiada a Variant
                encontrado = False
                If Trim(lineaTemp) <> "" Then
                    Dim prefijoLinea As String
                    prefijoLinea = Left(lineaTemp, InStr(lineaTemp, "=") - 1)
                    For Each clave In Split(contenidoTemp, vbCrLf)
                        Dim prefijoClave As String
                        prefijoClave = Left(clave, InStr(clave, "=") - 1)
                        If Trim(prefijoLinea) = Trim(prefijoClave) Then
                            encontrado = True
                            Exit For

                        End If

                    Next clave

                    If Not encontrado Then
                        nuevoContenido = nuevoContenido & lineaTemp & vbCrLf

                    End If

                End If

            Next lineaTemp

            ' Escribir el contenido actualizado de vuelta al archivo graficos.txt
            Open rutaGraficos For Output As #1
            Print #1, nuevoContenido
            Close #1

        End If

    End If

    'MsgBox "Proceso completado."
End Sub

Private Sub cmdGrhSinUso_Click()
    Dim mapaNumero As Integer
    Dim mapaMaximo As Integer
    mapaNumero = CInt(FrmMain.Label16.Caption)
    mapaMaximo = 845 ' Definir el número máximo de mapas a procesar

    Do While mapaNumero <= mapaMaximo
        Call ProcesarMapa(CStr(mapaNumero))
        mapaNumero = mapaNumero + 1
    Loop
    MsgBox "Se han procesado todos los mapas."

End Sub

' Función QuickSort para ordenar el array numéricamente
Private Sub QuickSort(arr() As Long, low As Long, high As Long)
    Dim pivot As Long, tmp As Long
    Dim i     As Long, j As Long
    If low < high Then
        pivot = arr((low + high) \ 2)
        i = low
        j = high

        Do While i <= j

            Do While arr(i) < pivot
                i = i + 1
            Loop

            Do While arr(j) > pivot
                j = j - 1
            Loop
            If i <= j Then
                tmp = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
                i = i + 1
                j = j - 1

            End If

        Loop
        Call QuickSort(arr, low, j)
        Call QuickSort(arr, i, high)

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
            If chkDesdeActual.Value = 1 Then
                FileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"
            Else
                FileName = PATH_Save & NameMap_Save & "1.csm"

            End If

108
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
        '<EhHeader>
        On Error Resume Next
        '</EhHeader>
        'Call FixMapas.FixAllErrores
        Dim X As Integer, Y As Integer, BordeX As Integer, BordeY As Integer
        Call NPCsBordes(X, Y)
        BordeX = 11
        BordeY = 8
        Dim iniFilePath1 As String
        Dim numbers1()   As Long
        ' Ruta del primer archivo INI
        iniFilePath1 = (App.Path & "\BloqEnXY.ini")
        Dim patternsSimple As Collection
        Dim patternsDouble As Collection
        Dim patternsTriple As Collection
        Dim defaultSimplePattern As Variant
        Dim defaultDoublePattern As Variant
        Dim defaultTriplePattern As Variant

        Set patternsSimple = LoadBlockPatterns(iniFilePath1)
        Set patternsDouble = LoadBlockPatterns(iniFilePath2)
        Set patternsTriple = LoadBlockPatterns(iniFilePath3)

        defaultSimplePattern = DefaultSimplePattern()
        defaultDoublePattern = DefaultSimplePattern()
        defaultTriplePattern = DefaultTriplePattern()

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
        If chkRemplazoCostas.Value = 1 Then
            Dim respuesta As VbMsgBoxResult
            respuesta = MsgBox("Este proceso reemplazará elementos del mapa y no puede deshacerse. ¿Deseás continuar?", vbYesNo + vbExclamation + vbDefaultButton2, "Advertencia")
            If respuesta = vbNo Then Exit Sub

100         For Y = YMinMapSize To YMaxMapSize
102             For X = XMinMapSize To XMaxMapSize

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
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 6333
                            MapData(X, Y).Graphic(2).grhindex = 85359
                            MapInfo.Changed = 1

                        Case 7324
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 6333
                            MapData(X, y + 1).Graphic(2).grhindex = 85358
                            MapInfo.Changed = 1

                        Case 7322
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 6333
                            MapData(X, Y).Graphic(2).grhindex = 85356
                            MapInfo.Changed = 1

                        Case 7288
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 6333
                            MapData(X, Y + 1).Graphic(2).grhindex = 85358
                            MapInfo.Changed = 1

                        Case 7286
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 6333
                            MapData(X, Y).Graphic(2).grhindex = 85359
                            MapInfo.Changed = 1

                        Case 7283
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 6333
                            MapData(X, y).Graphic(2).grhindex = 85357
                            MapInfo.Changed = 1

                        Case 7295
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 6333
                            MapData(X, Y + 1).Graphic(2).grhindex = 85358
                            MapInfo.Changed = 1

                        Case 7293
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 6333
                            MapData(X, Y).Graphic(2).grhindex = 85359
                            MapInfo.Changed = 1

                            '******************************************************************************
                            '***************costa arena animada
                        Case 7364
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, Y + 1).Graphic(2).grhindex = 85489
                            MapData(X, y).Graphic(1).grhindex = 7705
                            MapInfo.Changed = 1

                        Case 7353
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(2).grhindex = 85490
                            MapData(X, y).Graphic(1).grhindex = 7705
                            MapInfo.Changed = 1

                        Case 7347
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, Y + 1).Graphic(2).grhindex = 85491
                            MapData(X, y).Graphic(1).grhindex = 7705
                            MapInfo.Changed = 1

                        Case 7370
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(2).grhindex = 85488
                            MapData(X, y).Graphic(1).grhindex = 7705
                            MapInfo.Changed = 1

                            '*********************************************
                        Case 7333
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 7705
                            MapData(X + 1, Y).Graphic(2).grhindex = 0
                            MapData(X + 1, Y).Graphic(1).grhindex = 7705
                            MapData(X, Y - 1).Graphic(2).grhindex = 0
                            MapData(X, Y - 1).Graphic(1).grhindex = 7705
                            MapData(X, Y).Graphic(2).grhindex = 85485
                            MapInfo.Changed = 1

                        Case 7342
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X - 1, Y).Graphic(1).grhindex = 7705
                            MapData(X - 1, Y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 7705
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X, Y - 1).Graphic(1).grhindex = 7705
                            MapData(X, Y - 1).Graphic(2).grhindex = 0
                            MapData(X, Y).Graphic(2).grhindex = 85487
                            MapInfo.Changed = 1

                        Case 7335
                            MapData(X, y).Graphic(2).grhindex = 0
                            MapData(X, y).Graphic(1).grhindex = 7705
                            MapData(X, Y).Graphic(2).grhindex = 0
                            MapData(X + 1, Y).Graphic(1).grhindex = 7705
                            MapData(X + 1, Y).Graphic(2).grhindex = 0
                            MapData(X, y + 1).Graphic(1).grhindex = 7705
                            MapData(X, Y + 1).Graphic(2).grhindex = 0
                            MapData(X, Y + 1).Graphic(2).grhindex = 85484
                            MapInfo.Changed = 1

                        Case 7346
                            MapData(X, Y).Graphic(1).grhindex = 6333
                            MapData(X, y).Graphic(2).grhindex = 0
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
                    If MapData(X, Y).Graphic(2).grhindex = 85306 Or MapData(X, Y).Graphic(2).grhindex = 85534 Or MapData(X, Y).Graphic(2).grhindex = 85313 Or MapData(X, Y).Graphic(2).grhindex = 85358 Or MapData(X, Y).Graphic(2).grhindex = 85315 Or MapData(X, Y).Graphic(2).grhindex = 85489 Or MapData(X, Y).Graphic(2).grhindex = 85482 Or MapData(X, Y).Graphic(2).grhindex = 85491 Then
                        If MapData(X, Y).Trigger = 11 Then
                            '                        Debug.Print "ya tiene nado"
                        Else
                            MapData(X, Y).Trigger = 18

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
                Dim patternOffsets As Variant
                            patternOffsets = GetPatternOffsets(patternsTriple, MapData(X, Y).Graphic(3).grhindex, defaultTriplePattern)
                            Call ApplyPatternOffsets(X, Y, handle, patternOffsets, True)
                            patternOffsets = GetPatternOffsets(patternsDouble, MapData(X, Y).Graphic(3).grhindex, defaultDoublePattern)
                            Call ApplyPatternOffsets(X, Y, handle, patternOffsets, True)
                            patternOffsets = GetPatternOffsets(patternsSimple, MapData(X, Y).Graphic(3).grhindex, defaultSimplePattern)
                            Call ApplyPatternOffsets(X, Y, handle, patternOffsets, True)
                            patternOffsets = GetPatternOffsets(patternsTriple, MapData(X, Y).Graphic(3).grhindex, defaultTriplePattern)
                            Call ApplyPatternOffsets(X, Y, handle, patternOffsets, False)
                            patternOffsets = GetPatternOffsets(patternsDouble, MapData(X, Y).Graphic(3).grhindex, defaultDoublePattern)
                            Call ApplyPatternOffsets(X, Y, handle, patternOffsets, False)
                            patternOffsets = GetPatternOffsets(patternsSimple, MapData(X, Y).Graphic(3).grhindex, defaultSimplePattern)
                            Call ApplyPatternOffsets(X, Y, handle, patternOffsets, False)
                            RepararBloqueo X, Y, handle, "Triple", True
                            RepararBloqueo X - 1, Y, handle, "Triple", False
                            RepararBloqueo X + 1, Y, handle, "Triple", False
                        ElseIf IndexOf(validGrhIndexDoble, MapData(X, Y).Graphic(3).grhindex) > -1 Then
                            RepararBloqueo X, Y, handle, "Doble", True
                        ElseIf IndexOf(validGrhIndex, MapData(X, Y).Graphic(3).grhindex) > -1 Then
                            RepararBloqueo X, Y, handle, "Simple", True

                        End If

                    End If

                    If (IndexOf(validGrhIndex5, MapData(X, Y).Graphic(3).grhindex) > -1 And MapData(X, Y).Graphic(3).grhindex <> 0) Or _
                       (IndexOf(validGrhIndex5, MapData(X, Y).Graphic(4).grhindex) > -1 And MapData(X, Y).Graphic(4).grhindex <> 0) Then
                        Call modBloqEspecial.Particulas(X, Y, handle, MapData(X, Y).luz.Rango, MapData(X, Y).luz.color, MapData(X, Y).Graphic(3).grhindex, MapData(X, Y).particle_Index, Norte, Sur, Este, Oeste)

                    End If

                Else
                    ' VERIFICAR BLOQUEOS
                    If MapData(X, Y).Graphic(3).grhindex <> 0 Then
                        If IndexOf(validGrhIndexTriple, MapData(X, Y).Graphic(3).grhindex) > -1 Then
                            VerificarBloqueo X, Y, handle, "Triple"
                            VerificarBloqueo X - 1, Y, handle, "Triple"
                            VerificarBloqueo X + 1, Y, handle, "Triple"
                        ElseIf IndexOf(validGrhIndexDoble, MapData(X, Y).Graphic(3).grhindex) > -1 Then
                            VerificarBloqueo X, Y, handle, "Doble"
                        ElseIf IndexOf(validGrhIndex, MapData(X, Y).Graphic(3).grhindex) > -1 Then
                            VerificarBloqueo X, Y, handle, "Simple"

                        End If

                    End If

                    If (IndexOf(validGrhIndex5, MapData(X, Y).Graphic(3).grhindex) > -1 And MapData(X, Y).Graphic(3).grhindex <> 0) Or _
                       (IndexOf(validGrhIndex5, MapData(X, Y).Graphic(4).grhindex) > -1 And MapData(X, Y).Graphic(4).grhindex <> 0) Then
                        Call modBloqEspecial.Particulas(X, Y, handle, MapData(X, Y).luz.Rango, MapData(X, Y).luz.color, MapData(X, Y).Graphic(3).grhindex, MapData(X, Y).particle_Index, Norte, Sur, Este, Oeste)

                    End If

                End If

                ModCasas.FixCasas X, Y, handle, Norte, Sur, Este, Oeste
                '**********************************************************************************************************************
                'Bloqueos Triple Doble y comun
                '**********************************************************************************************************************
                '**********************************************************************************************************************
                'Puertas Comunes
                '**********************************************************************************************************************
                If MapData(X, Y).OBJInfo.objindex Then
                    If ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 6 And InfoClaves.Value = True Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " ," & "Clave ," & ObjData(MapData(X, Y).OBJInfo.objindex).clave & ", " & ObjData(MapData(X, Y).OBJInfo.objindex).Name

                    End If

                End If

                '**********************************************************************************************************************
                'Puertas Comunes
                '**********************************************************************************************************************
                If MapData(X, Y).OBJInfo.objindex Then
                    If ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, Y).OBJInfo.objindex).Subtipo = 0 Then
                        If FrmRender.chkPuertas.Value = 1 Then
                            If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                                If FrmRender.IsNorte(X + 1, Y - 1) Then iz = iz + Norte
                                'If FrmRender.IsSur(X + 1, y + 1) Then iz = iz + Sur
                                If FrmRender.IsOeste(X, Y) Then iz = iz + Oeste
                                If FrmRender.IsEste(X + 2, Y) Then iz = iz + Este
                                If iz = 16 Then iz = 0
                                If Not FrmRender.IsBlock(X + 1, Y) And Not MapData(X + 1, Y).Blocked = iz + 1 Then
                                    MapData(X + 1, Y).Blocked = iz + 1
                                    MapInfo.Changed = 1

                                End If

                                If ObjData(MapData(X, Y).OBJInfo.objindex).Cerrada = 1 Then
                                    If MapData(X, Y).Blocked <> 1 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: Falto bloqueo parcial al Norte"
                                        MapData(X, Y).Blocked = 1
                                        MapInfo.Changed = 1

                                    End If

                                    If MapData(X - 1, Y).Blocked <> 1 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y & " :::: Falto bloqueo parcial al Norte"
                                        MapData(X - 1, Y).Blocked = 1
                                        MapInfo.Changed = 1

                                    End If

                                    If Not (MapData(X - 1, Y + 1).Blocked = 6 Or MapData(X - 1, Y + 1).Blocked = 4) Then
                                        If MapData(X - 1, Y + 1).Blocked < 0 Then
                                            MapData(X - 1, Y + 1).Blocked = 6
                                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y + 1 & " :::: Falto bloqueo parcial al Sur"
                                        Else
                                            MapData(X - 1, Y + 1).Blocked = 4
                                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y + 1 & " :::: Falto bloqueo parcial al Sur"

                                        End If

                                        MapInfo.Changed = 1

                                    End If

                                    If Not (MapData(X, Y + 1).Blocked = 12 Or MapData(X, Y + 1).Blocked = 4) Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y + 1 & " :::: Falto bloqueo parcial al Sur"
                                        If MapData(X, Y + 1).Blocked < 0 Then
                                            MapData(X, Y + 1).Blocked = 12
                                        Else
                                            MapData(X, Y + 1).Blocked = 4

                                        End If

                                        MapInfo.Changed = 1

                                    End If

                                    If Not (MapData(X + 1, Y + 1).Blocked = 15 Or MapData(X + 1, Y + 1).Blocked = 4) Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & Y + 1 & " :::: Falto bloqueo parcial al Sur"
                                        If MapData(X + 1, Y + 1).Blocked < 0 Then
                                            MapData(X + 1, Y + 1).Blocked = 15
                                        Else
                                            MapData(X + 1, Y + 1).Blocked = 4

                                        End If

                                        MapInfo.Changed = 1

                                    End If

                                Else ' Puerta abierta
                                    If MapData(X, Y).Blocked <> 0 Then
                                        MapData(X, Y).Blocked = 16
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: BLOQUEO 16"
                                        MapInfo.Changed = 1

                                    End If

                                    If MapData(X - 1, Y).Blocked <> 0 Then
                                        MapData(X - 1, Y).Blocked = 0
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: BLOQUEO 16"
                                        MapInfo.Changed = 1

                                    End If

                                    If MapData(X - 1, Y + 1).Blocked <> 0 Then
                                        MapData(X - 1, Y + 1).Blocked = 0
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: BLOQUEO 16"
                                        MapInfo.Changed = 1

                                    End If

                                    If MapData(X, Y + 1).Blocked <> 0 Then
                                        MapData(X, Y + 1).Blocked = 0
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: BLOQUEO 16"
                                        MapInfo.Changed = 1

                                    End If

                                End If

                            End If

                        Else
                            If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                                If Not FrmRender.IsBlock(X + 1, Y) And Not (MapData(X + 1, Y).Blocked And 1) <> 0 And ((MapData(X + 1, Y + 1).Blocked And 4) <> 0) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"

                                End If

                                If ObjData(MapData(X, Y).OBJInfo.objindex).Cerrada = 1 Then
                                    If (MapData(X, Y).Blocked And 1) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X - 1, Y).Blocked And 1) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X - 1, Y + 1).Blocked And 4) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X, Y + 1).Blocked And 4) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                    End If

                                Else
                                    If (MapData(X, Y).Blocked And 1) <> 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: HAY BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X - 1, Y).Blocked And 1) <> 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y & " :::: HAY BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X - 1, Y + 1).Blocked And 4) <> 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y + 1 & " :::: HAY BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X, Y + 1).Blocked And 4) <> 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y + 1 & " :::: HAY BLOQUEO PARCIAL"

                                    End If

                                    If Not (MapData(X, Y + 1).Blocked = 4 Or Not MapData(X, Y + 1).Blocked = 15) Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & Y + 1 & " :::: HAY BLOQUEO "

                                    End If

                                End If

                            End If

                        End If

                    End If

                    '*********************************************************************************************************
                    ' Falta la IA
                    '*********************************************************************************************************
                    If ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, Y).OBJInfo.objindex).Subtipo = 2 Then

                        'Call Puertatipo2
                    End If

                    '************************************************************************************************************
                    'PUERTA DUCTO
                    '************************************************************************************************************
                    If ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 6 And ObjData(MapData(X, Y).OBJInfo.objindex).Subtipo = 3 Then
                        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                            If FrmRender.chkPuertas.Value = 1 Then
                                If Not FrmRender.IsBlock(X + 2, Y) And Not ((MapData(X + 2, Y).Blocked And 1) <> 0 And (MapData(X + 2, Y).Blocked And 4) <> 0) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 2 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"
                                    MapData(X + 2, Y).Blocked = 15
                                    MapInfo.Changed = 1

                                End If

                                If Not FrmRender.IsBlock(X - 2, Y) And Not ((MapData(X - 2, Y).Blocked And 1) <> 0 And (MapData(X - 2, Y).Blocked And 4) <> 0) Then
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 2 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"
                                    MapData(X - 2, Y).Blocked = 15
                                    MapInfo.Changed = 1

                                End If

                                If ObjData(MapData(X, Y).OBJInfo.objindex).Cerrada = 1 Then
                                    If (MapData(X - 1, Y).Blocked And 1) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"
                                        MapData(X - 1, Y).Blocked = 1
                                        MapInfo.Changed = 1

                                    End If

                                    If (MapData(X, Y).Blocked And 1) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"
                                        MapData(X, Y).Blocked = 1
                                        MapInfo.Changed = 1

                                    End If

                                    If (MapData(X + 1, Y).Blocked And 1) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"
                                        MapData(X + 1, Y).Blocked = 1
                                        MapInfo.Changed = 1

                                    End If

                                    If (MapData(X - 1, Y + 1).Blocked And 4) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"
                                        MapData(X - 1, Y + 1).Blocked = 4
                                        MapInfo.Changed = 1

                                    End If

                                    If (MapData(X, Y + 1).Blocked And 4) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"
                                        MapData(X, Y + 1).Blocked = 4
                                        MapInfo.Changed = 1

                                    End If

                                    If (MapData(X + 1, Y + 1).Blocked And 4) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"
                                        MapData(X + 1, Y + 1).Blocked = 4
                                        MapInfo.Changed = 1

                                    End If

                                Else
                                    If Not FrmRender.IsBlock(X + 2, Y) And Not ((MapData(X + 2, Y).Blocked And 1) <> 0 And (MapData(X + 2, Y).Blocked And 4) <> 0) Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 2 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"

                                    End If

                                    If Not FrmRender.IsBlock(X - 2, Y) And Not ((MapData(X - 2, Y).Blocked And 1) <> 0 And (MapData(X - 2, Y).Blocked And 4) <> 0) Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 2 & ", " & Y & " :::: FALTA BLOQUEO TOTAL"

                                    End If

                                    If (MapData(X - 1, Y).Blocked And 1) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X, Y).Blocked And 1) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X + 1, Y).Blocked And 1) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & Y & " :::: FALTA BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X - 1, Y + 1).Blocked And 4) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X - 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X, Y + 1).Blocked And 4) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

                                    End If

                                    If (MapData(X + 1, Y + 1).Blocked And 4) = 0 Then
                                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X + 1 & ", " & Y + 1 & " :::: FALTA BLOQUEO PARCIAL"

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
                ' Árbol con con doble Bloqueo X,Y X-1,Y
                '******************************************************************************************
                If MapData(X, Y).OBJInfo.objindex Then
                    If (ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 4 And (ObjData(MapData(X, Y).OBJInfo.objindex).grhindex = 55638)) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            If MapData(X, Y).Blocked <> 15 Or MapData(X - 1, Y).Blocked <> 15 Then
                                MapData(X, Y).Blocked = 15
                                MapData(X - 1, Y).Blocked = 15
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Faltaba un bloq :" & MapData(X, Y).Graphic(3).grhindex

                            End If

                        Else
                            If MapData(X, Y).Blocked <> 15 Or MapData(X - 1, Y).Blocked <> 15 Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Falta un bloq " & MapData(X, Y).Graphic(3).grhindex

                            End If

                        End If

                    End If

                End If

                '******************************************************************************************
                ' Árbol con con doble Bloqueo X,Y X-1,Y
                '******************************************************************************************
                If MapData(X, Y).OBJInfo.objindex Then
                    If (ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 4 And (ObjData(MapData(X, Y).OBJInfo.objindex).grhindex = 463)) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            If MapData(X, Y).Blocked <> 15 Or MapData(X - 1, Y).Blocked <> 15 Or MapData(X, Y - 1).Blocked <> 15 Or MapData(X - 1, Y - 1).Blocked <> 15 Then
                                MapData(X, Y).Blocked = 15
                                MapData(X - 1, Y).Blocked = 15
                                MapData(X, Y - 1).Blocked = 15
                                MapData(X - 1, Y - 1).Blocked = 15
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Faltaba un bloq "

                            End If

                        Else
                            If MapData(X, Y).Blocked <> 15 Or MapData(X - 1, Y).Blocked <> 15 Or MapData(X, Y - 1).Blocked <> 15 Or MapData(X - 1, Y - 1).Blocked <> 15 Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Falta un bloq "

                            End If

                        End If

                    End If

                End If

                '******************************************************************************************
                ' Árbol con con doble grafico
                '******************************************************************************************
                If MapData(X, Y).OBJInfo.objindex Then
                    If (ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 4 And _
                       MapData(X, Y).Graphic(3).grhindex > 0 And _
                       MapData(X, Y).Graphic(3).grhindex <> 55633 And _
                       MapData(X, Y).Graphic(3).grhindex <> 55627) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Saco Árbol con doble Gráfico :" & MapData(X, Y).Graphic(3).grhindex
                            MapData(X, Y).Graphic(3).grhindex = 0
                            MapInfo.Changed = 1
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Árbol con doble Gráfico " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

                '******************************************************************************************
                ' saco bloq Especifico busqueda especial y consultas
                '******************************************************************************************
                If MapData(X, Y).Blocked = 16 Then
                    If chkReparar.Value = 1 Then
                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: BLOQUEO 16"
                        MapData(X, Y).Blocked = 0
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
                        If MapData(X, Y).Graphic(Capa).grhindex = txtBuscoGrafico.Text And controls("chkCapa" & Capa).Value = 1 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: El Grh " & txtBuscoGrafico.Text & " se encuentra en: " & X & ", " & Y & " y en Capa " & Capa

                        End If

                    Next Capa

                End If

                '******************************************************************************************
                'Arbol total en X,Y X-1,Y X-3,Y X-3,Y
                '******************************************************************************************
                If MapData(X, Y).Graphic(3).grhindex = 50988 Or MapData(X, Y).Graphic(3).grhindex = 19486 Then  'x 4 a la izq
                    If Not FrmRender.IsBlock(X, Y) Or Not FrmRender.IsBlock(X - 1, Y) Or Not FrmRender.IsBlock(X - 2, Y) Or Not FrmRender.IsBlock(X - 3, Y) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            If (X - 1 > 0 And Y > 0) Then MapData(X - 1, Y).Blocked = 15
                            If (X - 2 > 0 And Y > 0) Then MapData(X - 2, Y).Blocked = 15
                            If (X - 3 > 0 And Y > 0) Then MapData(X - 3, Y).Blocked = 15
                            MapData(X, Y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del árbol: " & X - 4 & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            If (X - 1 > 0 And Y > 0) Then MapData(X - 1, Y).Blocked = 15
                            If (X - 2 > 0 And Y > 0) Then MapData(X - 2, Y).Blocked = 15
                            If (X - 3 > 0 And Y > 0) Then MapData(X - 3, Y).Blocked = 15
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del árbol: " & X & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & "."

                        End If

                    End If

                End If

                '******************************************************************************************
                'Objetos bloq total  X,Y X-1,Y X-2,Y
                '******************************************************************************************
                If MapData(X, Y).Graphic(3).grhindex = 12754 Or MapData(X, Y).Graphic(3).grhindex = 19487 Or MapData(X, Y).Graphic(3).grhindex = 12755 Or MapData(X, Y).Graphic(3).grhindex = 19485 Or MapData(X, Y).Graphic(3).grhindex = 19491 Or MapData(X, Y).Graphic(3).grhindex = 19489 Then
                    If Not FrmRender.IsBlock(X, Y) Or Not FrmRender.IsBlock(X - 1, Y) Or Not FrmRender.IsBlock(X - 2, Y) Then
                        If chkCarteles.Value = 1 Then
                            If (X > 0 And Y > 0) Then MapData(X, Y).Blocked = 15
                            If (X - 1 > 0 And Y > 0) Then MapData(X - 1, Y).Blocked = 15
                            If (X - 2 > 0 And Y > 0) Then MapData(X - 2, Y).Blocked = 15
                            MapData(X, Y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            If (X - 1 > 0 And Y > 0) Then MapData(X - 1, Y).Blocked = 15
                            If (X - 2 > 0 And Y > 0) Then MapData(X - 2, Y).Blocked = 15
                            If (X - 3 > 0 And Y > 0) Then MapData(X - 3, Y).Blocked = 15
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & "."

                        End If

                    End If

                End If

                '******************************************************************************************
                'Arbol total en X-3,Y
                '******************************************************************************************
                'palmeras en x-3
                If MapData(X, Y).Graphic(3).grhindex = 1879 Then
                    If Not FrmRender.IsBlock(X - 3, Y) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X - 3, Y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 3 & ", " & Y & " :::: Falta bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 3 & ", " & Y & " :::: Falta bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

                '*******************************************************************************************
                'Palmeras en X-2,Y-1  X-2,Y-1 X-1,Y-2 X-1,Y-2
                '*******************************************************************************************
                If MapData(X, Y).Graphic(3).grhindex = 12174 Then
                    If Not FrmRender.IsBlock(X - 2, Y) Or Not FrmRender.IsBlock(X - 2, Y - 1) Or Not FrmRender.IsBlock(X - 2, Y - 2) Or Not FrmRender.IsBlock(X - 1, Y - 2) Or Not FrmRender.IsBlock(X - 1, Y - 1) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X - 2, Y).Blocked = 15
                            MapInfo.Changed = 1
                            If (X - 2 > 0 And Y - 1 > 0) Then MapData(X - 2, Y - 1).Blocked = 15
                            If (X - 2 > 0 And Y - 2 > 0) Then MapData(X - 2, Y - 2).Blocked = 15
                            If (X - 1 > 0 And Y - 1 > 0) Then MapData(X - 1, Y - 1).Blocked = 15
                            If (X - 1 > 0 And Y - 2 > 0) Then MapData(X - 1, Y - 2).Blocked = 15
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 1 & ", " & Y & " :::: Faltaba el bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            If (X - 2 > 0 And Y - 1 > 0) Then MapData(X - 2, Y - 1).Blocked = 15
                            If (X - 2 > 0 And Y - 2 > 0) Then MapData(X - 2, Y - 2).Blocked = 15
                            If (X - 1 > 0 And Y - 1 > 0) Then MapData(X - 1, Y - 1).Blocked = 15
                            If (X - 1 > 0 And Y - 2 > 0) Then MapData(X - 1, Y - 2).Blocked = 15
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 1 & ", " & Y & " :::: Faltaba el bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & "."

                        End If

                    End If

                End If

                '**********************************************************************************************
                'Palmeras en X-1,Y
                '**********************************************************************************************
                If MapData(X, Y).Graphic(3).grhindex = 433 Or MapData(X, Y).Graphic(3).grhindex = 460 Or MapData(X, Y).Graphic(3).grhindex = 461 Or MapData(X, Y).Graphic(3).grhindex = 1892 Or MapData(X, Y).Graphic(3).grhindex = 1877 Or MapData(X, Y).Graphic(3).grhindex = 1890 Or MapData(X, Y).Graphic(3).grhindex = 1891 Or MapData(X, Y).Graphic(3).grhindex = 1881 Then
                    If Not FrmRender.IsBlock(X - 1, Y) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X - 1, Y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 1 & ", " & Y & " :::: Faltaba el bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Palmera: " & X - 1 & ", " & Y & " :::: Faltaba el bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

                '**************************************************************************************************
                'Pinos del Polo
                '**************************************************************************************************
                If MapData(X, Y).Graphic(3).grhindex = 12581 Or MapData(X, Y).Graphic(3).grhindex = 12170 Or MapData(X, Y).Graphic(3).grhindex = 12175 Or MapData(X, Y).Graphic(3).grhindex = 12166 Or MapData(X, Y).Graphic(3).grhindex = 12168 Or MapData(X, Y).Graphic(3).grhindex = 12165 Or MapData(X, Y).Graphic(3).grhindex = 12169 Then
                    Dim isBlocked As Boolean
                    isBlocked = FrmRender.IsBlock(X, Y) And FrmRender.IsBlock(X - 1, Y) And FrmRender.IsBlock(X + 1, Y) And FrmRender.IsBlock(X, Y - 1) And FrmRender.IsBlock(X - 1, Y - 1) And FrmRender.IsBlock(X + 1, Y - 1)
                    If Not isBlocked Then
                        If FrmRender.chkArboles.Value = 1 Then
                            If X - 1 > 0 And MapData(X - 1, Y).Blocked = 0 Then MapData(X - 1, Y).Blocked = 15
                            If X + 1 < 100 And MapData(X + 1, Y).Blocked = 0 Then MapData(X + 1, Y).Blocked = 15
                            If Y - 1 > 0 And MapData(X, Y).Blocked = 0 Then MapData(X, Y).Blocked = 15
                            If X - 1 > 0 And MapData(X - 1, Y - 1).Blocked = 0 Then MapData(X - 1, Y - 1).Blocked = 15
                            If X + 1 < 100 And MapData(X + 1, Y - 1).Blocked = 0 Then MapData(X + 1, Y - 1).Blocked = 15
                            If Y - 1 > 0 And MapData(X, Y - 1).Blocked = 0 Then MapData(X, Y - 1).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X & ", " & Y & " :::: Pinos del Polo Faltaban varios Bloqueos al gráfico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            Dim printString As String
                            If X - 1 > 0 And MapData(X - 1, Y).Blocked = 0 Then
                                printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X - 1 & ", " & Y & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, Y).Graphic(3).grhindex & "."
                                Print #handle, printString

                            End If

                            If X + 1 < 100 And MapData(X + 1, Y).Blocked = 0 Then
                                printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X + 1 & ", " & Y & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, Y).Graphic(3).grhindex & "."
                                Print #handle, printString

                            End If

                            If Y - 1 > 0 And MapData(X, Y).Blocked = 0 Then
                                printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X & ", " & Y & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, Y).Graphic(3).grhindex & "."
                                Print #handle, printString

                            End If

                            If X - 1 > 0 And MapData(X - 1, Y - 1).Blocked = 0 Then
                                printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X - 1 & ", " & Y - 1 & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, Y).Graphic(3).grhindex & "."
                                Print #handle, printString

                            End If

                            If X + 1 < 100 And MapData(X + 1, Y - 1).Blocked = 0 Then
                                printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X + 1 & ", " & Y - 1 & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, Y).Graphic(3).grhindex & "."
                                Print #handle, printString

                            End If

                            If Y - 1 > 0 And MapData(X, Y - 1).Blocked = 0 Then
                                printString = FrmMain.MapPest(4).Caption & " ::: Posición del Pino: " & X & ", " & Y - 1 & " :::: Pinos del Polo Faltan Bloqueos al gráfico " & MapData(X, Y).Graphic(3).grhindex & "."
                                Print #handle, printString

                            End If

                        End If

                    End If

                End If

                '**************************************************************************************************
                'Palmeras desiereto
                '**************************************************************************************************
                If MapData(X, Y).Graphic(3).grhindex = 1880 Or MapData(X, Y).Graphic(3).grhindex = 16191 Or MapData(X, Y).Graphic(3).grhindex = 16193 Or MapData(X, Y).Graphic(3).grhindex = 19495 Or MapData(X, Y).Graphic(3).grhindex = 1878 Or MapData(X, Y).Graphic(3).grhindex = 55635 Or MapData(X, Y).Graphic(3).grhindex = 1887 Or MapData(X, Y).Graphic(3).grhindex = 1886 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                        If Not FrmRender.IsBlock(X, Y) Then
                            If FrmRender.chkArboles.Value = 1 Then
                                MapData(X, Y).Blocked = 15
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Árbol o arbusto: " & X & ", " & Y & " :::: Faltaban Bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                            Else
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición de la Árbol o arbusto: " & X & ", " & Y & " :::: Faltaban Bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex

                            End If

                        End If

                    End If

                End If

                '**************************************************************************************************
                'Palmeras desiereto
                '**************************************************************************************************
                If MapData(X, Y).Graphic(3).grhindex = 12581 Or MapData(X, Y).Graphic(3).grhindex = 32145 Or MapData(X, Y).Graphic(3).grhindex = 32160 Then 'bloques de 3 y 3 arriba
                    If Not FrmRender.IsBlock(X, Y) Or Not FrmRender.IsBlock(X - 1, Y) Or Not FrmRender.IsBlock(X + 1, Y) Or Not FrmRender.IsBlock(X, Y - 1) Or Not FrmRender.IsBlock(X - 1, Y - 1) Or Not FrmRender.IsBlock(X + 1, Y - 1) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X, y).Blocked = 15
                            MapInfo.Changed = 1
                            If X - 1 > 0 Then MapData(X - 1, Y).Blocked = 15
                            If X + 1 < 100 Then MapData(X + 1, Y).Blocked = 15
                            If Y - 1 > 0 Then MapData(X, Y - 1).Blocked = 15
                            If (X - 1 > 0 And Y - 1 > 0) Then MapData(X - 1, Y - 1).Blocked = 15
                            If (X + 1 < 100 And Y - 1 > 0) Then MapData(X + 1, Y - 1).Blocked = 15
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Faltaban bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: FALTA Bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex

                        End If

                    End If

                End If

                If MapData(X, Y).Graphic(3).grhindex = 463 Then 'bloques de 3 y 3 arriba
                    If Not FrmRender.IsBlock(X, Y) Or Not FrmRender.IsBlock(X - 1, Y) Or Not FrmRender.IsBlock(X - 2, Y) Or Not FrmRender.IsBlock(X, Y - 1) Or Not FrmRender.IsBlock(X - 1, Y - 1) Or Not FrmRender.IsBlock(X - 2, Y - 1) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X, Y).Blocked = 15
                            MapInfo.Changed = 1
                            If X - 1 > 0 Then MapData(X - 1, Y).Blocked = 15
                            If X - 2 > 0 Then MapData(X - 2, Y).Blocked = 15
                            If Y - 1 > 0 Then MapData(X, Y - 1).Blocked = 15
                            If (X - 1 > 0 And Y - 1 > 0) Then MapData(X - 1, Y - 1).Blocked = 15
                            If (X - 2 > 0 And Y - 1 > 0) Then MapData(X - 2, Y - 1).Blocked = 15
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Faltaban Bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: FALTA Bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & "."

                        End If

                    End If

                End If

                'Arboles x,y y x+1,y
                If MapData(X, Y).Graphic(3).grhindex = 6598 Or MapData(X, Y).Graphic(3).grhindex = 2549 Then
                    If Not FrmRender.IsBlock(X, Y) Or MapData(X + 1, Y).Blocked = 0 Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X, Y).Blocked = 15
                            MapData(X + 1, Y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Faltaba bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: FALTA bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & "."

                        End If

                    End If

                End If

                'Arboles x,y y x+1,y
                'Arboles x,y y x-1,y
                If MapData(X, Y).Graphic(3).grhindex = 1888 Or MapData(X, Y).Graphic(3).grhindex = 19490 Or MapData(X, Y).Graphic(3).grhindex = 19492 Then
                    If Not FrmRender.IsBlock(X, Y) Or MapData(X - 1, Y).Blocked = 0 Then
                        If FrmRender.chkArboles.Value = 1 Then
                            MapData(X, Y).Blocked = 15
                            MapData(X - 1, Y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Faltaba bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: FALTA bloqueos al grafico " & MapData(X, Y).Graphic(3).grhindex & "."

                        End If

                    End If

                End If


                '******************************************************************************************
                ' Tronco de Árbol con con doble Bloqueo X,Y X-1,Y
                '******************************************************************************************
                
                If X >= 14 And X < 87 And y >= 11 And y <= 90 Then
                    If MapData(X, y).Graphic(3).grhindex = 12579 Or MapData(X, y).Graphic(3).grhindex = 12395 Then
                        If FrmRender.chkArboles.Value = 1 Then
                            If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
                                MapData(X, y).Blocked = 2
                                MapData(X - 1, y).Blocked = 8
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Faltaba un bloq :" & MapData(X, y).Graphic(3).grhindex
                            End If
                        Else
                            If MapData(X, y).Blocked <> 2 Or MapData(X - 1, y).Blocked <> 8 Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & y & " :::: Falta un bloq " & MapData(X, y).Graphic(3).grhindex
                            End If
                        End If
                    End If
                End If


               
                '*******************************************************************************************************
                ' Objetos para bloquear en el X,Y lugar
                '*******************************************************************************************************
                If MapData(X, Y).OBJInfo.objindex Then
                    If ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 4 Then
                        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                            If Not FrmRender.IsBlock(X, Y) And Not ((MapData(X, Y).Blocked And 1) <> 0) Then
                                If FrmRender.chkArboles.Value = 1 Then
                                    MapData(X, Y).Blocked = 15
                                    MapInfo.Changed = 1
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic(3).grhindex&; " ya fue puesto."
                                Else
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: FALTA Bloqueo " & MapData(X, Y).Graphic(3).grhindex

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
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And y > (YMinMapSize + BordeY) And y < (YMaxMapSize - BordeY) Then
                        If Not FrmRender.IsBlock(X, y) And Not ((MapData(X, y).Blocked And 1) <> 0) Then
                            If FrmRender.chkArboles.Value = 1 Then
                                MapData(X, y).Blocked = 15
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición Sin Bloq : " & X & ", " & Y & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic(3).grhindex & " ya fue puesto."
                            Else
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición Sin Bloq : " & X & ", " & Y & " :::: FALTA Bloqueo " & MapData(X, Y).Graphic(3).grhindex

                            End If

                        End If

                    End If

                End If

                '*******************************************************************************************
                'Tiles sin bloquear
                '*******************************************************************************************
                If Not FrmRender.IsBlock(X, Y) Then
                    If FrmRender.IsBlock(X - 1, Y) And FrmRender.IsBlock(X + 1, Y) And FrmRender.IsBlock(X, Y + 1) And FrmRender.IsBlock(X, Y - 1) Then
                        If chkBloqueosSin.Value = 1 Then
                            MapData(X, y).Blocked = 15
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: Fue bloqueado el title sin acceso se Bloqueo ."
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: Falta Bloqueo."

                        End If

                    End If

                End If

                '*************************************************************************************************
                'NPCS Sin Body
                '*************************************************************************************************
                If FrmRender.chkNPCsSin.Value = 1 Then
                    If MapData(X, Y).npcIndex Then
                        If NpcData(MapData(X, Y).npcIndex).Body = 0 Then
                            Call EraseChar(MapData(X, Y).CharIndex)
                            MapInfo.Changed = 1
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: NPC BODY 0 "; MapData(X, Y).npcIndex & " se borro."

                        End If

                    Else
                        If BodyData(NpcData(MapData(X, Y).npcIndex).Body).Walk(1).grhindex = 0 Then

                            '                        Call EraseChar(MapData(X, y).CharIndex)
                            '                        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & y & " :::: NPC BODY SIN GRH "; MapData(X, y).NPCIndex
                        End If

                    End If

                End If

                '************************************************************************************
                'Prueba de arboles que aparecen de golpe SUBO UN LUGAR
                '************************************************************************************
                ' subo 2 lugares el arbol o lo borro si no puedo
                If MapData(X, Y).OBJInfo.objindex Then
                    If ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 4 Then
                        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y = 21 Then
                            If chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 Then
                                If (MapData(X, Y - 1).OBJInfo.objindex = 0 And MapData(X, Y - 2).OBJInfo.objindex = 0 And Not MapData(X, Y - 1).Blocked > 0 And Not MapData(X, Y - 2).Blocked > 0 And Not MapData(X - 1, Y - 2).Blocked > 0 And Not MapData(X + 1, Y - 2).Blocked > 0) Then
                                    MapData(X, Y - 2).OBJInfo.objindex = MapData(X, Y).OBJInfo.objindex
                                    MapData(X, Y - 2).Blocked = 15
                                    MapData(X, Y).Blocked = 0
                                    MapData(X, Y).OBJInfo.objindex = 0
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Subo el Árbol para que no desaparesca " & MapData(X, Y).OBJInfo.objindex
                                    MapInfo.Changed = 1
                                Else
                                    MapData(X, Y).Blocked = 0
                                    MapData(X, Y).OBJInfo.objindex = 0
                                    MapInfo.Changed = 1
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Borro el Árbol para que no desaparesca " & MapData(X, Y).OBJInfo.objindex

                                End If

                            Else
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, Y).OBJInfo.objindex

                            End If

                        End If

                    End If

                End If

                If MapData(X, Y).OBJInfo.objindex Then
                    If ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 4 Then
                        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y = 22 Then
                            If chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 Then
                                If (MapData(X, Y - 1).OBJInfo.objindex = 0 And MapData(X, Y - 2).OBJInfo.objindex = 0 And Not MapData(X, Y - 1).Blocked > 0 And Not MapData(X, Y - 2).Blocked > 0 And Not MapData(X + 1, Y - 1).Blocked > 0 And Not MapData(X - 1, Y - 2).Blocked > 0) Then
                                    MapData(X, Y - 2).OBJInfo.objindex = MapData(X, Y).OBJInfo.objindex
                                    MapData(X, Y - 2).Blocked = 15
                                    MapData(X, Y).Blocked = 0
                                    MapData(X, Y).OBJInfo.objindex = 0
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: subo el árbol para que no desaparesca " & MapData(X, Y).OBJInfo.objindex
                                    MapInfo.Changed = 1
                                Else
                                    MapData(X, Y).Blocked = 0
                                    MapData(X, Y).OBJInfo.objindex = 0
                                    MapInfo.Changed = 1
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Borro el árbol para que no desaparesca " & MapData(X, Y).OBJInfo.objindex

                                End If

                            Else
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, Y).OBJInfo.objindex

                            End If

                        End If

                    End If

                End If

                If MapData(X, Y).OBJInfo.objindex Then
                    If ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 4 Then
                        If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And (Y >= 23 And Y <= 26) Then
                            If chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 Then
                                If (MapData(X, Y + 1).OBJInfo.objindex = 0 And MapData(X, Y + 2).OBJInfo.objindex = 0 And MapData(X, Y + 3).OBJInfo.objindex = 0 And Not MapData(X, Y + 1).Blocked > 0 And Not MapData(X, Y + 2).Blocked > 0 And Not MapData(X, Y + 3).Blocked > 0 And Not MapData(X - 1, Y + 3).Blocked > 0 And Not MapData(X + 1, Y + 3).Blocked > 0) Then
                                    MapData(X, Y + 3).OBJInfo.objindex = MapData(X, Y).OBJInfo.objindex
                                    MapData(X, Y + 3).Blocked = 15
                                    MapData(X, Y).Blocked = 0
                                    MapData(X, Y).OBJInfo.objindex = 0
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Bajo el árbol para que no desaparesca " & MapData(X, Y).OBJInfo.objindex
                                    MapInfo.Changed = 1
                                Else
                                    MapData(X, Y).Blocked = 0
                                    MapData(X, Y).OBJInfo.objindex = 0
                                    MapInfo.Changed = 1
                                    Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Borro el árbol para que no desaparesca " & MapData(X, Y).OBJInfo.objindex

                                End If

                            Else
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, Y).OBJInfo.objindex

                            End If

                        End If

                    End If

                End If

                '******************************************************************************************
                ' Arbol en Agua
                '******************************************************************************************
                If MapData(X, Y).OBJInfo.objindex Then
                    If (ObjData(MapData(X, Y).OBJInfo.objindex).ObjType = 4 And (MapData(X, Y).Graphic(1).grhindex >= 1505 And MapData(X, Y).Graphic(1).grhindex <= 1520) And MapData(X, Y).Graphic(2).grhindex = 0) Then
                        If FrmRender.chkArboles.Value = 1 Then
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Árbol en el agua lo saco :" & MapData(X, Y).OBJInfo.objindex
                            MapData(X, Y).Blocked = 0
                            MapData(X, Y).OBJInfo.objindex = 0
                            MapInfo.Changed = 1
                        Else
                            Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Árbol en el agua " & MapData(X, Y).OBJInfo.objindex

                        End If

                    End If

                End If

                '***********************************************************************************************************************************
                'Arbol en su lugar solo grafico para mover estan en BloqArbolMoverXY
                '***********************************************************************************************************************************
                If IndexOf(validGrhIndexCuatro, MapData(X, Y).Graphic(3).grhindex) > -1 And MapData(X, Y).Graphic(3).grhindex <> 0 Then
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And Y > (YMinMapSize + BordeY) And Y < (YMaxMapSize - BordeY) Then
                        If Not FrmRender.IsBlock(X, Y) Then
                            If FrmRender.chkArboles.Value = 1 Then
                                MapData(X, Y).Blocked = 15
                                MapInfo.Changed = 1
                                'espejar
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Faltaba Bloqueo " & MapData(X, Y).Graphic(3).grhindex&; " ya fue puesto."
                            Else
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: FALTA Bloqueo " & MapData(X, Y).Graphic(3).grhindex

                            End If

                        End If

                    End If

                    '**********************************************************
                    'Árbol en zona de desaparecer
                    '**********************************************************
                    MapSup = 0
                    Call VerMapaArriba
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And (Y = 21 Or Y = 22) Then
                        If (chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 And MapSup = 1) Then
                            If (MapData(X, Y - 2).Graphic(3).grhindex = 0 And Not MapData(X, Y - 1).Blocked > 0 And Not MapData(X, Y - 2).Blocked > 0 And Not MapData(X - 1, Y - 2).Blocked > 0 And Not MapData(X + 1, Y - 2).Blocked > 0) And Not (MapData(X, Y).Graphic(1).grhindex >= 1505 And MapData(X, Y).Graphic(1).grhindex <= 1520) Then
                                MapData(X, Y - 2).Graphic(3).grhindex = MapData(X, Y).Graphic(3).grhindex
                                MapData(X, Y - 2).Blocked = 15
                                MapData(X, Y).Blocked = 0
                                MapData(X, Y).Graphic(3).grhindex = 0
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Subo el Árbol para que no desaparesca " & MapData(X, Y).Graphic(3).grhindex
                                MapInfo.Changed = 1
                            Else
                                MapData(X, Y).Blocked = 0
                                MapData(X, Y).Graphic(3).grhindex = 0
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Borro el Árbol para que no desaparesca " & MapData(X, Y).Graphic(3).grhindex

                            End If

                        Else
                            If MapSup = 1 Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, Y).Graphic(3).grhindex

                            End If

                        End If

                    End If

                    MapSup = 0
                    Call VerMapaArriba
                    If X > (XMinMapSize + BordeX) And X < (XMaxMapSize - BordeX) And (Y >= 23 And Y <= 26) Then
                        If (chkGraficosDe.Value = 1 And chkSoloMapa.Value = 1 And MapSup = 1) Then
                            If (MapData(X, Y + 1).Graphic(3).grhindex = 0 And MapData(X, Y + 2).Graphic(3).grhindex = 0 And MapData(X, Y + 3).Graphic(3).grhindex = 0 And Not MapData(X, Y + 1).Blocked > 0 And Not MapData(X, Y + 2).Blocked > 0 And Not MapData(X, Y + 3).Blocked > 0 And Not MapData(X - 1, Y + 3).Blocked > 0 And Not MapData(X + 1, Y + 3).Blocked > 0 And Not (MapData(X, Y).Graphic(1).grhindex >= 1505 And MapData(X, Y).Graphic(1).grhindex <= 1520)) Then
                                MapData(X, Y + 3).Graphic(3).grhindex = MapData(X, Y).Graphic(3).grhindex
                                MapData(X, Y + 3).Blocked = 15
                                MapData(X, Y).Blocked = 0
                                MapData(X, Y).Graphic(3).grhindex = 0
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Bajo el árbol para que no desaparesca " & MapData(X, Y).Graphic(3).grhindex
                                MapInfo.Changed = 1
                            Else
                                MapData(X, Y).Blocked = 0
                                MapData(X, Y).Graphic(3).grhindex = 0
                                MapInfo.Changed = 1
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Borro el árbol para que no desaparesca " & MapData(X, Y).Graphic(3).grhindex

                            End If

                        Else
                            If MapSup = 1 Then
                                Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Árbol: " & X & ", " & Y & " :::: Mover o borrar este árbol desaparece al cambiar de mapa, árbol = " & MapData(X, Y).Graphic(3).grhindex

                            End If

                        End If

                    End If

                End If

                '************************************************************************************
                'Flores y plantas bloq parcial en X,Y y X,Y+1
                '************************************************************************************
                If (MapData(X, Y).Graphic(3).grhindex >= 5298 And MapData(X, Y).Graphic(3).grhindex <= 5304) Or (MapData(X, Y).Graphic(3).grhindex >= 14399 And MapData(X, Y).Graphic(3).grhindex <= 14401) Or MapData(X, Y).Graphic(3).grhindex = 14407 Or MapData(X, Y).Graphic(3).grhindex = 14430 Or MapData(X, Y).Graphic(3).grhindex = 14431 Or MapData(X, Y).Graphic(3).grhindex = 4459 Or MapData(X, Y).Graphic(3).grhindex = 4705 Or MapData(X, Y).Graphic(3).grhindex = 5204 Or MapData(X, Y).Graphic(3).grhindex = 4704 Or MapData(X, Y).Graphic(3).grhindex = 12526 Or MapData(X, Y).Graphic(3).grhindex = 4703 Or MapData(X, Y).Graphic(3).grhindex = 4693 Or MapData(X, Y).Graphic(3).grhindex = 643 Or MapData(X, Y).Graphic(3).grhindex = 18526 Or MapData(X, Y).Graphic(3).grhindex = 548 Or MapData(X, Y).Graphic(3).grhindex = 4179 Then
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
    Dim X As Integer, Y As Integer
    Dim BordeX As Integer, BordeY As Integer
    Dim npcIndex As Integer

    ' Iterar sobre el mapa excluyendo bordes (si BordeX/Y > 0 en algún momento)
    For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
        For X = XMinMapSize + BordeX To XMaxMapSize - BordeX
            npcIndex = MapData(X, Y).npcIndex
            If npcIndex > 0 Then
                If npcIndex <= UBound(NpcData) Then
                    Print #handle, FrmMain.MapPest(4).Caption & ";" & FrmMain.txtnamemapa.Text & _
                                 ";Posición;" & X & "," & Y & _
                                 ";NPC Nº;" & npcIndex & _
                                 ";Nombre;" & NpcData(npcIndex).Name
                Else
                    Print #handle, FrmMain.MapPest(4).Caption & ";" & FrmMain.txtnamemapa.Text & _
                                 ";Posición;" & X & "," & Y & _
                                 ";NPC Nº inválido:" & npcIndex
                End If
            End If
        Next
    Next

    ' Separador
    Print #handle, FrmMain.MapPest(4).Caption & " :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::"

    ' Cierre del proceso si no se requiere más
    If Not FrmMain.MapPest(5).Visible Then
        ListadoNPCs.Enabled = False
        Close #handle
        MsgBox "Tarea finalizada", vbInformation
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
    Dim X As Integer, y As Integer, BordeX As Integer, BordeY As Integer
    If OptInformarSonidos.Value = True Then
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
    If OptVerError.Value = True Then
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

    If Not FrmMain.MapPest(5).Visible Then
        SaveallMapaFix.Enabled = False
        Call MsgBox("Tarea finalizada")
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
        Call MsgBox("Tarea finalizada")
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
110         If (MapData(X, y).Blocked <> 1 + iz) And Not MapData(X, y).Blocked = 15 Then
112             MapData(X, y).Blocked = 1 + iz
114             MapInfo.Changed = 1
116             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Grafico: " & X & ", " & y & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."

            End If

118         iz = 0
120         If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
122         If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
124         If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este
126         If (MapData(X, y + 1).Blocked <> 4 + iz) Then
128             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Grafico: " & X & ", " & y + 1 & " :::: Faltaba Bloqueo " & MapData(X, y).Graphic(3).grhindex & " ya fue puesto."
130             MapData(X, y + 1).Blocked = 4 + iz
132             MapInfo.Changed = 1

            End If

        Else
134         iz = 0
136         If FrmRender.IsNorte(X, y - 1) Then iz = iz + Norte
138         If FrmRender.IsEste(X + 1, y) Then iz = iz + Este
140         If FrmRender.IsOeste(X - 1, y) Then iz = iz + Oeste
142         If (MapData(X, y).Blocked <> 1 + iz) And Not MapData(X, y).Blocked = 15 Then
144             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Grafico: " & X & ", " & y & " :::: Falta Bloqueo " & MapData(X, y).Graphic(3).grhindex

            End If

146         iz = 0
148         If FrmRender.IsSur(X, y + 2) Then iz = iz + Sur
150         If FrmRender.IsOeste(X - 1, y + 1) Then iz = iz + Oeste
152         If FrmRender.IsEste(X + 1, y + 1) Then iz = iz + Este
154         If (MapData(X, y + 1).Blocked <> 4 + iz) And Not MapData(X, y + 1).Blocked = 15 Then
156             Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Grafico: " & X & ", " & y + 1 & " :::: Falta Bloqueo " & MapData(X, y).Graphic(3).grhindex

            End If

        End If

End Sub

Private Sub NPCsBordes(ByVal X As Integer, ByVal y As Integer) 'Mapa completo

        For Y = YMinMapSize To YMaxMapSize
            For X = XMinMapSize To XMaxMapSize
                '                If MapData(X, y).Graphic(2).grhindex = 7287 Or MapData(X, y).Graphic(2).grhindex = 7288 Or MapData(X, y).Graphic(2).grhindex = 7289 Then
                '                    MapData(X, y).Graphic(2).grhindex = 0
                '                    MapInfo.Changed = 1
                '                End If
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
                            '116                         Debug.Print igraf
118                         MapData(X, y).Graphic(1).grhindex = 0
120                         MapData(X, y).Graphic(3).grhindex = (PrimerGraficoNEW + igraf)
122                         MapInfo.Changed = 1

                        End If

124                 Next igraf

                End If

                ' ** Quitar NPCs, Objetos y Translados en los Bordes Exteriores
126             If (X < 12 Or X > 88 Or y < 10 Or y > 91) Then
                    '128                 If FrmRender.chkQuitarNPCs.Value = 1 Then
                    'Quitar NPCs
130                 If MapData(X, Y).npcIndex > 0 Then
132                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del NPC: " & X & ", " & Y & " :::: Saco el NPC fuera del Mapa." & MapData(X, Y).npcIndex
134                     EraseChar MapData(X, Y).CharIndex
136                     MapData(X, Y).npcIndex = 0
138                     MapInfo.Changed = 1

                    End If

                    ' Quitar Objetos
                    '                MapData(X, Y).OBJInfo.objindex = 0
                    '                MapData(X, Y).OBJInfo.Amount = 0
                    '                MapData(X, Y).ObjGrh.grhindex = 0
                    ' Quitar Translado
140                 If MapData(X, Y).TileExit.Map > 0 Then
142                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del transaldo fuera del mapa: " & X & ", " & Y & " :::: Translado a :" & MapData(X, Y).TileExit.Map & ", " & MapData(X, Y).TileExit.X & ", " & MapData(X, Y).TileExit.Y & " Eliminado"
144                     MapData(X, Y).TileExit.Map = 0
146                     MapData(X, Y).TileExit.X = 0
148                     MapData(X, Y).TileExit.Y = 0
150                     MapInfo.Changed = 1

                    End If

                    ' Quitar Triggers
152                 If MapData(X, Y).Trigger > 0 Then
154                     Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del fuera del mapa: " & X & ", " & Y & " :::: Trigger's :" & MapData(X, Y).Trigger & " Eliminado"
156                     MapData(X, Y).Trigger = 0
158                     MapInfo.Changed = 1

                    End If

                    '                    Else
                    '160                     If MapData(X, y).NPCIndex > 0 Then
                    '162                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del NPC: " & X + 1 & ", " & y & " :::: NPC fuera del Mapa." & MapData(X, y).NPCIndex
                    '
                    '                        End If
                    '
                    '164                     If MapData(X, y).TileExit.Map > 0 Then
                    '166                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del transaldo fuera del mapa: " & X & ", " & y & " :::: Translado a : & MapData(X, Y).TileExit.Map & ", " & MapData(X, Y).TileExit.X & ", " & MapData(X, Y).TileExit.Y"
                    '
                    '                        End If
                    '
                    '168                     If MapData(X, y).Trigger > 0 Then
                    '170                         Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición del Trigger fuera del mapa: " & X & ", " & y & " :::: Trigger's :" & MapData(X, y).Trigger
                    '
                    '                        End If
                    '                    End If
                End If

172         Next X
174     Next y

End Sub

Public Sub RepararBloqueo(ByVal X As Long, _
                          ByVal Y As Long, _
                          ByVal handle As Integer, _
                          ByVal tipo As String, _
                          ByVal mostrarGrh As Boolean)
    If MapData(X, Y).Blocked <> 15 Then
        MapData(X, Y).Blocked = 15
        MapInfo.Changed = 1
        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: Se coloca bloqueo" & IIf(mostrarGrh, " en el gráfico " & MapData(X, Y).Graphic(3).grhindex, "")

    End If

End Sub

Public Sub VerificarBloqueo(ByVal X As Long, _
                            ByVal Y As Long, _
                            ByVal handle As Integer, _
                            ByVal tipo As String)
    If MapData(X, Y).Blocked <> 15 Then
        Print #handle, FrmMain.MapPest(4).Caption & " ::: Posición: " & X & ", " & Y & " :::: Falta bloqueo en el gráfico " & MapData(X, Y).Graphic(3).grhindex

    End If

End Sub
