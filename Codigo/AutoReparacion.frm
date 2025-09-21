VERSION 5.00
Begin VB.Form AutoReparacion 
   Caption         =   "Autoreparacion de mapas"
   ClientHeight    =   9600
   ClientLeft      =   20160
   ClientTop       =   8460
   ClientWidth     =   4965
   LinkTopic       =   "Form4"
   ScaleHeight     =   9600
   ScaleWidth      =   4965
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
   Begin VB.Frame FraPatronTriple
      Caption         =   "Celdas a bloquear (BloqEnXYEspeciales.ini)"
      Height          =   1320
      Left            =   120
      TabIndex        =   25
      Top             =   6360
      Width           =   4575
      Begin VB.CheckBox chkPatternTriple
         Caption         =   "(-1,-1)"
         Height          =   255
         Index           =   0
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   26
         Tag             =   "-1,-1"
         Top             =   240
         Width           =   855
      End
      Begin VB.CheckBox chkPatternTriple
         Caption         =   "(0,-1)"
         Height          =   255
         Index           =   1
         Left            =   1680
         Style           =   1  'Graphical
         TabIndex        =   27
         Tag             =   "0,-1"
         Top             =   240
         Width           =   855
      End
      Begin VB.CheckBox chkPatternTriple
         Caption         =   "(1,-1)"
         Height          =   255
         Index           =   2
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   28
         Tag             =   "1,-1"
         Top             =   240
         Width           =   855
      End
      Begin VB.CheckBox chkPatternTriple
         Caption         =   "(-1,0)"
         Height          =   255
         Index           =   3
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   29
         Tag             =   "-1,0"
         Top             =   600
         Width           =   855
      End
      Begin VB.CheckBox chkPatternTriple
         Caption         =   "(0,0)"
         Height          =   255
         Index           =   4
         Left            =   1680
         Style           =   1  'Graphical
         TabIndex        =   30
         Tag             =   "0,0"
         Top             =   600
         Width           =   855
      End
      Begin VB.CheckBox chkPatternTriple
         Caption         =   "(1,0)"
         Height          =   255
         Index           =   5
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   31
         Tag             =   "1,0"
         Top             =   600
         Width           =   855
      End
      Begin VB.CheckBox chkPatternTriple
         Caption         =   "(-1,1)"
         Height          =   255
         Index           =   6
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   32
         Tag             =   "-1,1"
         Top             =   960
         Width           =   855
      End
      Begin VB.CheckBox chkPatternTriple
         Caption         =   "(0,1)"
         Height          =   255
         Index           =   7
         Left            =   1680
         Style           =   1  'Graphical
         TabIndex        =   33
         Tag             =   "0,1"
         Top             =   960
         Width           =   855
      End
      Begin VB.CheckBox chkPatternTriple
         Caption         =   "(1,1)"
         Height          =   255
         Index           =   8
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   34
         Tag             =   "1,1"
         Top             =   960
         Width           =   855
      End
   End
   Begin VB.Frame FraPatronSimple
      Caption         =   "Celdas a bloquear (BloqEnXY.ini)"
      Height          =   1320
      Left            =   120
      TabIndex        =   15
      Top             =   4920
      Width           =   4575
      Begin VB.CheckBox chkPatternSimple
         Caption         =   "(-1,-1)"
         Height          =   255
         Index           =   0
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   16
         Tag             =   "-1,-1"
         Top             =   240
         Width           =   855
      End
      Begin VB.CheckBox chkPatternSimple
         Caption         =   "(0,-1)"
         Height          =   255
         Index           =   1
         Left            =   1680
         Style           =   1  'Graphical
         TabIndex        =   17
         Tag             =   "0,-1"
         Top             =   240
         Width           =   855
      End
      Begin VB.CheckBox chkPatternSimple
         Caption         =   "(1,-1)"
         Height          =   255
         Index           =   2
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   18
         Tag             =   "1,-1"
         Top             =   240
         Width           =   855
      End
      Begin VB.CheckBox chkPatternSimple
         Caption         =   "(-1,0)"
         Height          =   255
         Index           =   3
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   19
         Tag             =   "-1,0"
         Top             =   600
         Width           =   855
      End
      Begin VB.CheckBox chkPatternSimple
         Caption         =   "(0,0)"
         Height          =   255
         Index           =   4
         Left            =   1680
         Style           =   1  'Graphical
         TabIndex        =   20
         Tag             =   "0,0"
         Top             =   600
         Width           =   855
      End
      Begin VB.CheckBox chkPatternSimple
         Caption         =   "(1,0)"
         Height          =   255
         Index           =   5
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   21
         Tag             =   "1,0"
         Top             =   600
         Width           =   855
      End
      Begin VB.CheckBox chkPatternSimple
         Caption         =   "(-1,1)"
         Height          =   255
         Index           =   6
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   22
         Tag             =   "-1,1"
         Top             =   960
         Width           =   855
      End
      Begin VB.CheckBox chkPatternSimple
         Caption         =   "(0,1)"
         Height          =   255
         Index           =   7
         Left            =   1680
         Style           =   1  'Graphical
         TabIndex        =   23
         Tag             =   "0,1"
         Top             =   960
         Width           =   855
      End
      Begin VB.CheckBox chkPatternSimple
         Caption         =   "(1,1)"
         Height          =   255
         Index           =   8
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   24
         Tag             =   "1,1"
         Top             =   960
         Width           =   855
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
      Top             =   8280
      Width           =   1215
   End
   Begin WorldEditor.lvButtons_H cmdCerrar
      Height          =   495
      Left            =   1200
      TabIndex        =   0
      Top             =   8880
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
      Top             =   8280
      Width           =   1575
   End
   Begin VB.Label LvlCorresponde
      Caption         =   "Ese GRH corresponde al Grafico"
      Height          =   255
      Left            =   2400
      TabIndex        =   3
      Top             =   7920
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
      Top             =   7920
      Width           =   2175
   End
End
Attribute VB_Name = "AutoReparacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Const BLOCK_PATTERN_SECTION As String = "BloqueosDetallados"
Private Const DEFAULT_SIMPLE_PATTERN As String = "0,0"
Private Const DEFAULT_TRIPLE_PATTERN As String = "0,0;-1,0;1,0"

Private Function GetSimpleIniPath() As String
100     GetSimpleIniPath = App.Path & "\\..\\AO20WEReyarB\\BloqEnXY.ini"

End Function

Private Function GetTripleIniPath() As String
100     GetTripleIniPath = App.Path & "\\..\\AO20WEReyarB\\BloqEnXYEspeciales.ini"

End Function

Private Sub InitializePatternSelectors()

        On Error GoTo InitializePatternSelectors_Err

100     Call ApplyPatternWithDefault(chkPatternSimple, DEFAULT_SIMPLE_PATTERN, DEFAULT_SIMPLE_PATTERN)

102     Call ApplyPatternWithDefault(chkPatternTriple, DEFAULT_TRIPLE_PATTERN, DEFAULT_TRIPLE_PATTERN)

        Exit Sub

InitializePatternSelectors_Err:

104     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.InitializePatternSelectors", Erl)

106     Resume Next

End Sub

Private Sub ApplyPatternStringToCheckboxes(ByRef controls As Variant, ByVal patternString As String)

        On Error GoTo ApplyPatternStringToCheckboxes_Err

        Dim ctrl    As VB.CheckBox

        Dim tokens() As String

        Dim i       As Long

        Dim normalized As String

100     For Each ctrl In controls

102         ctrl.Value = vbUnchecked

104     Next ctrl

106     If LenB(patternString) = 0 Then

108         Exit Sub

        End If

110     tokens = Split(patternString, ";")

112     For i = LBound(tokens) To UBound(tokens)

114         normalized = NormalizePatternToken(tokens(i))

116         If LenB(normalized) = 0 Then

118             GoTo ContinueLoop

        End If

120         For Each ctrl In controls

122             If StrComp(NormalizePatternToken(ctrl.Tag), normalized, vbTextCompare) = 0 Then

124                 ctrl.Value = vbChecked

126                 Exit For

            End If

        Next ctrl

ContinueLoop:

128     Next i

        Exit Sub

ApplyPatternStringToCheckboxes_Err:

130     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ApplyPatternStringToCheckboxes", Erl)

132     Resume Next

End Sub

Private Sub ApplyPatternWithDefault(ByRef controls As Variant, ByVal patternString As String, ByVal defaultPattern As String)

        On Error GoTo ApplyPatternWithDefault_Err

        Dim effectivePattern As String

100     effectivePattern = Trim$(patternString)

102     If LenB(effectivePattern) = 0 Then

104         effectivePattern = defaultPattern

        End If

106     Call ApplyPatternStringToCheckboxes(controls, effectivePattern)

        Exit Sub

ApplyPatternWithDefault_Err:

108     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ApplyPatternWithDefault", Erl)

110     Resume Next

End Sub

Private Function NormalizePatternToken(ByVal token As String) As String

        token = Trim$(token)

        token = Replace(token, " ", "")

        NormalizePatternToken = token

End Function

Private Function BuildPatternStringFromCheckboxes(ByRef controls As Variant) As String

        On Error GoTo BuildPatternStringFromCheckboxes_Err

        Dim order  As Variant

        Dim i      As Long

        Dim result As String

        Dim ctrl   As VB.CheckBox

100     order = Array(4, 3, 5, 1, 7, 0, 2, 6, 8)

102     For i = LBound(order) To UBound(order)

104         Set ctrl = controls(order(i))

106         If ctrl.Value = vbChecked Then

108             If LenB(result) > 0 Then

110                 result = result & ";"

            End If

112             result = result & NormalizePatternToken(ctrl.Tag)

        End If

        Next i

114     BuildPatternStringFromCheckboxes = result

        Exit Function

BuildPatternStringFromCheckboxes_Err:

116     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.BuildPatternStringFromCheckboxes", Erl)

118     BuildPatternStringFromCheckboxes = ""

120     Resume Next

End Function

Private Function SavePatternFromCheckboxes(ByRef controls As Variant, ByVal iniPath As String, ByVal grhNumber As Long) As Boolean

        On Error GoTo SavePatternFromCheckboxes_Err

        Dim patternString As String

100     patternString = BuildPatternStringFromCheckboxes(controls)

102     If LenB(patternString) = 0 Then

104         MsgBox "Selecciona al menos una celda para el bloqueo.", vbInformation

106         SavePatternFromCheckboxes = False

            Exit Function

        End If

108     Call writeprivateprofilestring(BLOCK_PATTERN_SECTION, CStr(grhNumber), patternString, iniPath)

110     SavePatternFromCheckboxes = True

        Exit Function

SavePatternFromCheckboxes_Err:

112     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.SavePatternFromCheckboxes", Erl)

114     SavePatternFromCheckboxes = False

116     Resume Next

End Function

Private Sub DeletePatternFromIni(ByVal iniPath As String, ByVal grhNumber As Long)

        On Error GoTo DeletePatternFromIni_Err

100     Call writeprivateprofilestring(BLOCK_PATTERN_SECTION, CStr(grhNumber), vbNullString, iniPath)

        Exit Sub

DeletePatternFromIni_Err:

102     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.DeletePatternFromIni", Erl)

104     Resume Next

End Sub

Private Function ReadPatternString(ByVal iniPath As String, ByVal grhNumber As Long) As String

        On Error GoTo ReadPatternString_Err

        Dim buffer As String

        Dim length As Long

100     buffer = Space$(1024)

102     length = GetPrivateProfileString(BLOCK_PATTERN_SECTION, CStr(grhNumber), "", buffer, Len(buffer), iniPath)

104     If length > 0 Then

106         ReadPatternString = Left$(buffer, length)

        Else

108         ReadPatternString = ""

        End If

        Exit Function

ReadPatternString_Err:

110     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ReadPatternString", Erl)

112     ReadPatternString = ""

114     Resume Next

End Function

Private Sub ActualizarPatronSimple()

        On Error GoTo ActualizarPatronSimple_Err

        Dim grhText As String

        Dim pattern As String

100     grhText = Trim$(TxtAgregar.Text)

102     If LenB(grhText) = 0 Or IsNumeric(grhText) = False Then

104         Call ApplyPatternWithDefault(chkPatternSimple, "", DEFAULT_SIMPLE_PATTERN)

            Exit Sub

        End If

106     pattern = ReadPatternString(GetSimpleIniPath(), CLng(grhText))

108     Call ApplyPatternWithDefault(chkPatternSimple, pattern, DEFAULT_SIMPLE_PATTERN)

        Exit Sub

ActualizarPatronSimple_Err:

110     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ActualizarPatronSimple", Erl)

112     Resume Next

End Sub

Private Sub ActualizarPatronTriple()

        On Error GoTo ActualizarPatronTriple_Err

        Dim grhText As String

        Dim pattern As String

100     grhText = Trim$(txtGrh3bloq.Text)

102     If LenB(grhText) = 0 Or IsNumeric(grhText) = False Then

104         Call ApplyPatternWithDefault(chkPatternTriple, "", DEFAULT_TRIPLE_PATTERN)

            Exit Sub

        End If

106     pattern = ReadPatternString(GetTripleIniPath(), CLng(grhText))

108     Call ApplyPatternWithDefault(chkPatternTriple, pattern, DEFAULT_TRIPLE_PATTERN)

        Exit Sub

ActualizarPatronTriple_Err:

110     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ActualizarPatronTriple", Erl)

112     Resume Next

End Sub

Public Sub ActualizarPreviewBloqEspecial()

        On Error GoTo ActualizarPreviewBloqEspecial_Err

100     Call RenderBloqEspecialPreview(txtGrh3bloq.Text)

        Exit Sub

ActualizarPreviewBloqEspecial_Err:

102     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ActualizarPreviewBloqEspecial", Erl)

104     Resume Next

End Sub

Private Sub RenderBloqEspecialPreview(ByVal grhText As String)

        On Error GoTo RenderBloqEspecialPreview_Err

        Dim candidate As Double

        Dim grhNumber As Long

100     grhText = Trim$(grhText)

102     If LenB(grhText) = 0 Then

104         Call ClearBloq3Preview

            Exit Sub

        End If

106     If IsNumeric(grhText) = False Then

108         Call ClearBloq3Preview

            Exit Sub

        End If

110     candidate = Val(grhText)

112     If candidate <> Fix(candidate) Then

114         Call ClearBloq3Preview

            Exit Sub

        End If

116     If candidate < 1# Then

118         Call ClearBloq3Preview

            Exit Sub

        End If

120     If candidate > MaxGrhs Then

122         Call ClearBloq3Preview

            Exit Sub

        End If

124     grhNumber = CLng(candidate)

126     Call Grh_Render_To_Hdc(Bloq3, grhNumber, 0, 0, False)

        Exit Sub

RenderBloqEspecialPreview_Err:

128     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.RenderBloqEspecialPreview", Erl)

130     Call ClearBloq3Preview

132     Resume Next

End Sub

Private Sub ClearBloq3Preview()

        On Error GoTo ClearBloq3Preview_Err

        Dim Picture As RECT

100     If D3DDevice Is Nothing Then

102         Bloq3.Cls

104         Bloq3.Refresh

            Exit Sub

        End If

106     With Picture

108         .Left = 0

110         .Top = 0

112         .Bottom = Bloq3.ScaleHeight

114         .Right = Bloq3.ScaleWidth

        End With

116     Call D3DDevice.BeginScene

118     Call D3DDevice.Clear(0, ByVal 0, D3DCLEAR_TARGET, 0, 1#, 0)

120     Call D3DDevice.EndScene

122     Call D3DDevice.Present(Picture, ByVal 0, Bloq3.hWnd, ByVal 0)

        Exit Sub

ClearBloq3Preview_Err:

124     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ClearBloq3Preview", Erl)

126     Resume Next

End Sub

Private Sub cmdAgregar_Click()

        Dim iniFilePath   As String

        Dim grhNumber     As Long

        Dim fileContent   As String

        Dim newContent    As String

        Dim fileNumber    As Integer

        Dim Index         As Long

        Dim agregarNumero As Boolean

        Dim patternString As String

        Dim updatePattern As VbMsgBoxResult

100     iniFilePath = GetTripleIniPath()
102     grhNumber = txtGrh3bloq.Text
104     patternString = BuildPatternStringFromCheckboxes(chkPatternTriple)

106     If LenB(patternString) = 0 Then

108         MsgBox "Selecciona al menos una celda para el bloqueo.", vbInformation

            Exit Sub

        End If

        ' Verificar si el archivo INI existe
110     If Dir(iniFilePath) <> "" Then
            ' Leer el contenido del archivo INI
112         fileNumber = FreeFile
114         Open iniFilePath For Input As #fileNumber
116         fileContent = Input$(LOF(fileNumber), fileNumber)
118         Close #fileNumber
            ' Verificar si el número ya existe en el archivo
120         Index = InStr(1, fileContent, "Valores=")

122         If Index > 0 Then

                ' Verificar si el número ya existe en la línea "Valores="
124             If InStr(fileContent, grhNumber & ",") > 0 Or InStr(fileContent, grhNumber & vbCrLf) > 0 Then

126                 updatePattern = MsgBox("El número ya existe en el archivo BloqEnXYEspeciales. ¿Deseas actualizar el patrón de bloqueo?", vbYesNo)

128                 If updatePattern = vbYes Then

130                     Call writeprivateprofilestring(BLOCK_PATTERN_SECTION, CStr(grhNumber), patternString, iniFilePath)

132                     MsgBox "Se actualizó el patrón de bloqueo en BloqEnXYEspeciales.ini."

                End If

                Exit Sub

            Else
                    ' Pedir confirmación para agregar el número
134                 agregarNumero = MsgBox("El número no existe en el archivo BloqEnXYEspeciales. ¿Deseas agregarlo?", vbYesNo) = vbYes

136                 If agregarNumero Then
                        ' Construir el nuevo contenido con el número agregado
138                     newContent = Left(fileContent, Index + Len("Valores")) & grhNumber & "," & mid(fileContent, Index + Len("Valores="))
                        ' Abrir el archivo INI para escritura y sobrescribir su contenido
140                     fileNumber = FreeFile
142                     Open iniFilePath For Output As #fileNumber
144                     Print #fileNumber, newContent
146                     Close #fileNumber

148                     Call writeprivateprofilestring(BLOCK_PATTERN_SECTION, CStr(grhNumber), patternString, iniFilePath)

150                     MsgBox "Se agregó el número y se guardó el patrón de bloqueo en BloqEnXYEspeciales.ini."

                    End If

                End If

            Else
152             MsgBox "No se encontró la línea 'Valores=' en el archivo INI."

            End If

        Else
154         MsgBox "El archivo INI no existe."

        End If

156     Unload Me

End Sub

Private Sub cmdAgregarGHR_Click()

        Dim iniFilePath   As String

        Dim grhNumber     As Long

        Dim fileContent   As String

        Dim newContent    As String

        Dim fileNumber    As Integer

        Dim Index         As Long

        Dim agregarNumero As Boolean

        Dim patternString As String

        Dim updatePattern As VbMsgBoxResult

100     iniFilePath = GetSimpleIniPath()
102     grhNumber = TxtAgregar.Text
104     patternString = BuildPatternStringFromCheckboxes(chkPatternSimple)

106     If LenB(patternString) = 0 Then

108         MsgBox "Selecciona al menos una celda para el bloqueo.", vbInformation

            Exit Sub

        End If

        ' Verificar si el archivo INI existe
110     If Dir(iniFilePath) <> "" Then
            ' Leer el contenido del archivo INI
112         fileNumber = FreeFile
114         Open iniFilePath For Input As #fileNumber
116         fileContent = Input$(LOF(fileNumber), fileNumber)
118         Close #fileNumber
            ' Verificar si el número ya existe en el archivo
120         Index = InStr(1, fileContent, "Valores=")

122         If Index > 0 Then

                ' Verificar si el número ya existe en la línea "Valores="
124             If InStr(fileContent, grhNumber & ",") > 0 Or InStr(fileContent, grhNumber & vbCrLf) > 0 Then

126                 updatePattern = MsgBox("El número " & TxtAgregar.Text & " ya existe en el archivo BloqEnXY.ini. ¿Deseas actualizar el patrón de bloqueo?", vbYesNo)

128                 If updatePattern = vbYes Then

130                     Call writeprivateprofilestring(BLOCK_PATTERN_SECTION, CStr(grhNumber), patternString, iniFilePath)

132                     MsgBox "Se actualizó el patrón de bloqueo en BloqEnXY.ini."

                End If

                Exit Sub

            Else
                    ' Pedir confirmación para agregar el número
134                 agregarNumero = MsgBox("El número " & TxtAgregar.Text & " no existe en el archivo BloqEnXY.ini. ¿Deseas agregarlo?", vbYesNo) = vbYes

136                 If agregarNumero Then
                        ' Construir el nuevo contenido con el número agregado
138                     newContent = Left(fileContent, Index + Len("Valores")) & grhNumber & "," & mid(fileContent, Index + Len("Valores="))
                        ' Abrir el archivo INI para escritura y sobrescribir su contenido
140                     fileNumber = FreeFile
142                     Open iniFilePath For Output As #fileNumber
144                     Print #fileNumber, newContent
146                     Close #fileNumber

148                     Call writeprivateprofilestring(BLOCK_PATTERN_SECTION, CStr(grhNumber), patternString, iniFilePath)

150                     MsgBox "Se agregó el número y se guardó el patrón de bloqueo en BloqEnXY.ini."

                    End If

                End If

            Else
152             MsgBox "No se encontró la línea 'Valores=' en el archivo INI."

            End If

        Else
154         MsgBox "El archivo INI no existe."

        End If

156     Unload Me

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
100     filePath = GetTripleIniPath()
        ' Obtener el valor a buscar y eliminar
102     searchValue = txtGrh3bloq.Text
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

124             If IsNumeric(searchValue) Then

126                 Call DeletePatternFromIni(filePath, CLng(searchValue))

            End If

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
100     filePath = GetSimpleIniPath()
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
Private Sub Form_Load()

        On Error GoTo Form_Load_Err

100     Call InitializePatternSelectors

102     Call ActualizarPatronSimple

104     Call ActualizarPatronTriple

106     Call ActualizarPreviewBloq

108     Call ActualizarPreviewBloqEspecial

        Exit Sub
Form_Load_Err:
102     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.Form_Load", Erl)

104     Resume Next

End Sub

Private Sub TxtAgregar_Change()

        On Error GoTo TxtAgregar_Change_Err

100     Call ActualizarPatronSimple
102     Call ActualizarPreviewBloq
        Exit Sub
TxtAgregar_Change_Err:
104     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.TxtAgregar_Change", Erl)

106     Resume Next

End Sub


Private Sub txtGrh3bloq_Change()

        On Error GoTo txtGrh3bloq_Change_Err

100     Call ActualizarPatronTriple

102     Call ActualizarPreviewBloqEspecial

        Exit Sub
txtGrh3bloq_Change_Err:
104     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.txtGrh3bloq_Change", Erl)

106     Resume Next

End Sub


Public Sub ActualizarPreviewBloq()

        On Error GoTo ActualizarPreviewBloq_Err

100     Call RenderBloqPreview(TxtAgregar.Text)
        Exit Sub
ActualizarPreviewBloq_Err:
102     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ActualizarPreviewBloq", Erl)

104     Resume Next

End Sub

Private Sub RenderBloqPreview(ByVal grhText As String)

        On Error GoTo RenderBloqPreview_Err

        Dim candidate As Double

        Dim grhNumber As Long

100     grhText = Trim$(grhText)

102     If LenB(grhText) = 0 Then
104         Call ClearBloq1Preview
            Exit Sub

        End If

106     If IsNumeric(grhText) = False Then
108         Call ClearBloq1Preview
            Exit Sub

        End If

110     candidate = Val(grhText)

112     If candidate <> Fix(candidate) Then
114         Call ClearBloq1Preview
            Exit Sub

        End If

116     If candidate < 1# Then
118         Call ClearBloq1Preview
            Exit Sub

        End If

120     If candidate > MaxGrhs Then
122         Call ClearBloq1Preview
            Exit Sub

        End If

124     grhNumber = CLng(candidate)

126     Call Grh_Render_To_Hdc(bloq1, grhNumber, 0, 0, False)
        Exit Sub
RenderBloqPreview_Err:
128     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.RenderBloqPreview", Erl)

130     Call ClearBloq1Preview

132     Resume Next

End Sub

Private Sub ClearBloq1Preview()

        On Error GoTo ClearBloq1Preview_Err

        Dim Picture As RECT

100     If D3DDevice Is Nothing Then
102         bloq1.Cls
104         bloq1.Refresh
            Exit Sub

        End If

106     With Picture
108         .Left = 0
110         .Top = 0
112         .Bottom = bloq1.ScaleHeight
114         .Right = bloq1.ScaleWidth

        End With

116     Call D3DDevice.BeginScene
118     Call D3DDevice.Clear(0, ByVal 0, D3DCLEAR_TARGET, 0, 1#, 0)
120     Call D3DDevice.EndScene
122     Call D3DDevice.Present(Picture, ByVal 0, bloq1.hWnd, ByVal 0)
        Exit Sub
ClearBloq1Preview_Err:
124     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ClearBloq1Preview", Erl)

126     Resume Next

End Sub
114         MsgBox "El valor " & TxtAgregar.Text & " no se encontró en el archivo BloqEnXY.ini.", vbInformation
        Else

            ' Mostrar confirmación y guardar los cambios
116         If MsgBox("Se encontró el valor " & TxtAgregar.Text & " en BloqEnXY.ini. ¿Deseas eliminarlo?", vbQuestion + vbYesNo) = vbYes Then
118             Open filePath For Output As #1
120             Print #1, newValue
122             Close #1

124             If IsNumeric(searchValue) Then

126                 Call DeletePatternFromIni(filePath, CLng(searchValue))

            End If

            End If

        End If

124     Unload Me

End Sub

Private Sub TxtNroGRH_Change()

100     If TxtNroGRH.Text <> "" And IsNumeric(TxtNroGRH.Text) = True Then
102         If TxtNroGRH.Text > MaxGrhs Then Exit Sub
104         If TxtNroGRH.Text < 1 Then Exit Sub
106         lblPNG.Caption = GrhData(TxtNroGRH.Text).FileNum

        End If

End Sub
