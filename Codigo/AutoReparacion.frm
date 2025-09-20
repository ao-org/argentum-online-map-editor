VERSION 5.00
Begin VB.Form AutoReparacion 
   Caption         =   "Autoreparacion de mapas"
   ClientHeight    =   6960
   ClientLeft      =   20160
   ClientTop       =   8460
   ClientWidth     =   4965
   LinkTopic       =   "Form4"
   ScaleHeight     =   6960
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

Private Sub cmdAgregar_Click()

        Dim iniFilePath   As String

        Dim grhNumber     As Long

        Dim fileContent   As String

        Dim newContent    As String

        Dim fileNumber    As Integer

        Dim Index         As Long

        Dim agregarNumero As Boolean

100     iniFilePath = App.Path & "\..\AO20WEReyarB\BloqEnXYEspeciales.ini"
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

100     iniFilePath = App.Path & "\..\AO20WEReyarB\BloqEnXY.ini"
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
100     filePath = App.Path & "\..\AO20WEReyarB\BloqEnXYEspeciales.ini"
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
100     filePath = App.Path & "\..\AO20WEReyarB\BloqEnXY.ini"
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

100     Call ActualizarPreviewBloq
        Exit Sub
Form_Load_Err:
102     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.Form_Load", Erl)

104     Resume Next

End Sub

Private Sub TxtAgregar_Change()

        On Error GoTo TxtAgregar_Change_Err

100     Call ActualizarPreviewBloq
        Exit Sub
TxtAgregar_Change_Err:
102     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.TxtAgregar_Change", Erl)

104     Resume Next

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
