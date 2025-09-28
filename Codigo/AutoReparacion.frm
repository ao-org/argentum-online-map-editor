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
      Caption         =   "Autograbar bloqueos"
      Height          =   4575
      Left            =   4800
      TabIndex        =   15
      Top             =   240
      Width           =   2895
      Begin VB.CommandButton Command1 
         Caption         =   "Grabar"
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

Private Sub cmdAgregar_Click()
    Dim iniFilePath   As String
    Dim grhNumber     As Long
    Dim fileContent   As String
    Dim newContent    As String
    Dim fileNumber    As Integer
    Dim Index         As Long
    Dim agregarNumero As Boolean
    iniFilePath = App.Path & "\..\WE2024\BloqEnXYEspeciales.ini"
    grhNumber = txtGrh3bloq.Text
    ' Verificar si el archivo INI existe
    If Dir(iniFilePath) <> "" Then
        ' Leer el contenido del archivo INI
        fileNumber = FreeFile
        Open iniFilePath For Input As #fileNumber
        fileContent = Input$(LOF(fileNumber), fileNumber)
        Close #fileNumber
        ' Verificar si el número ya existe en el archivo
        Index = InStr(1, fileContent, "Valores=")
        If Index > 0 Then
            ' Verificar si el número ya existe en la línea "Valores="
            If InStr(fileContent, grhNumber & ",") > 0 Or InStr(fileContent, grhNumber & vbCrLf) > 0 Then
                MsgBox "El número ya existe en el archivo BloqEnXYEspeciales."
                Exit Sub
            Else
                ' Pedir confirmación para agregar el número
                agregarNumero = MsgBox("El número no existe en el archivo BloqEnXYEspeciales. ¿Deseas agregarlo?", vbYesNo) = vbYes
                If agregarNumero Then
                    ' Construir el nuevo contenido con el número agregado
                    newContent = Left(fileContent, Index + Len("Valores")) & grhNumber & "," & mid(fileContent, Index + Len("Valores="))
                    ' Abrir el archivo INI para escritura y sobrescribir su contenido
                    fileNumber = FreeFile
                    Open iniFilePath For Output As #fileNumber
                    Print #fileNumber, newContent
                    Close #fileNumber
                    MsgBox "Se agregó el número al archivo INI."

                End If

            End If

        Else
            MsgBox "No se encontró la línea 'Valores=' en el archivo INI."

        End If

    Else
        MsgBox "El archivo INI no existe."

    End If

    Unload Me

End Sub

Private Sub cmdAgregarGHR_Click()
    Dim iniFilePath   As String
    Dim grhNumber     As Long
    Dim fileContent   As String
    Dim newContent    As String
    Dim fileNumber    As Integer
    Dim Index         As Long
    Dim agregarNumero As Boolean
    iniFilePath = App.Path & "\..\WE2024\BloqEnXY.ini"
    grhNumber = TxtAgregar.Text
    ' Verificar si el archivo INI existe
    If Dir(iniFilePath) <> "" Then
        ' Leer el contenido del archivo INI
        fileNumber = FreeFile
        Open iniFilePath For Input As #fileNumber
        fileContent = Input$(LOF(fileNumber), fileNumber)
        Close #fileNumber
        ' Verificar si el número ya existe en el archivo
        Index = InStr(1, fileContent, "Valores=")
        If Index > 0 Then
            ' Verificar si el número ya existe en la línea "Valores="
            If InStr(fileContent, grhNumber & ",") > 0 Or InStr(fileContent, grhNumber & vbCrLf) > 0 Then
                MsgBox "El número " & TxtAgregar.Text & " ya existe en el archivo BloqEnXY.ini."
                Exit Sub
            Else
                ' Pedir confirmación para agregar el número
                agregarNumero = MsgBox("El número " & TxtAgregar.Text & " no existe en el archivo BloqEnXY.ini. ¿Deseas agregarlo?", vbYesNo) = vbYes
                If agregarNumero Then
                    ' Construir el nuevo contenido con el número agregado
                    newContent = Left(fileContent, Index + Len("Valores")) & grhNumber & "," & mid(fileContent, Index + Len("Valores="))
                    ' Abrir el archivo INI para escritura y sobrescribir su contenido
                    fileNumber = FreeFile
                    Open iniFilePath For Output As #fileNumber
                    Print #fileNumber, newContent
                    Close #fileNumber
                    MsgBox "Se agregó el número al archivo INI."

                End If

            End If

        Else
            MsgBox "No se encontró la línea 'Valores=' en el archivo INI."

        End If

    Else
        MsgBox "El archivo INI no existe."

    End If

    Unload Me

End Sub

Private Sub cmdCerrar_Click()
    Unload Me

End Sub

Private Sub CmdEliminar_Click()
    Dim filePath    As String
    Dim searchValue As String
    Dim fileContent As String
    Dim newValue    As String
    ' Obtener la ruta del archivo
    filePath = App.Path & "\..\WE2024\BloqEnXYEspeciales.ini"
    ' Obtener el valor a buscar y eliminar
    searchValue = TxtAgregar.Text
    ' Leer el contenido del archivo
    Open filePath For Input As #1
    fileContent = Input$(LOF(1), #1)
    Close #1
    ' Buscar el valor en el contenido del archivo
    newValue = Replace(fileContent, searchValue & ",", "")
    ' Verificar si el valor fue encontrado
    If newValue = fileContent Then
        MsgBox "El valor " & searchValue & " no se encontró en el archivo en BloqEnXYEspeciales.", vbInformation
    Else
        ' Mostrar confirmación y guardar los cambios
        If MsgBox("Se encontró el valor " & searchValue & " en BloqEnXYEspeciales. ¿Deseas eliminarlo?", vbQuestion + vbYesNo) = vbYes Then
            Open filePath For Output As #1
            Print #1, newValue
            Close #1

        End If

    End If

    Unload Me

End Sub

Private Sub cmdEliminarGRH_Click()
    Dim filePath    As String
    Dim searchValue As String
    Dim fileContent As String
    Dim newValue    As String
    ' Obtener la ruta del archivo
    filePath = App.Path & "\..\WE2024\BloqEnXY.ini"
    ' Obtener el valor a buscar y eliminar
    searchValue = TxtAgregar.Text
    ' Leer el contenido del archivo
    Open filePath For Input As #1
    fileContent = Input$(LOF(1), #1)
    Close #1
    ' Buscar el valor en el contenido del archivo
    newValue = Replace(fileContent, searchValue & ",", "")
    ' Verificar si el valor fue encontrado
    If newValue = fileContent Then
Private Sub Form_Activate()
    Call UpdateGRHBloqPreview

End Sub

Private Sub Form_Load()
    Call UpdateGRHBloqPreview

End Sub

Private Sub txtGrh3bloq_Change()
    Call UpdateGRHBloqPreview(txtGrh3bloq.Text)

End Sub

Private Sub TxtAgregar_Change()
    Call UpdateGRHBloqPreview(TxtAgregar.Text)

End Sub

Private Sub UpdateGRHBloqPreview(Optional ByVal RawText As String = "")
    On Error GoTo UpdateGRHBloqPreview_Err
    Dim ParsedText As String
    Dim grhIndex   As Long
    Dim maxIndex   As Long

    Call ClearGRHBloqPreview

    If RawText = "" Then
        RawText = TxtAgregar.Text

    End If

    ParsedText = Trim$(RawText)

    If ParsedText = "" Then Exit Sub

    If LCase$(Left$(ParsedText, 3)) = "grh" Then
        ParsedText = Mid$(ParsedText, 4)

    End If

    If Not IsNumeric(ParsedText) Then Exit Sub

    grhIndex = CLng(ParsedText)

    If grhIndex < 1 Then Exit Sub
    If MaxGrhs <= 0 Then Exit Sub
    If grhIndex > MaxGrhs Then Exit Sub

    maxIndex = UBound(GrhData)
    If grhIndex > maxIndex Then Exit Sub

    If GrhData(grhIndex).NumFrames = 0 And GrhData(grhIndex).FileNum > 0 Then
        Call FrmMain.LoadGrhData(grhIndex)

    End If

    Call Grh_Render_To_Hdc(GRHBloq, grhIndex, 0, 0, False)

    Exit Sub
UpdateGRHBloqPreview_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.UpdateGRHBloqPreview", Erl)

End Sub

Private Sub ClearGRHBloqPreview()
    On Error Resume Next
    GRHBloq.Cls
    Set GRHBloq.Picture = Nothing

End Sub

        MsgBox "El valor " & TxtAgregar.Text & " no se encontró en el archivo BloqEnXY.ini.", vbInformation
    Else
        ' Mostrar confirmación y guardar los cambios
        If MsgBox("Se encontró el valor " & TxtAgregar.Text & " en BloqEnXY.ini. ¿Deseas eliminarlo?", vbQuestion + vbYesNo) = vbYes Then
            Open filePath For Output As #1
            Print #1, newValue
            Close #1

        End If

    End If

    Unload Me

End Sub

Private Sub TxtNroGRH_Change()
    If TxtNroGRH.Text <> "" And IsNumeric(TxtNroGRH.Text) = True Then
        If TxtNroGRH.Text > MaxGrhs Then Exit Sub
        If TxtNroGRH.Text < 1 Then Exit Sub
        lblPNG.Caption = GrhData(TxtNroGRH.Text).FileNum
        UpdateGRHBloqPreview TxtNroGRH.Text

    End If

End Sub
