VERSION 5.00
Begin VB.Form AutoReparacion 
   Caption         =   "Autoreparacion de mapas"
   ClientHeight    =   6960
   ClientLeft      =   17970
   ClientTop       =   8265
   ClientWidth     =   9900
   LinkTopic       =   "Form4"
   ScaleHeight     =   6960
   ScaleWidth      =   9900
   Begin VB.Frame Frame1 
      Caption         =   "Autograbar bloqueos"
      Height          =   6615
      Left            =   4800
      TabIndex        =   15
      Top             =   120
      Width           =   4935
      Begin VB.PictureBox GRHBloq 
         Height          =   6255
         Left            =   120
         ScaleHeight     =   413
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   301
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   240
         Width           =   4575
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

Private Const TILE_SIZE As Long = 32

Private mCurrentPreviewGrh As Long
Private mGridOriginX       As Long
Private mGridOriginY       As Long
Private mGridCols          As Long
Private mGridRows          As Long
Private mGridCenterCol     As Long
Private mGridCenterRow     As Long
Private mCenterBaseX       As Long
Private mCenterBaseY       As Long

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
                    Call SaveBloqueoEntry(grhNumber, maskBloqueo)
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
                    Call SaveBloqueoEntry(grhNumber, maskBloqueo)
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
            If IsNumeric(searchValue) Then Call RemoveBloqueoEntry(CLng(searchValue))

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
        MsgBox "El valor " & TxtAgregar.Text & " no se encontró en el archivo BloqEnXY.ini.", vbInformation
    Else
        ' Mostrar confirmación y guardar los cambios
        If MsgBox("Se encontró el valor " & TxtAgregar.Text & " en BloqEnXY.ini. ¿Deseas eliminarlo?", vbQuestion + vbYesNo) = vbYes Then
            Open filePath For Output As #1
            Print #1, newValue
            Close #1
            If IsNumeric(searchValue) Then Call RemoveBloqueoEntry(CLng(searchValue))

        End If

    End If

    Unload Me

End Sub

Private Sub Form_Activate()
    Call UpdateGRHBloqPreview

End Sub

Private Sub Form_Load()
    GRHBloq.AutoRedraw = False
    Call UpdateGRHBloqPreview

End Sub

Private Sub txtGrh3bloq_Change()
    Call UpdateGRHBloqPreview(txtGrh3bloq.Text)

End Sub

Private Sub TxtAgregar_Change()
    Call UpdateGRHBloqPreview(TxtAgregar.Text)

End Sub

Private Sub UpdateGRHBloqPreview(Optional ByVal RawText As String = "", _
                                 Optional ByVal PreserveMask As Boolean = False)
    On Error GoTo UpdateGRHBloqPreview_Err
    Dim ParsedText As String
    Dim grhIndex   As Long
    Dim maxIndex   As Long
    Dim grhWidth   As Long
    Dim grhHeight  As Long
    Dim renderX    As Long
    Dim renderY    As Long
    Dim gridLeft   As Long
    Dim gridTop    As Long
    Dim gridCols   As Long
    Dim gridRows   As Long
    Dim centerCol  As Long
    Dim centerRow  As Long

    Call ClearGRHBloqPreview

    If RawText = "" Then
        RawText = TxtAgregar.Text

    End If

    ParsedText = Trim$(RawText)

    If ParsedText = "" Then Exit Sub

    If LCase$(Left$(ParsedText, 3)) = "grh" Then
        ParsedText = mid$(ParsedText, 4)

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

    grhWidth = GrhData(grhIndex).pixelWidth
    grhHeight = GrhData(grhIndex).pixelHeight

    Call ComputeGridMetrics(gridLeft, gridTop, gridCols, gridRows, centerCol, centerRow)

    If gridCols <= 0 Or gridRows <= 0 Then Exit Sub

    mCurrentPreviewGrh = grhIndex
    mGridOriginX = gridLeft
    mGridOriginY = gridTop
    mGridCols = gridCols
    mGridRows = gridRows
    mGridCenterCol = centerCol
    mGridCenterRow = centerRow
    mCenterBaseX = gridLeft + (centerCol * TILE_SIZE)
    mCenterBaseY = gridTop + (centerRow * TILE_SIZE)

    If Not PreserveMask Then
        Call SyncMaskFromDictionary(grhIndex)
    End If

    renderX = mCenterBaseX + (TILE_SIZE - grhWidth) \ 2
    renderY = mCenterBaseY + TILE_SIZE - grhHeight

    Call Grh_Render_To_Hdc(GRHBloq, grhIndex, renderX, renderY, False)

    Call DrawBloqueGrid(gridLeft, gridTop, gridCols, gridRows)

    Call DrawBloqueOverlay(mCenterBaseX, mCenterBaseY)
    Call HighlightCenterTile(mCenterBaseX, mCenterBaseY)

    GRHBloq.Refresh

    Exit Sub
UpdateGRHBloqPreview_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.UpdateGRHBloqPreview", Erl)

End Sub

Private Sub ClearGRHBloqPreview()
    On Error Resume Next
    GRHBloq.Cls
    Set GRHBloq.Picture = Nothing
    mCurrentPreviewGrh = 0
    mGridOriginX = 0
    mGridOriginY = 0
    mGridCols = 0
    mGridRows = 0
    mGridCenterCol = 0
    mGridCenterRow = 0
    mCenterBaseX = 0
    mCenterBaseY = 0

End Sub

Private Sub DrawBloqueOverlay(ByVal baseX As Long, ByVal baseY As Long)
    On Error GoTo DrawBloqueOverlay_Err
    Dim overlayIndex As Long
    Dim headingMask  As Byte
    Dim i            As Long

    headingMask = 1

    For i = 1 To 4
        If (maskBloqueo And headingMask) <> 0 Then
            overlayIndex = 1150 + i
            Call Grh_Render_To_HdcSinBorrar(GRHBloq, overlayIndex, baseX, baseY, False)

        End If

        headingMask = headingMask * 2
    Next i

    Exit Sub
DrawBloqueOverlay_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.DrawBloqueOverlay", Erl)

    Resume Next

End Sub

Private Sub DrawBloqueGrid(ByVal originX As Long, _
                           ByVal originY As Long, _
                           ByVal cols As Long, _
                           ByVal rows As Long)
    On Error GoTo DrawBloqueGrid_Err
    Dim i        As Long
    Dim widthPx  As Long
    Dim heightPx As Long

    If cols <= 0 Or rows <= 0 Then Exit Sub

    widthPx = cols * TILE_SIZE
    heightPx = rows * TILE_SIZE

    GRHBloq.DrawWidth = 1
    GRHBloq.ForeColor = QBColor(8)

    For i = 0 To cols
        GRHBloq.Line (originX + i * TILE_SIZE, originY)-(originX + i * TILE_SIZE, originY + heightPx)
    Next i

    For i = 0 To rows
        GRHBloq.Line (originX, originY + i * TILE_SIZE)-(originX + widthPx, originY + i * TILE_SIZE)
    Next i

    Exit Sub
DrawBloqueGrid_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.DrawBloqueGrid", Erl)

    Resume Next

End Sub

Private Sub HighlightCenterTile(ByVal baseX As Long, ByVal baseY As Long)
    On Error GoTo HighlightCenterTile_Err

    GRHBloq.ForeColor = QBColor(15)
    GRHBloq.Line (baseX, baseY)-(baseX + TILE_SIZE, baseY + TILE_SIZE), , B

    Exit Sub
HighlightCenterTile_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.HighlightCenterTile", Erl)

    Resume Next

End Sub

Private Sub ComputeGridMetrics(ByRef originX As Long, _
                               ByRef originY As Long, _
                               ByRef cols As Long, _
                               ByRef rows As Long, _
                               ByRef centerCol As Long, _
                               ByRef centerRow As Long)
    On Error GoTo ComputeGridMetrics_Err

    cols = GRHBloq.ScaleWidth \ TILE_SIZE
    rows = GRHBloq.ScaleHeight \ TILE_SIZE

    If cols < 1 Then cols = 1
    If rows < 1 Then rows = 1

    originX = (GRHBloq.ScaleWidth - (cols * TILE_SIZE)) \ 2
    originY = (GRHBloq.ScaleHeight - (rows * TILE_SIZE)) \ 2

    centerCol = (cols - 1) \ 2
    centerRow = (rows - 1) \ 2

    Exit Sub
ComputeGridMetrics_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.ComputeGridMetrics", Erl)

    originX = 0
    originY = 0
    cols = 0
    rows = 0
    centerCol = 0
    centerRow = 0

End Sub

Private Sub SyncMaskFromDictionary(ByVal grhNumber As Long)
    On Error GoTo SyncMaskFromDictionary_Err
    Dim dict As Object
    Dim key  As String

    key = CStr(grhNumber)

    Set dict = LoadBloqueoDictionary()

    If dict Is Nothing Then Exit Sub

    If dict.Exists(key) Then
        maskBloqueo = CByte(Val(dict(key)))
    Else
        maskBloqueo = 0

    End If

    Exit Sub
SyncMaskFromDictionary_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.SyncMaskFromDictionary", Erl)

    Resume Next

End Sub

Private Function DetermineMaskFromPoint(ByVal localX As Long, ByVal localY As Long) As Byte
    Dim halfSize As Long
    Dim dx       As Long
    Dim dy       As Long

    halfSize = TILE_SIZE \ 2
    dx = localX - halfSize
    dy = localY - halfSize

    If Abs(dx) <= TILE_SIZE \ 8 And Abs(dy) <= TILE_SIZE \ 8 Then
        DetermineMaskFromPoint = &HF
        Exit Function

    End If

    If Abs(dx) > Abs(dy) Then
        If dx < 0 Then
            DetermineMaskFromPoint = 2
        Else
            DetermineMaskFromPoint = 8

        End If
    Else
        If dy < 0 Then
            DetermineMaskFromPoint = 4
        Else
            DetermineMaskFromPoint = 1

        End If

    End If

End Function

Private Sub GRHBloq_MouseDown(Button As Integer, _
                              Shift As Integer, _
                              X As Single, _
                              Y As Single)
    On Error GoTo GRHBloq_MouseDown_Err
    Dim relativeX  As Long
    Dim relativeY  As Long
    Dim tileCol    As Long
    Dim tileRow    As Long
    Dim localX     As Long
    Dim localY     As Long
    Dim toggleMask As Byte

    If Button <> vbLeftButton Then Exit Sub
    If mCurrentPreviewGrh <= 0 Then Exit Sub
    If mGridCols <= 0 Or mGridRows <= 0 Then Exit Sub

    relativeX = CLng(X) - mGridOriginX
    relativeY = CLng(Y) - mGridOriginY

    If relativeX < 0 Or relativeY < 0 Then Exit Sub
    If relativeX >= mGridCols * TILE_SIZE Then Exit Sub
    If relativeY >= mGridRows * TILE_SIZE Then Exit Sub

    tileCol = relativeX \ TILE_SIZE
    tileRow = relativeY \ TILE_SIZE

    If tileCol <> mGridCenterCol Or tileRow <> mGridCenterRow Then Exit Sub

    localX = relativeX - (tileCol * TILE_SIZE)
    localY = relativeY - (tileRow * TILE_SIZE)

    toggleMask = DetermineMaskFromPoint(localX, localY)

    If toggleMask = &HF Then
        If maskBloqueo = &HF Then
            maskBloqueo = 0
        Else
            maskBloqueo = CByte(&HF)

        End If
    Else
        maskBloqueo = CByte(maskBloqueo Xor toggleMask)

    End If

    Call UpdateGRHBloqPreview(CStr(mCurrentPreviewGrh), True)

    Exit Sub
GRHBloq_MouseDown_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.GRHBloq_MouseDown", Erl)

    Resume Next

End Sub

Private Sub SaveBloqueoEntry(ByVal grhNumber As Long, ByVal maskValue As Byte)
    On Error GoTo SaveBloqueoEntry_Err
    Dim dict As Object

    Set dict = LoadBloqueoDictionary()

    If dict Is Nothing Then Exit Sub

    dict(CStr(grhNumber)) = CStr(maskValue)

    Call PersistBloqueoDictionary(dict)

    Exit Sub
SaveBloqueoEntry_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.SaveBloqueoEntry", Erl)

    Resume Next

End Sub

Private Sub RemoveBloqueoEntry(ByVal grhNumber As Long)
    On Error GoTo RemoveBloqueoEntry_Err
    Dim dict As Object

    Set dict = LoadBloqueoDictionary()

    If dict Is Nothing Then Exit Sub

    If dict.Exists(CStr(grhNumber)) Then dict.Remove CStr(grhNumber)

    Call PersistBloqueoDictionary(dict)

    Exit Sub
RemoveBloqueoEntry_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.RemoveBloqueoEntry", Erl)

    Resume Next

End Sub

Private Function LoadBloqueoDictionary() As Object
    On Error GoTo LoadBloqueoDictionary_Err
    Dim dict        As Object
    Dim filePath    As String
    Dim fileNumber  As Integer
    Dim fileContent As String
    Dim lines()     As String
    Dim line        As Variant
    Dim eqPos       As Long
    Dim keyText     As String
    Dim valueText   As String

    Set dict = CreateObject("Scripting.Dictionary")

    filePath = App.Path & "\..\WE2024\Bloqueos.ini"

    If Dir(filePath) <> "" Then
        fileNumber = FreeFile
        Open filePath For Input As #fileNumber

        If LOF(fileNumber) > 0 Then
            fileContent = Input$(LOF(fileNumber), fileNumber)

        End If

        Close #fileNumber

        If LenB(fileContent) > 0 Then
            lines = Split(fileContent, vbCrLf)

            For Each line In lines
                keyText = Trim$(CStr(line))

                If LenB(keyText) = 0 Then
                    ' Ignorar líneas vacías
                ElseIf Left$(keyText, 1) <> "[" Then
                    eqPos = InStr(1, keyText, "=")

                    If eqPos > 0 Then
                        valueText = Trim$(mid$(keyText, eqPos + 1))
                        keyText = Trim$(Left$(keyText, eqPos - 1))

                        If IsNumeric(keyText) And IsNumeric(valueText) Then
                            dict(CStr(CLng(keyText))) = CStr(CLng(valueText))

                        End If

                    End If

                End If

            Next line

        End If

    End If

    Set LoadBloqueoDictionary = dict

    Exit Function
LoadBloqueoDictionary_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.LoadBloqueoDictionary", Erl)

    On Error Resume Next
    Set LoadBloqueoDictionary = CreateObject("Scripting.Dictionary")

End Function

Private Sub PersistBloqueoDictionary(ByVal dict As Object)
    On Error GoTo PersistBloqueoDictionary_Err
    Dim filePath   As String
    Dim fileNumber As Integer
    Dim keys()     As Long
    Dim keyVariant As Variant
    Dim idx        As Long
    Dim i          As Long
    Dim j          As Long
    Dim temp       As Long
    Dim content    As String

    If dict Is Nothing Then Exit Sub

    filePath = App.Path & "\..\WE2024\Bloqueos.ini"

    If dict.Count > 0 Then
        ReDim keys(0 To dict.Count - 1) As Long

        idx = 0

        For Each keyVariant In dict.Keys
            keys(idx) = CLng(keyVariant)
            idx = idx + 1

        Next keyVariant

        For i = LBound(keys) To UBound(keys) - 1
            For j = i + 1 To UBound(keys)
                If keys(j) < keys(i) Then
                    temp = keys(i)
                    keys(i) = keys(j)
                    keys(j) = temp

                End If

            Next j
        Next i

        content = "[Bloqueos]" & vbCrLf

        For i = LBound(keys) To UBound(keys)
            content = content & CStr(keys(i)) & "=" & dict(CStr(keys(i))) & vbCrLf

        Next i

    Else
        content = "[Bloqueos]" & vbCrLf

    End If

    fileNumber = FreeFile
    Open filePath For Output As #fileNumber
    Print #fileNumber, content;
    Close #fileNumber

    Exit Sub
PersistBloqueoDictionary_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.PersistBloqueoDictionary", Erl)

    Resume Next

End Sub

Private Sub TxtNroGRH_Change()
    If TxtNroGRH.Text <> "" And IsNumeric(TxtNroGRH.Text) = True Then
        If TxtNroGRH.Text > MaxGrhs Then Exit Sub
        If TxtNroGRH.Text < 1 Then Exit Sub
        lblPNG.Caption = GrhData(TxtNroGRH.Text).FileNum

    End If

End Sub
