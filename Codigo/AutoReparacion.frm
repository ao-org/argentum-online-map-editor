VERSION 5.00
Begin VB.Form AutoReparacion
   Caption         =   "Autoreparacion de mapas"
   ClientHeight    =   9600
   ClientLeft      =   20160
   ClientTop       =   8460
   ClientWidth     =   7120
   LinkTopic       =   "Form4"
   ScaleHeight     =   9600
   ScaleWidth      =   7120
   Begin VB.Frame Frame1
      Caption         =   "Autograbar bloqueos (azul = GRH)"
      Height          =   9255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6855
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
         Left            =   120
         TabIndex        =   1
         Text            =   "1"
         Top             =   7920
         Width           =   1215
      End
      Begin VB.CommandButton Command1
         Caption         =   "Grabar patron"
         Height          =   360
         Left            =   120
         TabIndex        =   7
         Top             =   8880
         Width           =   6615
      End
      Begin VB.CommandButton cmdBloqAll
         Caption         =   "X"
         Height          =   255
         Left            =   3000
         TabIndex        =   6
         Top             =   8160
         Width           =   255
      End
      Begin VB.CheckBox chkBloqSide
         BackColor       =   &H80000000&
         Caption         =   "N"
         Height          =   255
         Index           =   2
         Left            =   3000
         TabIndex        =   5
         Top             =   7800
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox chkBloqSide
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Caption         =   "O"
         Height          =   255
         Index           =   1
         Left            =   2400
         TabIndex        =   4
         Top             =   8160
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox chkBloqSide
         BackColor       =   &H80000000&
         Caption         =   "S"
         Height          =   255
         Index           =   0
         Left            =   3000
         TabIndex        =   3
         Top             =   8520
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox chkBloqSide
         BackColor       =   &H80000000&
         Caption         =   "E"
         Height          =   255
         Index           =   3
         Left            =   3360
         TabIndex        =   2
         Top             =   8160
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.PictureBox GRHBloq
         Height          =   7260
         Left            =   240
         ScaleHeight     =   7200
         ScaleWidth      =   6315
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   360
         Width           =   6375
      End
      Begin VB.Label lblSelectedBlock
         Caption         =   "Bloqueo seleccionado: X,Y"
         Height          =   255
         Left            =   1560
         TabIndex        =   10
         Top             =   7920
         Width           =   2415
      End
      Begin VB.Label LblGRH
         Caption         =   "GRH"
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
         TabIndex        =   9
         Top             =   7680
         Width           =   1215
      End
   End
End
Attribute VB_Name = "AutoReparacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Const BLOQ_EDITOR_CELL_SIZE As Long = 32
Private Const BLOQ_EDITOR_MIN_OFFSET As Long = -6
Private Const BLOQ_EDITOR_MAX_OFFSET As Long = 6
Private Const BLOQ_EDITOR_MIN_OFFSET_Y As Long = -4
Private Const BLOQ_EDITOR_MAX_OFFSET_Y As Long = 5
Private Const BLOQ_DEFAULT_MASK As Byte = &HF
Private Const BLOQ_RENDER_GRH_BASE As Long = 1150
Private Const BLOQ_BLOCK_ANCHOR_OFFSET_Y_TILES As Long = 2
Private Const BLOQ_PREVIEW_OFFSET_Y_TILES As Long = 2

Private mBloqPattern(BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET, BLOQ_EDITOR_MIN_OFFSET_Y To BLOQ_EDITOR_MAX_OFFSET_Y) As Byte
Private mCurrentPreviewGrh As Long
Private mPreviewOffsetX As Long
Private mPreviewOffsetY As Long
Private mPreviewWidth As Long
Private mPreviewHeight As Long
Private mLoadingPattern As Boolean
Private mSelectedRelX As Long
Private mSelectedRelY As Long
Private mUpdatingBlockSide As Boolean







Private Sub Form_Load()

100     GRHBloq.ScaleMode = vbPixels
102     GRHBloq.AutoRedraw = False
104     GRHBloq.BackColor = vbWhite
106     GRHBloq.ToolTipText = "Click izquierdo: selecciona/agrega bloqueo con la mascara N/O/S/E. Click derecho: limpia esa celda. Azul: tile del GRH. Bloqueos: mismos graficos que en el mapa."
108     Frame1.Caption = "Autograbar bloqueos (azul = GRH, rojo = bloqueos)"
110     mSelectedRelX = 0
112     mSelectedRelY = 0
114     Call SetSelectedMask(BLOQ_DEFAULT_MASK)
116     Call MostrarSpriteBloqueo

End Sub

Private Sub Form_Activate()

100     Call DibujarSpriteYPatron

End Sub

Private Sub GRHBloq_Paint()

100     Call DibujarSpriteYPatron

End Sub

Private Sub chkBloqSide_Click(Index As Integer)

100     If mUpdatingBlockSide Then Exit Sub
102     mBloqPattern(mSelectedRelX, mSelectedRelY) = SelectedMask()
104     Call MostrarMascaraSeleccionada
106     Call DibujarSpriteYPatron

End Sub

Private Sub cmdBloqAll_Click()

100     If SelectedMask() = BLOQ_DEFAULT_MASK Then
102         Call SetSelectedMask(0)
        Else
104         Call SetSelectedMask(BLOQ_DEFAULT_MASK)
        End If

106     mBloqPattern(mSelectedRelX, mSelectedRelY) = SelectedMask()
108     Call MostrarMascaraSeleccionada
110     Call DibujarSpriteYPatron

End Sub

Private Function SelectedMask() As Byte

        Dim i As Integer

100     For i = 0 To 3
102         If chkBloqSide(i).Value = vbChecked Then SelectedMask = SelectedMask Or (2 ^ i)
104     Next i

End Function

Private Sub SetSelectedMask(ByVal blockMask As Byte)

        Dim i As Integer

100     mUpdatingBlockSide = True
102     For i = 0 To 3
104         chkBloqSide(i).Value = IIf((blockMask And (2 ^ i)) <> 0, vbChecked, vbUnchecked)
106     Next i
108     mUpdatingBlockSide = False

End Sub

Private Sub MostrarMascaraSeleccionada()

        Dim blockMask As Byte

100     blockMask = mBloqPattern(mSelectedRelX, mSelectedRelY)
102     If blockMask = 0 Then blockMask = SelectedMask()
104     Call SetSelectedMask(blockMask)
106     lblSelectedBlock.Caption = "Bloqueo " & mSelectedRelX & "," & mSelectedRelY & " = " & CStr(mBloqPattern(mSelectedRelX, mSelectedRelY))

End Sub

Private Sub TxtAgregar_Change()

100     Call MostrarSpriteBloqueo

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

112     Call SaveBloqPattern(grhIndex, blocks, BLOQ_DEFAULT_MASK, "BlockMask", "Grabado desde AutoReparacion")
114     MsgBox "Patron de bloqueo grabado para el GRH " & grhIndex & ".", vbInformation

End Sub

Private Sub GRHBloq_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

        Dim relX As Long
        Dim relY As Long

100     relX = PixelToBloqOffsetX(CLng(X))
102     relY = PixelToBloqOffsetY(CLng(Y))

104     If relX < BLOQ_EDITOR_MIN_OFFSET Or relX > BLOQ_EDITOR_MAX_OFFSET Then Exit Sub
106     If relY < BLOQ_EDITOR_MIN_OFFSET_Y Or relY > BLOQ_EDITOR_MAX_OFFSET_Y Then Exit Sub

108     mSelectedRelX = relX
110     mSelectedRelY = relY

112     If Button = vbLeftButton Then
114         If mBloqPattern(relX, relY) = 0 Then mBloqPattern(relX, relY) = SelectedMask()
        ElseIf Button = vbRightButton Then
116         mBloqPattern(relX, relY) = 0
        End If

118     Call MostrarMascaraSeleccionada
120     Call DibujarSpriteYPatron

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

120     mCurrentPreviewGrh = grhIndex
122     Frame1.Caption = "Autograbar bloqueos (azul = GRH " & grhIndex & ", rojo = bloqueos)"
124     mPreviewWidth = GrhData(grhIndex).pixelWidth
126     mPreviewHeight = GrhData(grhIndex).pixelHeight

128     Call CalcularPreviewDesdeBase

130     Debug.Print "GRHBloq preview -> GRH: " & grhIndex & " | size: " & mPreviewWidth & "x" & mPreviewHeight & " | offset: " & mPreviewOffsetX & "," & mPreviewOffsetY

132     Call CargarPatronBloqueos(grhIndex)
134     Call DibujarSpriteYPatron

End Sub

Private Sub LimpiarSpriteBloqueo()

100     On Error Resume Next
102     mCurrentPreviewGrh = 0
104     Frame1.Caption = "Autograbar bloqueos (azul = GRH, rojo = bloqueos)"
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
102         For relY = BLOQ_EDITOR_MIN_OFFSET_Y To BLOQ_EDITOR_MAX_OFFSET_Y
104             mBloqPattern(relX, relY) = 0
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

106     If LenB(blocks) = 0 Then
108         Call CargarPatronDesdeMapaActual(grhIndex)
        Else
110         offsets = Split(blocks, ";")
112         For i = 0 To UBound(offsets)
114             If LenB(Trim$(offsets(i))) > 0 Then
116                 parts = Split(Trim$(offsets(i)), ",")
118                 If UBound(parts) >= 1 Then
120                     If IsNumeric(Trim$(parts(0))) And IsNumeric(Trim$(parts(1))) Then
122                         relX = CLng(Trim$(parts(0)))
124                         relY = CLng(Trim$(parts(1)))
126                         If relX >= BLOQ_EDITOR_MIN_OFFSET And relX <= BLOQ_EDITOR_MAX_OFFSET And relY >= BLOQ_EDITOR_MIN_OFFSET_Y And relY <= BLOQ_EDITOR_MAX_OFFSET_Y Then
128                             mBloqPattern(relX, relY) = LeerMascaraBloqueo(parts)
                            End If
                        End If
                    End If
                End If
130         Next i
        End If

132     mLoadingPattern = False
134     Call MostrarMascaraSeleccionada

End Sub

Private Sub CargarPatronDesdeMapaActual(ByVal grhIndex As Long)

        Dim mapX      As Long
        Dim mapY      As Long
        Dim relX      As Long
        Dim relY      As Long
        Dim targetX   As Long
        Dim targetY   As Long
        Dim blockMask As Byte

100     For mapY = YMinMapSize To YMaxMapSize
102         For mapX = XMinMapSize To XMaxMapSize
104             If MapData(mapX, mapY).Graphic(3).grhindex = grhIndex Then
106                 For relY = BLOQ_EDITOR_MIN_OFFSET_Y To BLOQ_EDITOR_MAX_OFFSET_Y
108                     For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
110                         targetX = mapX + relX
112                         targetY = mapY + relY

114                         If targetX >= XMinMapSize And targetX <= XMaxMapSize And targetY >= YMinMapSize And targetY <= YMaxMapSize Then
116                             blockMask = MapData(targetX, targetY).blocked And BLOQ_DEFAULT_MASK
118                             If blockMask <> 0 Then mBloqPattern(relX, relY) = blockMask
                            End If
120                     Next relX
122                 Next relY
                    Exit Sub
                End If
124         Next mapX
126     Next mapY

End Sub

Private Function SerializarPatronBloqueos() As String

        Dim relX   As Long
        Dim relY   As Long
        Dim blocks As String

100     For relY = BLOQ_EDITOR_MIN_OFFSET_Y To BLOQ_EDITOR_MAX_OFFSET_Y
102         For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
104             If mBloqPattern(relX, relY) <> 0 Then
106                 If LenB(blocks) > 0 Then blocks = blocks & ";"
108                 blocks = blocks & CStr(relX) & "," & CStr(relY) & "," & CStr(mBloqPattern(relX, relY))
                End If
110         Next relX
112     Next relY

114     SerializarPatronBloqueos = blocks

End Function

Private Function LeerMascaraBloqueo(ByRef parts() As String) As Byte

100     If UBound(parts) >= 2 Then
102         If IsNumeric(Trim$(parts(2))) Then LeerMascaraBloqueo = CByte(Val(Trim$(parts(2)))) And BLOQ_DEFAULT_MASK
        End If

104     If LeerMascaraBloqueo = 0 Then LeerMascaraBloqueo = BLOQ_DEFAULT_MASK

End Function

Private Sub DibujarMascaraBloqueo(ByVal leftPx As Long, ByVal topPx As Long, ByVal blockMask As Byte, ByVal color As Long)

    Call DibujarGraficoBloqueoMapa(leftPx, topPx, blockMask)
100     Call DibujarGraficoBloqueoMapa(leftPx, topPx, blockMask)

End Sub

Private Sub DibujarGraficoBloqueoMapa(ByVal leftPx As Long, ByVal topPx As Long, ByVal blockMask As Byte)

    Dim headingIndex As Integer
    Dim headingMask  As Byte
    Dim grhIndex     As Long

    headingMask = 1

    For headingIndex = 1 To 4
        If (blockMask And headingMask) <> 0 Then
            grhIndex = BLOQ_RENDER_GRH_BASE + headingIndex
            If grhIndex > 0 And grhIndex <= MaxGrhs Then
                Call Grh_Render_To_HdcSinBorrar(GRHBloq, grhIndex, leftPx, topPx, True)
            End If
        End If

        Dim headingIndex As Integer
        Dim headingMask  As Byte
        Dim grhIndex     As Long

100     headingMask = 1

102     For headingIndex = 1 To 4
104         If (blockMask And headingMask) <> 0 Then
106             grhIndex = BLOQ_RENDER_GRH_BASE + headingIndex
108             If grhIndex > 0 And grhIndex <= MaxGrhs Then
110                 Call Grh_Render_To_HdcSinBorrar(GRHBloq, grhIndex, leftPx, topPx, True)
                End If
            End If

112         headingMask = headingMask * 2
114     Next headingIndex

        headingMask = headingMask * 2
    Next headingIndex

End Sub

Private Sub CalcularPreviewDesdeBase()

    mPreviewOffsetX = BloqAnchorPixelX()
    mPreviewOffsetY = BloqAnchorPixelY()

    If mCurrentPreviewGrh <= 0 Or mCurrentPreviewGrh > MaxGrhs Then Exit Sub

    If GrhData(mCurrentPreviewGrh).TileWidth <> 1 Then
        mPreviewOffsetX = mPreviewOffsetX - Int(GrhData(mCurrentPreviewGrh).TileWidth * (BLOQ_EDITOR_CELL_SIZE \ 2)) + (BLOQ_EDITOR_CELL_SIZE \ 2)
    End If

    If GrhData(mCurrentPreviewGrh).TileHeight <> 1 Then
        mPreviewOffsetY = mPreviewOffsetY - Int(GrhData(mCurrentPreviewGrh).TileHeight * BLOQ_EDITOR_CELL_SIZE) + BLOQ_EDITOR_CELL_SIZE
    End If
100     mPreviewOffsetX = (BloqAnchorPixelX() + (BLOQ_EDITOR_CELL_SIZE \ 2)) - (mPreviewWidth \ 2)
102     mPreviewOffsetY = (BloqAnchorPixelY() + BLOQ_EDITOR_CELL_SIZE) - mPreviewHeight - (BLOQ_BLOCK_ANCHOR_OFFSET_Y_TILES * BLOQ_EDITOR_CELL_SIZE)
102     mPreviewOffsetY = (BloqAnchorPixelY() + BLOQ_EDITOR_CELL_SIZE) - mPreviewHeight + (BLOQ_PREVIEW_OFFSET_Y_TILES * BLOQ_EDITOR_CELL_SIZE)

End Sub

Private Sub DibujarSpriteYPatron()

    GRHBloq.Cls
    If mCurrentPreviewGrh > 0 Then Call Grh_Render_To_Hdcok(GRHBloq, mCurrentPreviewGrh, mPreviewOffsetX, mPreviewOffsetY, False)
    Call DibujarGraficosBloqueos
    Call DibujarGrillaBloqueos
100     GRHBloq.Cls
102     If mCurrentPreviewGrh > 0 Then Call Grh_Render_To_Hdcok(GRHBloq, mCurrentPreviewGrh, mPreviewOffsetX, mPreviewOffsetY, False)
104     Call DibujarGraficosBloqueos
106     Call DibujarGrillaBloqueos

End Sub

Private Sub DibujarGraficosBloqueos()

        Dim relX   As Long
        Dim relY   As Long
        Dim leftPx As Long
        Dim topPx  As Long

100     For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
102         For relY = BLOQ_EDITOR_MIN_OFFSET_Y To BLOQ_EDITOR_MAX_OFFSET_Y
104             If mBloqPattern(relX, relY) <> 0 Then
106                 leftPx = BloqOffsetToPixelX(relX)
108                 topPx = BloqOffsetToPixelY(relY)
110                 Call DibujarMascaraBloqueo(leftPx, topPx, mBloqPattern(relX, relY), vbRed)
                End If
112         Next relY
114     Next relX

End Sub

Private Sub DibujarGraficosBloqueos()

    Dim relX   As Long
    Dim relY   As Long
    Dim leftPx As Long
    Dim topPx  As Long

    For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
        For relY = BLOQ_EDITOR_MIN_OFFSET_Y To BLOQ_EDITOR_MAX_OFFSET_Y
            If mBloqPattern(relX, relY) <> 0 Then
                leftPx = BloqOffsetToPixelX(relX)
                topPx = BloqOffsetToPixelY(relY)
                Call DibujarMascaraBloqueo(leftPx, topPx, mBloqPattern(relX, relY), vbRed)
            End If
        Next relY
    Next relX

End Sub

Private Sub DibujarGrillaBloqueos()

    Dim relX   As Long
    Dim relY   As Long
    Dim leftPx As Long
    Dim topPx  As Long
    Dim color  As Long

    For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
        For relY = BLOQ_EDITOR_MIN_OFFSET_Y To BLOQ_EDITOR_MAX_OFFSET_Y
            leftPx = BloqOffsetToPixelX(relX)
            topPx = BloqOffsetToPixelY(relY)

            color = RGB(180, 180, 180)
            GRHBloq.Line (leftPx, topPx)-(leftPx + BLOQ_EDITOR_CELL_SIZE, topPx + BLOQ_EDITOR_CELL_SIZE), color, B

            If relX = 0 And relY = 0 Then
                GRHBloq.Line (leftPx, topPx)-(leftPx + BLOQ_EDITOR_CELL_SIZE, topPx + BLOQ_EDITOR_CELL_SIZE), vbBlue, B
            End If

            If relX = mSelectedRelX And relY = mSelectedRelY Then
                GRHBloq.Line (leftPx + 2, topPx + 2)-(leftPx + BLOQ_EDITOR_CELL_SIZE - 2, topPx + BLOQ_EDITOR_CELL_SIZE - 2), vbGreen, B
            End If
        Next relY
    Next relX
116             If relX = mSelectedRelX And relY = mSelectedRelY Then
118                 GRHBloq.Line (leftPx + 2, topPx + 2)-(leftPx + BLOQ_EDITOR_CELL_SIZE - 2, topPx + BLOQ_EDITOR_CELL_SIZE - 2), vbGreen, B
                End If
120         Next relY
122     Next relX

End Sub

Private Function BloqAnchorPixelX() As Long

100     BloqAnchorPixelX = (GRHBloq.ScaleWidth \ 2) - (BLOQ_EDITOR_CELL_SIZE \ 2)

End Function

Private Function BloqAnchorPixelY() As Long

    BloqAnchorPixelY = ((GRHBloq.ScaleHeight - ((BLOQ_EDITOR_MAX_OFFSET_Y - BLOQ_EDITOR_MIN_OFFSET_Y + 1) * BLOQ_EDITOR_CELL_SIZE)) \ 2) _
                    + ((0 - BLOQ_EDITOR_MIN_OFFSET_Y) * BLOQ_EDITOR_CELL_SIZE)
100     BloqAnchorPixelY = ((GRHBloq.ScaleHeight - ((BLOQ_EDITOR_MAX_OFFSET_Y - BLOQ_EDITOR_MIN_OFFSET_Y + 1) * BLOQ_EDITOR_CELL_SIZE)) \ 2) _
                    + ((0 - BLOQ_EDITOR_MIN_OFFSET_Y + BLOQ_BLOCK_ANCHOR_OFFSET_Y_TILES) * BLOQ_EDITOR_CELL_SIZE)
                    + ((0 - BLOQ_EDITOR_MIN_OFFSET_Y + BLOQ_PREVIEW_OFFSET_Y_TILES) * BLOQ_EDITOR_CELL_SIZE)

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
