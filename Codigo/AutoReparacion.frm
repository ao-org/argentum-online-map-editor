VERSION 5.00
Begin VB.Form AutoReparacion 
   Caption         =   "Autoreparacion de mapas"
   ClientHeight    =   9600
   ClientLeft      =   16950
   ClientTop       =   2895
   ClientWidth     =   7125
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form4"
   ScaleHeight     =   9600
   ScaleWidth      =   7125
   Begin VB.Frame Frame1 
      Caption         =   "Autograbar bloqueos (azul = GRH)"
      Height          =   9255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6855
      Begin VB.Timer tmrPreviewAnim 
         Enabled         =   0   'False
         Interval        =   80
         Left            =   6240
         Top             =   7680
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
         Height          =   360
         Left            =   1920
         TabIndex        =   1
         Text            =   "1"
         Top             =   7920
         Width           =   735
      End
      Begin VB.ComboBox txtTrigger 
         Height          =   315
         Left            =   4080
         TabIndex        =   11
         Text            =   "0 - Sin trigger"
         Top             =   7920
         Width           =   2580
      End
      Begin VB.ComboBox cboTileGrh 
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   13
         ToolTipText     =   "GRHs disponibles en el X,Y seleccionado del mapa."
         Top             =   7920
         Width           =   1455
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
         Left            =   3120
         TabIndex        =   6
         Top             =   8280
         Width           =   255
      End
      Begin VB.CheckBox chkBloqSide 
         Caption         =   "N"
         Height          =   255
         Index           =   2
         Left            =   3120
         TabIndex        =   5
         Top             =   7920
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox chkBloqSide 
         Alignment       =   1  'Right Justify
         Caption         =   "O"
         Height          =   255
         Index           =   1
         Left            =   2520
         TabIndex        =   4
         Top             =   8280
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox chkBloqSide 
         Caption         =   "S"
         Height          =   255
         Index           =   0
         Left            =   3120
         TabIndex        =   3
         Top             =   8640
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox chkBloqSide 
         Caption         =   "E"
         Height          =   255
         Index           =   3
         Left            =   3480
         TabIndex        =   2
         Top             =   8280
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
      Begin VB.Label lblTrigger 
         Caption         =   "Trigger"
         Height          =   255
         Left            =   4080
         TabIndex        =   12
         Top             =   7680
         Width           =   1215
      End
      Begin VB.Label lblTileGrhs 
         Caption         =   "GRHs del X,Y"
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   7680
         Width           =   1455
      End
      Begin VB.Label lblSelectedBlock 
         Caption         =   "Bloqueo seleccionado: X,Y"
         Height          =   255
         Left            =   4080
         TabIndex        =   10
         Top             =   8520
         Width           =   2415
      End
      Begin VB.Label LblGRH 
         Caption         =   "GRH"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2040
         TabIndex        =   9
         Top             =   7680
         Width           =   615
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
Private Const BLOQ_CAPTURE_MIN_OFFSET As Long = -1
Private Const BLOQ_CAPTURE_MAX_OFFSET As Long = 1
Private Const BLOQ_TRIGGER_MAX_VALUE As Long = 32767
Private Const BLOQ_PREVIEW_TIMER_INTERVAL As Long = 80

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
Private mPreviewGrh As Grh
Private mPreviewLastTick As Long
Private mPreviewFont As D3DXFont
Private mSelectedMapX As Long
Private mSelectedMapY As Long
Private mUpdatingTileGrhCombo As Boolean
Private mSuppressTxtAgregarChange As Boolean







Private Sub Form_Load()

100     GRHBloq.ScaleMode = vbPixels
102     GRHBloq.AutoRedraw = False
104     tmrPreviewAnim.Interval = BLOQ_PREVIEW_TIMER_INTERVAL
106     tmrPreviewAnim.Enabled = False
108     GRHBloq.BackColor = vbWhite
110     GRHBloq.ToolTipText = "Click izquierdo: selecciona/agrega bloqueo con la mascara N/O/S/E. Click derecho: limpia esa celda. Click en el render del mapa: cambia al GRH del tile elegido. Azul: tile del GRH. Bloqueos: mismos graficos que en el mapa. Trigger: se graba para el tile del GRH."
112     Frame1.Caption = "Autograbar bloqueos (azul = GRH, rojo = bloqueos, trigger = tile GRH)"
114     mSelectedRelX = 0
116     mSelectedRelY = 0
118     Call SetSelectedMask(BLOQ_DEFAULT_MASK)
120     Call CargarComboTriggers
122     Call MostrarSpriteBloqueo

End Sub

Private Sub Form_Activate()

100     Call DibujarSpriteYPatron

End Sub

Private Sub GRHBloq_Paint()

100     Call DibujarSpriteYPatron

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    On Error GoTo Form_KeyDown_Err

    If KeyCode = vbKeyB And (Shift And vbCtrlMask) <> 0 And (Shift And vbShiftMask) = 0 And (Shift And vbAltMask) = 0 Then
        KeyCode = 0
        Call FrmRender.RepararBloqueosConAtajo
    End If

    Exit Sub
Form_KeyDown_Err:
    Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.Form_KeyDown", Erl)

End Sub

Private Sub chkBloqSide_Click(index As Integer)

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
102         If chkBloqSide(i).value = vbChecked Then SelectedMask = SelectedMask Or (2 ^ i)
104     Next i

End Function

Private Sub SetSelectedMask(ByVal blockMask As Byte)

        Dim i As Integer

100     mUpdatingBlockSide = True
102     For i = 0 To 3
104         chkBloqSide(i).value = IIf((blockMask And (2 ^ i)) <> 0, vbChecked, vbUnchecked)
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

100     If mSuppressTxtAgregarChange Then Exit Sub
102     Call MostrarSpriteBloqueo

End Sub

Private Sub cboTileGrh_Click()

        Dim grhindex As Long

100     If mUpdatingTileGrhCombo Then Exit Sub
102     If cboTileGrh.ListIndex < 0 Then Exit Sub

104     grhindex = cboTileGrh.ItemData(cboTileGrh.ListIndex)
106     If grhindex <= 0 Then Exit Sub

108     mSuppressTxtAgregarChange = True
110     TxtAgregar.Text = CStr(grhindex)
112     mSuppressTxtAgregarChange = False

114     Call PrepararSpriteBloqueo(grhindex, mSelectedMapX, mSelectedMapY, TileSeleccionadoValido())

End Sub

Private Sub txtTrigger_Change()

100     Call DibujarSpriteYPatron

End Sub

Private Sub txtTrigger_Click()

100     Call DibujarSpriteYPatron

End Sub


Private Sub Command1_Click()

        Dim grhindex            As Long
        Dim Blocks              As String
        Dim requireMode         As String
        Dim triggerValue        As Integer
        Dim ocurrenciasAplicadas As Long

100     grhindex = ObtenerGrhPreview()
102     If grhindex <= 0 Then
104         MsgBox "Ingrese un GRH valido para grabar el patron.", vbInformation
            Exit Sub
        End If

106     Blocks = SerializarPatronBloqueos(requireMode)
108     If Not TriggerPatronValido() Then
110         MsgBox "Ingrese un trigger valido para grabar el patron.", vbInformation
112         txtTrigger.SetFocus
            Exit Sub
        End If

114     triggerValue = ObtenerTriggerPatron()

116     If LenB(Blocks) = 0 And triggerValue = 0 Then
118         If MsgBox("No hay bloqueos ni trigger marcados para el GRH " & grhindex & ". Deseas grabar el patron vacio?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
        End If

120     Call SaveBloqPattern(grhindex, Blocks, BLOQ_DEFAULT_MASK, requireMode, "Grabado desde AutoReparacion", triggerValue)
122     ocurrenciasAplicadas = AplicarPatronBloqueoEnMapaActual(grhindex)
124     If ocurrenciasAplicadas > 0 Then
126         MsgBox "Patron de bloqueo/trigger grabado para el GRH " & grhindex & " y aplicado en " & ocurrenciasAplicadas & " ubicacion(es) del mapa actual.", vbInformation
        Else
128         MsgBox "Patron de bloqueo/trigger grabado para el GRH " & grhindex & ". No se encontro ese GRH en el mapa actual para aplicarlo.", vbInformation
        End If

End Sub

Private Function ObtenerTriggerPatron() As Integer

        Dim triggerText As String

100     triggerText = Trim$(txtTrigger.Text)
102     ObtenerTriggerPatron = NumeroTriggerDesdeTexto(triggerText)
104     If ObtenerTriggerPatron < 0 Then ObtenerTriggerPatron = 0

End Function

Private Function TriggerPatronValido() As Boolean

        Dim triggerText As String

100     triggerText = Trim$(txtTrigger.Text)
102     If LenB(triggerText) = 0 Then
104         TriggerPatronValido = True
            Exit Function
        End If

106     TriggerPatronValido = (NumeroTriggerDesdeTexto(triggerText) >= 0)

End Function

Private Function NumeroTriggerDesdeTexto(ByVal triggerText As String) As Integer

        Dim hashPos    As Long
        Dim charIndex  As Long
        Dim numberText As String
        Dim character  As String
        Dim triggerNum As Long

100     NumeroTriggerDesdeTexto = -1
102     triggerText = Trim$(triggerText)
104     If LenB(triggerText) = 0 Then Exit Function

106     hashPos = InStr(1, triggerText, "#")
108     If hashPos > 0 Then
110         charIndex = hashPos + 1
        Else
112         charIndex = 1
        End If

114     Do While charIndex <= Len(triggerText)
116         character = mid$(triggerText, charIndex, 1)
118         If character < "0" Or character > "9" Then Exit Do
120         numberText = numberText & character
122         charIndex = charIndex + 1
        Loop

124     If LenB(numberText) = 0 Then
126         If IsNumeric(triggerText) Then numberText = CStr(Val(triggerText))
        End If

128     If LenB(numberText) = 0 Then Exit Function

130     triggerNum = CLng(Val(numberText))
132     If triggerNum < 0 Or triggerNum > BLOQ_TRIGGER_MAX_VALUE Then Exit Function
134     NumeroTriggerDesdeTexto = CInt(triggerNum)

End Function

Private Sub CargarComboTriggers()

        Dim i             As Long
        Dim triggerNumber As Integer
        Dim triggerName   As String

        On Error GoTo CargarComboTriggers_Err

100     txtTrigger.Clear
102     txtTrigger.AddItem "0 - Sin trigger"

104     For i = 0 To FrmMain.lListado(4).ListCount - 1
106         triggerNumber = NumeroTriggerDesdeTexto(FrmMain.lListado(4).List(i))
108         If triggerNumber > 0 Then
110             triggerName = NombreTriggerDesdeListado(FrmMain.lListado(4).List(i))
112             txtTrigger.AddItem "#" & CStr(triggerNumber) & " - " & triggerName
            End If
114     Next i

116     Call MostrarTriggerEnCombo(0)
        Exit Sub

CargarComboTriggers_Err:
118     txtTrigger.Clear
120     txtTrigger.AddItem "0 - Sin trigger"
122     Call MostrarTriggerEnCombo(0)

End Sub

Private Function NombreTriggerDesdeListado(ByVal triggerText As String) As String

        Dim hashPos As Long

100     NombreTriggerDesdeListado = Trim$(triggerText)
102     hashPos = InStr(1, NombreTriggerDesdeListado, "#")
104     If hashPos > 1 Then NombreTriggerDesdeListado = Trim$(Left$(NombreTriggerDesdeListado, hashPos - 1))
106     If LenB(NombreTriggerDesdeListado) > 0 Then
108         If Right$(NombreTriggerDesdeListado, 1) = "-" Then NombreTriggerDesdeListado = Trim$(Left$(NombreTriggerDesdeListado, Len(NombreTriggerDesdeListado) - 1))
        End If
110     If LenB(NombreTriggerDesdeListado) = 0 Then NombreTriggerDesdeListado = "Trigger"

End Function

Private Sub MostrarTriggerEnCombo(ByVal triggerValue As Integer)

        Dim i As Long

100     For i = 0 To txtTrigger.ListCount - 1
102         If NumeroTriggerDesdeTexto(txtTrigger.List(i)) = triggerValue Then
104             txtTrigger.ListIndex = i
                Exit Sub
            End If
106     Next i

108     txtTrigger.Text = CStr(triggerValue)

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

        Dim grhindex    As Long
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

110     grhindex = Val(previewText)

112     If grhindex > MaxGrhs Then
114         Call LimpiarSpriteBloqueo
            Exit Sub
        End If

116     If grhindex < 1 Then
118         Call LimpiarSpriteBloqueo
            Exit Sub
        End If

120     Call PrepararSpriteBloqueo(grhindex, 0, 0, False)

End Sub

Public Sub SeleccionarGraficoMapa(ByVal mapX As Long, ByVal mapY As Long)

        Dim grhindex As Long
        Dim grhActual As Long

100     If mapX < XMinMapSize Or mapX > XMaxMapSize Then Exit Sub
102     If mapY < YMinMapSize Or mapY > YMaxMapSize Then Exit Sub

104     mSelectedMapX = mapX
106     mSelectedMapY = mapY

108     grhindex = GrhPrincipalEnTile(mapX, mapY)
110     If grhindex <= 0 Then
112         Call ActualizarListaGraficosTile(mapX, mapY, 0)
            Exit Sub
        End If

114     grhActual = ObtenerGrhPreview()
116     If GrhExisteEnTile(mapX, mapY, grhActual) Then grhindex = grhActual

118     Call ActualizarListaGraficosTile(mapX, mapY, grhindex)
120     mSuppressTxtAgregarChange = True
122     If Trim$(TxtAgregar.Text) <> CStr(grhindex) Then TxtAgregar.Text = CStr(grhindex)
124     mSuppressTxtAgregarChange = False
126     Call PrepararSpriteBloqueo(grhindex, mapX, mapY, True)

End Sub

Private Sub ActualizarListaGraficosTile(ByVal mapX As Long, ByVal mapY As Long, ByVal selectedGrh As Long)

        Dim layerIndex As Integer
        Dim grhindex   As Long
        Dim itemIndex  As Long

100     mUpdatingTileGrhCombo = True
102     cboTileGrh.Clear

104     If mapX < XMinMapSize Or mapX > XMaxMapSize Or mapY < YMinMapSize Or mapY > YMaxMapSize Then
106         mUpdatingTileGrhCombo = False
            Exit Sub
        End If

108     For layerIndex = 1 To 4
110         grhindex = MapData(mapX, mapY).Graphic(layerIndex).grhindex
112         If grhindex > 0 Then
114             cboTileGrh.AddItem "Capa " & CStr(layerIndex) & ": " & CStr(grhindex)
116             itemIndex = cboTileGrh.NewIndex
118             cboTileGrh.ItemData(itemIndex) = grhindex
120             If grhindex = selectedGrh Then cboTileGrh.ListIndex = itemIndex
            End If
122     Next layerIndex

124     If cboTileGrh.ListCount = 0 Then
126         cboTileGrh.AddItem "Sin GRH en X,Y"
128         cboTileGrh.ItemData(cboTileGrh.NewIndex) = 0
130         cboTileGrh.ListIndex = 0
132     ElseIf cboTileGrh.ListIndex < 0 Then
134         cboTileGrh.ListIndex = 0
        End If

136     mUpdatingTileGrhCombo = False

End Sub

Private Function GrhExisteEnTile(ByVal mapX As Long, ByVal mapY As Long, ByVal grhindex As Long) As Boolean

        Dim layerIndex As Integer

100     If grhindex <= 0 Then Exit Function

102     For layerIndex = 1 To 4
104         If MapData(mapX, mapY).Graphic(layerIndex).grhindex = grhindex Then
106             GrhExisteEnTile = True
                Exit Function
            End If
108     Next layerIndex

End Function

Private Function TileSeleccionadoValido() As Boolean

100     TileSeleccionadoValido = (mSelectedMapX >= XMinMapSize And mSelectedMapX <= XMaxMapSize And mSelectedMapY >= YMinMapSize And mSelectedMapY <= YMaxMapSize)

End Function

Private Function GrhPrincipalEnTile(ByVal mapX As Long, ByVal mapY As Long) As Long

        Dim layerIndex As Integer

100     For layerIndex = 4 To 1 Step -1
102         If MapData(mapX, mapY).Graphic(layerIndex).grhindex > 0 Then
104             GrhPrincipalEnTile = MapData(mapX, mapY).Graphic(layerIndex).grhindex
                Exit Function
            End If
106     Next layerIndex

End Function

Private Sub PrepararSpriteBloqueo(ByVal grhindex As Long, _
                                  ByVal sourceX As Long, _
                                  ByVal sourceY As Long, _
                                  ByVal usarPosicionMapa As Boolean)

100     mCurrentPreviewGrh = grhindex
102     Call InitGrh(mPreviewGrh, grhindex)
104     mPreviewLastTick = GetTickCount
106     tmrPreviewAnim.Enabled = (GrhData(grhindex).NumFrames > 1)
108     Frame1.Caption = "Autograbar bloqueos (azul = GRH " & grhindex & ", rojo = bloqueos, trigger = tile GRH)"
110     mPreviewWidth = GrhData(grhindex).pixelWidth
112     mPreviewHeight = GrhData(grhindex).pixelHeight

114     Call CalcularPreviewDesdeBase

116     Debug.Print "GRHBloq preview -> GRH: " & grhindex & " | size: " & mPreviewWidth & "x" & mPreviewHeight & " | offset: " & mPreviewOffsetX & "," & mPreviewOffsetY

118     Call CargarPatronBloqueos(grhindex, sourceX, sourceY, usarPosicionMapa)
120     Call DibujarSpriteYPatron

End Sub

Private Sub LimpiarSpriteBloqueo()

100     On Error Resume Next
102     tmrPreviewAnim.Enabled = False
104     mCurrentPreviewGrh = 0
106     mPreviewGrh.grhindex = 0
108     Frame1.Caption = "Autograbar bloqueos (azul = GRH, rojo = bloqueos, trigger = tile GRH)"
110     Call MostrarTriggerEnCombo(0)
112     Call LimpiarPatronBloqueos
114     GRHBloq.Cls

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

Private Sub CargarPatronBloqueos(ByVal grhindex As Long, _
                                  Optional ByVal sourceX As Long = 0, _
                                  Optional ByVal sourceY As Long = 0, _
                                  Optional ByVal usarPosicionMapa As Boolean = False)

        Dim Blocks       As String
        Dim offsets()    As String
        Dim parts()      As String
        Dim i            As Long
        Dim relX         As Long
        Dim relY         As Long
        Dim triggerValue As Integer

100     mLoadingPattern = True
102     Call LimpiarPatronBloqueos
104     Blocks = BloqPatternBlocks(grhindex)
106     triggerValue = BloqPatternTrigger(grhindex)
108     Call MostrarTriggerEnCombo(triggerValue)

110     If LenB(Blocks) = 0 Then
112         If triggerValue = 0 Then
                If usarPosicionMapa Then
                    Call CargarPatronDesdeMapaEnPosicion(grhindex, sourceX, sourceY)
                Else
                    Call CargarPatronDesdeMapaActual(grhindex)
                End If
            End If
        Else
114         offsets = Split(Blocks, ";")
116         For i = 0 To UBound(offsets)
118             If LenB(Trim$(offsets(i))) > 0 Then
120                 parts = Split(Trim$(offsets(i)), ",")
122                 If UBound(parts) >= 1 Then
124                     If IsNumeric(Trim$(parts(0))) And IsNumeric(Trim$(parts(1))) Then
126                         relX = CLng(Trim$(parts(0)))
128                         relY = CLng(Trim$(parts(1)))
130                         If relX >= BLOQ_EDITOR_MIN_OFFSET And relX <= BLOQ_EDITOR_MAX_OFFSET And relY >= BLOQ_EDITOR_MIN_OFFSET_Y And relY <= BLOQ_EDITOR_MAX_OFFSET_Y Then
132                             mBloqPattern(relX, relY) = LeerMascaraBloqueo(parts)
                            End If
                        End If
                    End If
                End If
134         Next i
        End If

136     mLoadingPattern = False
138     Call MostrarMascaraSeleccionada

End Sub

Private Sub CargarPatronDesdeMapaActual(ByVal grhindex As Long)

        Dim mapX      As Long
        Dim mapY      As Long
        Dim layerIndex As Integer

100     For mapY = YMinMapSize To YMaxMapSize
102         For mapX = XMinMapSize To XMaxMapSize
104             For layerIndex = 4 To 1 Step -1
106                 If MapData(mapX, mapY).Graphic(layerIndex).grhindex = grhindex Then
108                     Call CargarPatronDesdeMapaEnPosicion(grhindex, mapX, mapY)
                        Exit Sub
                    End If
110             Next layerIndex
112         Next mapX
114     Next mapY

End Sub

Private Sub CargarPatronDesdeMapaEnPosicion(ByVal grhindex As Long, ByVal mapX As Long, ByVal mapY As Long)

        Dim relX      As Long
        Dim relY      As Long
        Dim targetX   As Long
        Dim targetY   As Long
        Dim blockMask As Byte

100     If mapX < XMinMapSize Or mapX > XMaxMapSize Then Exit Sub
102     If mapY < YMinMapSize Or mapY > YMaxMapSize Then Exit Sub

104     Call MostrarTriggerEnCombo(MapData(mapX, mapY).trigger)
106     For relY = BLOQ_CAPTURE_MIN_OFFSET To BLOQ_CAPTURE_MAX_OFFSET
108         For relX = BLOQ_CAPTURE_MIN_OFFSET To BLOQ_CAPTURE_MAX_OFFSET
110             targetX = mapX + relX
112             targetY = mapY + relY

114             If targetX >= XMinMapSize And targetX <= XMaxMapSize And targetY >= YMinMapSize And targetY <= YMaxMapSize Then
116                 blockMask = MapData(targetX, targetY).blocked And BLOQ_DEFAULT_MASK
118                 If blockMask <> 0 Then mBloqPattern(relX, relY) = blockMask
                End If
120         Next relX
122     Next relY

End Sub

Private Function SerializarPatronBloqueos(ByRef requireMode As String) As String

        Dim relX       As Long
        Dim relY       As Long
        Dim blockMask  As Byte
        Dim Blocks     As String
        Dim blockValue As String

100     requireMode = "Block15"

102     For relY = BLOQ_EDITOR_MIN_OFFSET_Y To BLOQ_EDITOR_MAX_OFFSET_Y
104         For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
106             blockMask = mBloqPattern(relX, relY)

108             If blockMask <> 0 Then
110                 If LenB(Blocks) > 0 Then Blocks = Blocks & ";"

112                 blockValue = CStr(relX) & "," & CStr(relY)

114                 If blockMask <> BLOQ_DEFAULT_MASK Then
116                     blockValue = blockValue & "," & CStr(blockMask)
118                     requireMode = "BlockMask"
                    End If

120                 Blocks = Blocks & blockValue
                End If
122         Next relX
124     Next relY

126     SerializarPatronBloqueos = Blocks

End Function

Private Function LeerMascaraBloqueo(ByRef parts() As String) As Byte

100     If UBound(parts) >= 2 Then
102         If IsNumeric(Trim$(parts(2))) Then LeerMascaraBloqueo = CByte(Val(Trim$(parts(2)))) And BLOQ_DEFAULT_MASK
        End If

104     If LeerMascaraBloqueo = 0 Then LeerMascaraBloqueo = BLOQ_DEFAULT_MASK

End Function

Private Sub DibujarMascaraBloqueo(ByVal leftPx As Long, ByVal topPx As Long, ByVal blockMask As Byte, ByVal color As Long)

    Call DibujarGraficoBloqueoMapaEnEscena(leftPx, topPx, blockMask)

End Sub

Private Sub DibujarGraficoBloqueoMapaEnEscena(ByVal leftPx As Long, ByVal topPx As Long, ByVal blockMask As Byte)

    Dim headingIndex As Integer
    Dim headingMask  As Byte
    Dim grhindex     As Long

    headingMask = 1

    For headingIndex = 1 To 4
        If (blockMask And headingMask) <> 0 Then
            grhindex = BLOQ_RENDER_GRH_BASE + headingIndex
            If grhindex > 0 And grhindex <= MaxGrhs Then
                Call RenderGrhEnEscena(grhindex, leftPx, topPx, True)
            End If
        End If

        headingMask = headingMask * 2
    Next headingIndex

End Sub

Private Sub CalcularPreviewDesdeBase()

    mPreviewOffsetX = (BloqAnchorPixelX() + (BLOQ_EDITOR_CELL_SIZE \ 2)) - (mPreviewWidth \ 2)
    mPreviewOffsetY = (BloqAnchorPixelY() + BLOQ_EDITOR_CELL_SIZE) - mPreviewHeight

End Sub

Private Sub DibujarSpriteYPatron()

    Call DibujarPreviewDirect3D

End Sub

Private Sub DibujarPreviewDirect3D()

        Dim previewRect As RECT
        Dim sceneOpen   As Boolean

        On Error GoTo DibujarPreviewDirect3D_Err

100     With previewRect
102         .Left = 0
104         .top = 0
106         .Bottom = GRHBloq.ScaleHeight
108         .Right = GRHBloq.ScaleWidth
        End With

110     If ObtenerTriggerPatron() > 0 Then Call AsegurarFuentePreview
112     Call D3DDevice.Clear(0, ByVal 0, D3DCLEAR_TARGET, 0, 0, 0)
114     Call D3DDevice.BeginScene
116     sceneOpen = True

118     If mCurrentPreviewGrh > 0 Then Call DibujarGrhPreviewActual
120     Call DibujarGraficosBloqueos
122     Call DibujarTriggerPatronEnEscena
124     Call DibujarGrillaBloqueosEnEscena

126     sceneOpen = False
128     Call D3DDevice.EndScene
130     Call D3DDevice.Present(previewRect, ByVal 0, GRHBloq.hWnd, ByVal 0)
        Exit Sub

DibujarPreviewDirect3D_Err:
132     If sceneOpen Then Call D3DDevice.EndScene
134     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.DibujarPreviewDirect3D", Erl)
136     GRHBloq.Cls

End Sub

Private Sub tmrPreviewAnim_Timer()

100     Call AvanzarAnimacionPreview
102     Call DibujarSpriteYPatron

End Sub

Private Sub AvanzarAnimacionPreview()

        Dim currentTick As Long
        Dim elapsedMilliseconds As Single

100     If mCurrentPreviewGrh <= 0 Then Exit Sub
102     If GrhData(mCurrentPreviewGrh).NumFrames <= 1 Then Exit Sub
104     If mPreviewGrh.grhindex <> mCurrentPreviewGrh Then Call InitGrh(mPreviewGrh, mCurrentPreviewGrh)

106     currentTick = GetTickCount
108     If mPreviewLastTick <= 0 Then mPreviewLastTick = currentTick
110     elapsedMilliseconds = currentTick - mPreviewLastTick
112     mPreviewLastTick = currentTick

114     If elapsedMilliseconds <= 0 Then Exit Sub
116     If mPreviewGrh.speed <= 0 Then Exit Sub
118     mPreviewGrh.FrameCounter = mPreviewGrh.FrameCounter + (elapsedMilliseconds * GrhData(mCurrentPreviewGrh).NumFrames / mPreviewGrh.speed)

120     Do While mPreviewGrh.FrameCounter > GrhData(mCurrentPreviewGrh).NumFrames
122         mPreviewGrh.FrameCounter = mPreviewGrh.FrameCounter - GrhData(mCurrentPreviewGrh).NumFrames
        Loop

End Sub

Private Sub DibujarGrhPreviewActual()

        Dim frameIndex As Long
        Dim RenderGrh  As Long

100     RenderGrh = mCurrentPreviewGrh

102     If GrhData(mCurrentPreviewGrh).NumFrames > 1 Then
104         frameIndex = CLng(Int(mPreviewGrh.FrameCounter))
106         If frameIndex < 1 Then frameIndex = 1
108         If frameIndex > GrhData(mCurrentPreviewGrh).NumFrames Then frameIndex = GrhData(mCurrentPreviewGrh).NumFrames
110         RenderGrh = GrhData(mCurrentPreviewGrh).Frames(frameIndex)
        End If

112     Call RenderGrhEnEscena(RenderGrh, mPreviewOffsetX, mPreviewOffsetY, False)

End Sub

Private Sub RenderGrhEnEscena(ByVal grhindex As Long, ByVal screenX As Long, ByVal screenY As Long, Optional ByVal Alpha As Boolean = False)

100     If grhindex <= 0 Or grhindex > MaxGrhs Then Exit Sub
102     Call engine.Device_Box_Textured_Render(grhindex, screenX, screenY, GrhData(grhindex).pixelWidth, GrhData(grhindex).pixelHeight, COLOR_WHITE, GrhData(grhindex).sX, GrhData(grhindex).sY, _
                Alpha, 0)

End Sub

Private Sub DibujarTriggerPatronEnEscena()

    Dim triggerValue As Integer
    Dim leftPx       As Long
    Dim topPx        As Long

100     triggerValue = ObtenerTriggerPatron()
102     If triggerValue <= 0 Then Exit Sub

104     leftPx = BloqOffsetToPixelX(0)
106     topPx = BloqOffsetToPixelY(0)

108     Call Engine_Draw_Box(leftPx + 2, topPx + 2, BLOQ_EDITOR_CELL_SIZE - 4, 14, D3DColorXRGB(255, 255, 0))
110     Call DibujarBordeEnEscena(leftPx + 2, topPx + 2, BLOQ_EDITOR_CELL_SIZE - 4, 14, D3DColorXRGB(255, 0, 0))
112     Call DibujarTextoTriggerEnEscena("T" & CStr(triggerValue), leftPx + 4, topPx + 2)

End Sub

Private Sub DibujarTextoTriggerEnEscena(ByVal triggerText As String, ByVal leftPx As Long, ByVal topPx As Long)

        Dim textRect As RECT

        On Error GoTo DibujarTextoTriggerEnEscena_Err

100     Call AsegurarFuentePreview
102     If mPreviewFont Is Nothing Then Exit Sub

104     With textRect
106         .Left = leftPx
108         .top = topPx
110         .Right = leftPx + BLOQ_EDITOR_CELL_SIZE - 8
112         .Bottom = topPx + 14
        End With

114     D3DX.DrawText mPreviewFont, &HFF000000, triggerText, textRect, DT_TOP Or DT_LEFT
        Exit Sub

DibujarTextoTriggerEnEscena_Err:
116     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.DibujarTextoTriggerEnEscena", Erl)

End Sub

Private Sub AsegurarFuentePreview()

        Dim fontDesc As IFont
        Dim previewFont As New StdFont

        On Error GoTo AsegurarFuentePreview_Err

100     If Not mPreviewFont Is Nothing Then Exit Sub

102     previewFont.name = "MS Sans Serif"
104     previewFont.Size = 8
106     previewFont.bold = False
108     Set fontDesc = previewFont
110     Set mPreviewFont = D3DX.CreateFont(D3DDevice, fontDesc.hFont)
        Exit Sub

AsegurarFuentePreview_Err:
112     Set mPreviewFont = Nothing
114     Call RegistrarError(Err.Number, Err.Description, "AutoReparacion.AsegurarFuentePreview", Erl)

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

Private Sub DibujarGrillaBloqueosEnEscena()

    Dim relX   As Long
    Dim relY   As Long
    Dim leftPx As Long
    Dim topPx  As Long

    For relX = BLOQ_EDITOR_MIN_OFFSET To BLOQ_EDITOR_MAX_OFFSET
        For relY = BLOQ_EDITOR_MIN_OFFSET_Y To BLOQ_EDITOR_MAX_OFFSET_Y
            leftPx = BloqOffsetToPixelX(relX)
            topPx = BloqOffsetToPixelY(relY)

            Call DibujarBordeEnEscena(leftPx, topPx, BLOQ_EDITOR_CELL_SIZE, BLOQ_EDITOR_CELL_SIZE, D3DColorXRGB(180, 180, 180))

            If relX = 0 And relY = 0 Then
                Call DibujarBordeEnEscena(leftPx, topPx, BLOQ_EDITOR_CELL_SIZE, BLOQ_EDITOR_CELL_SIZE, D3DColorXRGB(0, 0, 255))
            End If

            If relX = mSelectedRelX And relY = mSelectedRelY Then
                Call DibujarBordeEnEscena(leftPx + 2, topPx + 2, BLOQ_EDITOR_CELL_SIZE - 4, BLOQ_EDITOR_CELL_SIZE - 4, D3DColorXRGB(0, 255, 0))
            End If
        Next relY
    Next relX

End Sub

Private Sub DibujarBordeEnEscena(ByVal leftPx As Long, ByVal topPx As Long, ByVal Width As Long, ByVal Height As Long, ByVal color As Long)

100     Call Engine_Draw_Box(leftPx, topPx, Width + 1, 1, color)
102     Call Engine_Draw_Box(leftPx, topPx + Height, Width + 1, 1, color)
104     Call Engine_Draw_Box(leftPx, topPx, 1, Height + 1, color)
106     Call Engine_Draw_Box(leftPx + Width, topPx, 1, Height + 1, color)

End Sub

Private Function BloqAnchorPixelX() As Long

100     BloqAnchorPixelX = (GRHBloq.ScaleWidth \ 2) - (BLOQ_EDITOR_CELL_SIZE \ 2)

End Function

Private Function BloqAnchorPixelY() As Long

    BloqAnchorPixelY = ((GRHBloq.ScaleHeight - ((BLOQ_EDITOR_MAX_OFFSET_Y - BLOQ_EDITOR_MIN_OFFSET_Y + 1) * BLOQ_EDITOR_CELL_SIZE)) \ 2) _
                    + ((0 - BLOQ_EDITOR_MIN_OFFSET_Y) * BLOQ_EDITOR_CELL_SIZE)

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
