VERSION 5.00
Begin VB.Form FrmBloques 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Bloques"
   ClientHeight    =   4710
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   6375
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "FrmBloques.frx":0000
   ScaleHeight     =   4710
   ScaleWidth      =   6375
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picture1 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3675
      Left            =   2280
      ScaleHeight     =   252.904
      ScaleMode       =   0  'User
      ScaleWidth      =   248
      TabIndex        =   4
      Top             =   120
      Width           =   3720
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Insertar en Ultimo click"
      Height          =   495
      Left            =   240
      TabIndex        =   2
      Top             =   3000
      Width           =   1695
   End
   Begin VB.ListBox List1 
      Height          =   2400
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Width           =   2055
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      ItemData        =   "FrmBloques.frx":0342
      Left            =   120
      List            =   "FrmBloques.frx":0344
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   120
      Width           =   2055
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Arrastrar desde el picture a la ubicacion y tocar la barra espaciado para repetir"
      Height          =   615
      Left            =   2160
      TabIndex        =   3
      Top             =   3960
      Width           =   2655
   End
End
Attribute VB_Name = "FrmBloques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim grafico As Long

Private Sub Combo1_Click()
    
        On Error GoTo Combo1_Click_Err

100     List1.Clear
102     Call CargarTipo(Combo1.ListIndex + 1)
    
        Exit Sub

Combo1_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmBloques.Combo1_Click", Erl)

106     Resume Next
    
End Sub

Private Sub Command1_Click()

        On Error Resume Next

        Dim tXX As Integer, tYY As Integer, i As Integer, j As Integer, desptile As Integer

100     tXX = UltimoClickX
102     tYY = UltimoClickY
104     desptile = 0

106     For i = 1 To CInt(Val(TILESX(TIPOOK(List1.ListIndex + 1))))
108         For j = 1 To CInt(Val(TILESY(TIPOOK(List1.ListIndex + 1))))
        
110             aux = Val(Grh(List1.ListIndex + 1)) + desptile

112             If tYY > 100 Then Exit Sub
114             If tXX > 100 Then Exit Sub
116             MapData(tXX, tYY).Graphic(CInt(Val(LAYER(TIPOOK(List1.ListIndex + 1))))).grhindex = aux
118             InitGrh MapData(tXX, tYY).Graphic(CInt(Val(LAYER(TIPOOK(List1.ListIndex + 1))))), aux
120             tXX = tXX + 1
122             desptile = desptile + 1
124         Next j

126         tXX = UltimoClickX
128         tYY = tYY + 1
130     Next i

132     tYY = y
134     MapInfo.Changed = 1

End Sub

Private Sub Form_Load()
    
        On Error GoTo Form_Load_Err
    
100     Call CargarBloq
    
        Exit Sub

Form_Load_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmBloques.Form_Load", Erl)

104     Resume Next
    
End Sub

Private Sub List1_Click()
    
        On Error GoTo List1_Click_Err
    
100     HotKeysAllow = False
102     DesdeBloq = False
104     picture1.BackColor = vbBlack
106     picture1.Refresh

        '    grafico = Grh(List1.ListIndex + 1)
108     If Grh(List1.ListIndex) < 0 Then
110         grafico = Clipboard.GetText()
        Else
112         grafico = Grh(List1.ListIndex + 1)
114         Clipboard.Clear

        End If

        'For x = 1 To TILESX(TIPOOK(List1.ListIndex))
116     D3DDevice.Clear 0, ByVal 0, D3DCLEAR_TARGET, 0, 0, 0

        'Call Grh_Render_To_Hdc(FrmBloques.Picture1.hdc, grafico, 0, 0, False)
        Dim SR  As RECT, DR As RECT

        Dim aux As Long

        Dim Tem As Long

118     Debug.Print grafico

120     If grafico = 0 Then Exit Sub

122     RenderX = Val(TILESX(TIPOOK(List1.ListIndex + 1)))
124     RenderY = Val(TILESY(TIPOOK(List1.ListIndex + 1)))

        Dim X    As Integer, y As Integer, j As Integer, i As Integer

        Dim Cont As Integer
        
126     For i = 1 To CInt(Val(TILESY(TIPOOK(List1.ListIndex + 1))))
128         For j = 1 To CInt(Val(TILESX(TIPOOK(List1.ListIndex + 1))))
               
130             Call Grh_Render_To_HdcPNG(FrmBloques.picture1, (grafico), j * 32 - 32, i * 32 - 32, False)

132             If Cont < CInt(Val(TILESY(TIPOOK(List1.ListIndex + 1)))) * CInt(Val(TILESX(TIPOOK(List1.ListIndex + 1)))) Then Cont = Cont + 1
134             grafico = grafico + 1
            Next
        Next

        'Next x
    
        Exit Sub

List1_Click_Err:
136     Call RegistrarError(Err.Number, Err.Description, "FrmBloques.List1_Click", Erl)

138     Resume Next
    
End Sub

Private Sub Picture1_MouseUp(Button As Integer, _
                             Shift As Integer, _
                             X As Single, _
                             y As Single)
    
        On Error GoTo Picture1_MouseUp_Err

100     If List1.ListIndex = -1 Then
102         DesdeBloq = True
104         RenderGrh = Clipboard.GetText()
106         RenderX = 1
108         RenderY = 1
110         RenderLayer = 2
        Else
112         DesdeBloq = True
114         RenderGrh = Grh(List1.ListIndex + 1)
116         RenderX = Val(TILESX(TIPOOK(List1.ListIndex + 1)))
118         RenderY = Val(TILESY(TIPOOK(List1.ListIndex + 1)))
120         RenderLayer = Val(LAYER(TIPOOK(List1.ListIndex + 1)))

        End If
    
        Exit Sub

Picture1_MouseUp_Err:
122     Call RegistrarError(Err.Number, Err.Description, "FrmBloques.Picture1_MouseUp", Erl)

124     Resume Next
    
End Sub

