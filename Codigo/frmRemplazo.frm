VERSION 5.00
Begin VB.Form frmRemplazo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Remplazo de graficos"
   ClientHeight    =   3690
   ClientLeft      =   9345
   ClientTop       =   6180
   ClientWidth     =   8895
   BeginProperty Font 
      Name            =   "Tahoma"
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
   ScaleHeight     =   246
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   593
   Begin VB.Frame FraTriggerS 
      Caption         =   "Trigger's"
      Height          =   1095
      Left            =   120
      TabIndex        =   30
      Top             =   2520
      Width           =   4455
      Begin VB.TextBox txtTrigger 
         Height          =   285
         Left            =   1200
         TabIndex        =   37
         Text            =   "0"
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtGrh 
         Height          =   285
         Left            =   2520
         TabIndex        =   35
         Text            =   "0"
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox txtCapa 
         Height          =   285
         Left            =   960
         TabIndex        =   33
         Text            =   "1"
         Top             =   240
         Width           =   495
      End
      Begin WorldEditor.lvButtons_H Reemplazar 
         Height          =   375
         Index           =   4
         Left            =   3000
         TabIndex        =   31
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         Caption         =   "Remplazar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin VB.Label lblTriggerS 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Trigger's ="
         Height          =   195
         Left            =   240
         TabIndex        =   36
         Top             =   600
         Width           =   780
      End
      Begin VB.Label lblYGRH 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Y GRH ="
         Height          =   195
         Left            =   1680
         TabIndex        =   34
         Top             =   240
         Width           =   615
      End
      Begin VB.Label lblSiCapa 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Si capa ="
         Height          =   195
         Left            =   240
         TabIndex        =   32
         Top             =   240
         Width           =   675
      End
   End
   Begin VB.Timer IterateMaps 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   7560
      Top             =   2040
   End
   Begin VB.CheckBox AllMaps 
      Caption         =   "Cambiar en todos los mapas"
      Height          =   375
      Left            =   6120
      TabIndex        =   29
      Top             =   3120
      Width           =   2415
   End
   Begin VB.Frame Frame1 
      Caption         =   "Triggers"
      Height          =   855
      Left            =   4680
      TabIndex        =   22
      Top             =   1080
      Width           =   4095
      Begin VB.TextBox TriggerReplaceFrom 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   960
         TabIndex        =   24
         Text            =   "1"
         Top             =   330
         Width           =   495
      End
      Begin VB.TextBox TriggerReplaceTo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1800
         TabIndex        =   23
         Text            =   "1"
         Top             =   330
         Width           =   495
      End
      Begin WorldEditor.lvButtons_H Reemplazar 
         Height          =   375
         Index           =   3
         Left            =   2640
         TabIndex        =   25
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         Caption         =   "Remplazar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin VB.Label lblGrafico 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Trigger Nº"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   27
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lblX 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "X"
         Height          =   195
         Index           =   3
         Left            =   1560
         TabIndex        =   26
         Top             =   360
         Width           =   90
      End
   End
   Begin VB.Frame FraNpc 
      Caption         =   "Npc"
      Height          =   855
      Left            =   120
      TabIndex        =   16
      Top             =   1560
      Width           =   4455
      Begin VB.TextBox NpcReplaceTo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1800
         TabIndex        =   18
         Text            =   "1"
         Top             =   330
         Width           =   735
      End
      Begin VB.TextBox NpcReplaceFrom 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   720
         TabIndex        =   17
         Text            =   "1"
         Top             =   330
         Width           =   735
      End
      Begin WorldEditor.lvButtons_H Reemplazar 
         Height          =   375
         Index           =   2
         Left            =   3000
         TabIndex        =   19
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         Caption         =   "Remplazar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin VB.Label lblX 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "X"
         Height          =   195
         Index           =   2
         Left            =   1560
         TabIndex        =   21
         Top             =   360
         Width           =   90
      End
      Begin VB.Label lblGrafico 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Npc Nº"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   20
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.Frame FraObjetos 
      Caption         =   "Objetos"
      Height          =   855
      Index           =   1
      Left            =   4680
      TabIndex        =   10
      Top             =   120
      Width           =   4095
      Begin VB.TextBox ObjReplaceFrom 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   720
         TabIndex        =   12
         Text            =   "1"
         Top             =   330
         Width           =   735
      End
      Begin VB.TextBox ObjReplaceTo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1800
         TabIndex        =   11
         Text            =   "1"
         Top             =   330
         Width           =   735
      End
      Begin WorldEditor.lvButtons_H Reemplazar 
         Height          =   375
         Index           =   1
         Left            =   2640
         TabIndex        =   13
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         Caption         =   "Remplazar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin VB.Label lblGrafico 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Objeto"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   15
         Top             =   360
         Width           =   495
      End
      Begin VB.Label lblX 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "X"
         Height          =   195
         Index           =   1
         Left            =   1560
         TabIndex        =   14
         Top             =   360
         Width           =   90
      End
   End
   Begin VB.Frame FraObjetos 
      Caption         =   "Grafico"
      Height          =   1335
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4455
      Begin VB.CheckBox SameGrh 
         Caption         =   "Mismo gráfico"
         Height          =   255
         Left            =   2520
         TabIndex        =   28
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox GrhReplaceTo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2040
         TabIndex        =   4
         Text            =   "1"
         Top             =   810
         Width           =   855
      End
      Begin VB.TextBox GrhReplaceFrom 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   720
         TabIndex        =   3
         Text            =   "1"
         Top             =   810
         Width           =   855
      End
      Begin VB.TextBox HastaCapa 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1680
         TabIndex        =   2
         Text            =   "1"
         Top             =   330
         Width           =   495
      End
      Begin VB.TextBox DesdeCapa 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   840
         TabIndex        =   1
         Text            =   "1"
         Top             =   330
         Width           =   495
      End
      Begin WorldEditor.lvButtons_H Reemplazar 
         Height          =   375
         Index           =   0
         Left            =   3000
         TabIndex        =   5
         Top             =   840
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         Caption         =   "Remplazar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin VB.Label lblX 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "X"
         Height          =   195
         Index           =   0
         Left            =   1800
         TabIndex        =   9
         Top             =   840
         Width           =   90
      End
      Begin VB.Label lblGrafico 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grafico"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   840
         Width           =   510
      End
      Begin VB.Label lblA 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A"
         Height          =   195
         Index           =   0
         Left            =   1440
         TabIndex        =   7
         Top             =   360
         Width           =   105
      End
      Begin VB.Label lblDeCapa 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "De capa"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   585
      End
   End
End
Attribute VB_Name = "frmRemplazo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Replacing As Integer

Private Sub DesdeCapa_Change()
100     DesdeCapa.Text = Val(DesdeCapa.Text)

End Sub

Private Sub txtGrh_Change()
100     txtGrh.Text = Val(txtGrh.Text)

End Sub

Private Sub GrhReplaceFrom_Change()
100     GrhReplaceFrom.Text = Val(GrhReplaceFrom.Text)
    
102     If SameGrh.Value = vbChecked Then
104         GrhReplaceTo.Text = GrhReplaceFrom.Text

        End If

End Sub

Private Sub GrhReplaceTo_Change()
100     GrhReplaceTo.Text = Val(GrhReplaceTo.Text)

End Sub

Private Sub HastaCapa_Change()
100     HastaCapa.Text = Val(HastaCapa.Text)

End Sub

Private Sub IterateMaps_Timer()
    Call ReplaceOnMap(Replacing)

    Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

    If Not FrmMain.MapPest(5).Visible Then
        IterateMaps.Enabled = False
        Exit Sub

    End If

    Call FrmMain.NextMap

End Sub

Private Sub NpcReplaceFrom_Change()
100     NpcReplaceFrom.Text = Val(NpcReplaceFrom.Text)

End Sub

Private Sub NpcReplaceTo_Change()
100     NpcReplaceTo.Text = Val(NpcReplaceTo.Text)

End Sub

Private Sub ObjReplaceFrom_Change()
100     ObjReplaceFrom.Text = Val(ObjReplaceFrom.Text)

End Sub

Private Sub ObjReplaceTo_Change()
100     ObjReplaceTo.Text = Val(ObjReplaceTo.Text)

End Sub

Private Sub Reemplazar_Click(Index As Integer)

100     If AllMaps.Value = vbChecked Then
102         If MsgBox("¿Está seguro que desea remplazar en todos los mapas?", vbYesNo, "Reemplazar") = vbYes Then

                Dim FileName As String

104             FileName = PATH_Save & NameMap_Save & "1.csm"
        
106             If FileExist(FileName, vbArchive) = False Then
108                 Unload Me
110                 MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
                    Exit Sub

                End If
            
112             Call AbrirMapa(FileName)

114             Replacing = Index

116             IterateMaps.Enabled = True

            End If

        Else
118         Call ReplaceOnMap(Index)

        End If

End Sub

Private Sub SameGrh_Click()

100     If SameGrh.Value = vbChecked Then
102         GrhReplaceTo.Text = GrhReplaceFrom.Text
104         GrhReplaceTo.Enabled = False
        Else
106         GrhReplaceTo.Enabled = True

        End If

End Sub

Private Sub TriggerReplaceFrom_Change()
100     TriggerReplaceFrom.Text = Val(TriggerReplaceFrom.Text)

End Sub

Private Sub TriggerReplaceTo_Change()
100     TriggerReplaceTo.Text = Val(TriggerReplaceTo.Text)

End Sub

Private Sub ReplaceOnMap(ByVal Index As Integer)

        Dim ValueFrom As Long, ValueTo As Long

        Dim X         As Integer, y As Integer

100     Select Case Index

            Case 0
102             ValueFrom = Val(GrhReplaceFrom.Text)
104             ValueTo = Val(GrhReplaceTo.Text)
            
                Dim LayerFrom As Integer, LayerTo As Integer

106             LayerFrom = Val(DesdeCapa.Text)
108             LayerTo = Val(HastaCapa.Text)

110             For y = YMinMapSize To YMaxMapSize
112                 For X = XMinMapSize To XMaxMapSize

114                     With MapData(X, y)

116                         If .Graphic(LayerFrom).grhindex = ValueFrom Then
118                             .Graphic(LayerFrom).grhindex = 0
120                             Call InitGrh(.Graphic(LayerTo), ValueTo)

122                             If ValueTo = 0 Then
124                                 .Blocked = 16

                                End If

                            End If

                        End With

126                 Next X
128             Next y
            
130         Case 1
132             ValueFrom = Val(ObjReplaceFrom.Text)
134             ValueTo = Val(ObjReplaceTo.Text)

136             For y = YMinMapSize To YMaxMapSize
138                 For X = XMinMapSize To XMaxMapSize

140                     With MapData(X, y)

142                         If .OBJInfo.objindex = ValueFrom Then
144                             If ValueTo <> 0 Then
146                                 Call InitGrh(.ObjGrh, ObjData(ValueTo).grhindex)
                                Else
148                                 .ObjGrh.grhindex = 0
150                                 .Blocked = 16

                                End If

152                             .OBJInfo.objindex = ValueTo

                            End If

                        End With

154                 Next X
156             Next y
            
158         Case 2
160             ValueFrom = Val(NpcReplaceFrom.Text)
162             ValueTo = Val(NpcReplaceTo.Text)

164             For y = YMinMapSize To YMaxMapSize
166                 For X = XMinMapSize To XMaxMapSize

168                     With MapData(X, y)

170                         If .NPCIndex = ValueFrom Then
172                             If ValueTo <> 0 Then
174                                 Call MakeChar(NextOpenChar(), NpcData(ValueTo).Body, NpcData(ValueTo).Head, NpcData(ValueTo).Heading, X, y)
                                Else
176                                 Call EraseChar(.CharIndex)

                                End If

178                             .NPCIndex = ValueTo

                            End If

                        End With

180                 Next X
182             Next y
            
184         Case 3
186             ValueFrom = Val(TriggerReplaceFrom.Text)
188             ValueTo = Val(TriggerReplaceTo.Text)

190             For y = YMinMapSize To YMaxMapSize
192                 For X = XMinMapSize To XMaxMapSize

194                     With MapData(X, y)

196                         If .Trigger = ValueFrom Then
198                             .Trigger = ValueTo

                            End If

                        End With

200                 Next X
202             Next y
            
204         Case 4
        
206             LayerFrom = Val(txtCapa.Text)
208             ValueFrom = Val(txtGrh.Text)
210             ValueTo = Val(txtTrigger.Text)
            
212             For y = YMinMapSize To YMaxMapSize
214                 For X = XMinMapSize To XMaxMapSize

216                     With MapData(X, y)

218                         If .Graphic(LayerFrom).grhindex = ValueFrom Then
220                             .Trigger = ValueTo

                            End If

                        End With

222                 Next X
224             Next y

        End Select

226     MapInfo.Changed = 1

End Sub

