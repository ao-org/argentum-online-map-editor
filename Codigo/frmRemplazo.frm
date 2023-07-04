VERSION 5.00
Begin VB.Form frmRemplazo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Remplazo de graficos"
   ClientHeight    =   4980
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
   ScaleHeight     =   332
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   593
   Begin VB.PictureBox Picture1 
      Height          =   1860
      Left            =   6720
      Picture         =   "frmRemplazo.frx":0000
      ScaleHeight     =   1800
      ScaleWidth      =   1920
      TabIndex        =   47
      TabStop         =   0   'False
      Top             =   2880
      Width           =   1980
   End
   Begin VB.Frame FraBloqueos 
      Caption         =   "Bloqueos"
      Height          =   1095
      Left            =   120
      TabIndex        =   39
      Top             =   3720
      Width           =   4455
      Begin VB.TextBox txt 
         Alignment       =   2  'Center
         Height          =   285
         Index           =   1
         Left            =   1440
         TabIndex        =   44
         Text            =   "1"
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox txt 
         Alignment       =   2  'Center
         Height          =   285
         Index           =   0
         Left            =   2760
         TabIndex        =   43
         Text            =   "1"
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txtNumBloq 
         Height          =   285
         Left            =   1320
         TabIndex        =   42
         Text            =   "0"
         Top             =   720
         Width           =   495
      End
      Begin WorldEditor.lvButtons_H Reemplazar 
         Height          =   375
         Index           =   5
         Left            =   3000
         TabIndex        =   40
         Top             =   600
         Width           =   1335
         _extentx        =   2355
         _extenty        =   661
         caption         =   "Remplazar"
         capalign        =   2
         backstyle       =   2
         cgradient       =   0
         font            =   "frmRemplazo.frx":C044
         mode            =   0
         value           =   0   'False
         cback           =   -2147483633
      End
      Begin VB.Label lblDeCapa 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "De capa"
         Height          =   195
         Index           =   1
         Left            =   720
         TabIndex        =   46
         Top             =   270
         Width           =   585
      End
      Begin VB.Label lblGrafico 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grafico"
         Height          =   270
         Index           =   4
         Left            =   2040
         TabIndex        =   45
         Top             =   270
         Width           =   510
      End
      Begin VB.Label lblBloq 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bloqueo = N°"
         Height          =   195
         Left            =   240
         TabIndex        =   41
         Top             =   750
         Width           =   960
      End
   End
   Begin VB.CheckBox ReportOnly 
      Caption         =   "Solo Informame"
      Height          =   255
      Left            =   4800
      TabIndex        =   38
      Top             =   2760
      Value           =   1  'Checked
      Width           =   1935
   End
   Begin VB.Frame FraTriggerS 
      Caption         =   "Trigger's"
      Height          =   1095
      Left            =   120
      TabIndex        =   30
      Top             =   2520
      Width           =   4455
      Begin VB.TextBox txtTrigger 
         Height          =   285
         Left            =   960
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
         _extentx        =   2355
         _extenty        =   661
         caption         =   "Remplazar"
         capalign        =   2
         backstyle       =   2
         cgradient       =   0
         font            =   "frmRemplazo.frx":C06C
         mode            =   0
         value           =   0   'False
         cback           =   -2147483633
      End
      Begin VB.Label lblTriggerS 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Trigger's ="
         Height          =   195
         Left            =   120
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
      Left            =   8280
      Top             =   2040
   End
   Begin VB.CheckBox AllMaps 
      Caption         =   "Buscar en todos los mapas"
      Height          =   375
      Left            =   4800
      TabIndex        =   29
      Top             =   2160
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
         _extentx        =   2355
         _extenty        =   661
         caption         =   "Remplazar"
         capalign        =   2
         backstyle       =   2
         cgradient       =   0
         font            =   "frmRemplazo.frx":C094
         mode            =   0
         value           =   0   'False
         cback           =   -2147483633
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
         _extentx        =   2355
         _extenty        =   661
         caption         =   "Remplazar"
         capalign        =   2
         backstyle       =   2
         cgradient       =   0
         font            =   "frmRemplazo.frx":C0BC
         mode            =   0
         value           =   0   'False
         cback           =   -2147483633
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
         _extentx        =   2355
         _extenty        =   661
         caption         =   "Remplazar"
         capalign        =   2
         backstyle       =   2
         cgradient       =   0
         font            =   "frmRemplazo.frx":C0E4
         mode            =   0
         value           =   0   'False
         cback           =   -2147483633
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
      Begin VB.TextBox UpLayer 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1680
         TabIndex        =   2
         Text            =   "1"
         Top             =   330
         Width           =   495
      End
      Begin VB.TextBox FromLayer 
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
         _extentx        =   2355
         _extenty        =   661
         caption         =   "Remplazar"
         capalign        =   2
         backstyle       =   2
         cgradient       =   0
         font            =   "frmRemplazo.frx":C10C
         mode            =   0
         value           =   0   'False
         cback           =   -2147483633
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

Private Sub Form_Load()

        ' Otros códigos de inicialización del formulario
        Dim i As Integer ' Declarar la variable i

        ' Verificar el valor inicial de ReportOnly
100     If ReportOnly.Value = 1 Then
102         Reemplazar(0).Caption = "Informar"

104         For i = 1 To 5
106             Reemplazar(i).Caption = "Informar"
108         Next i

        Else
110         Reemplazar(0).Caption = "Remplazar"

112         For i = 1 To 5
114             Reemplazar(i).Caption = "Remplazar"
116         Next i

        End If

End Sub

Private Sub ReportOnly_Click()

        ' Verificar el nuevo valor de ReportOnly.Value
        Dim i As Integer ' Declarar la variable i

100     If ReportOnly.Value = 1 Then
102         Reemplazar(0).Caption = "Informar"

104         For i = 1 To 5
106             Reemplazar(i).Caption = "Informar"
108         Next i

        Else
110         Reemplazar(0).Caption = "Remplazar"

112         For i = 1 To 5
114             Reemplazar(i).Caption = "Remplazar"
116         Next i

        End If

End Sub

Private Sub FromLayer_Change()
100     FromLayer.Text = Val(FromLayer.Text)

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

Private Sub UpLayer_Change()
100     UpLayer.Text = Val(UpLayer.Text)

End Sub

Private Sub IterateMaps_Timer()
    Call ReplaceOnMap(Replacing)

    If ReportOnly.Value = 0 Then
        If MapInfo.Changed = 1 Then
            Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

        End If

    End If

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

        Dim changeabletext As String

100     If AllMaps.Value = vbChecked Then
102         If ReportOnly.Value = 0 Then
104             changeabletext = " remplazar "
            Else
106             changeabletext = " buscar "

            End If

108         If MsgBox("¿Está seguro que desea" & changeabletext & "en todos los mapas?", vbYesNo, "Reemplazar o Busqueda") = vbYes Then

                Dim FileName As String

110             FileName = PATH_Save & NameMap_Save & "1.csm"

112             If FileExist(FileName, vbArchive) = False Then
114                 Unload Me
116                 MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
                    Exit Sub

                End If

118             Call AbrirMapa(FileName)
120             Replacing = Index
122             IterateMaps.Enabled = True

            End If

        Else
124         Call ReplaceOnMap(Index)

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

        Dim ValueFrom       As Long, ValueTo As Long

        Dim informeFileNum  As Integer

        Dim informeFilePath As String

        Dim BordeX          As Integer, BordeY As Integer

100     BordeX = 11
102     BordeY = 8

        Dim X As Integer, y As Integer

        ' Obtener la ruta del archivo de informe
104     informeFilePath = App.Path & "\..\AO20WEReyarB\Informes.txt"
        ' Abrir el archivo de informe para escritura
106     informeFileNum = FreeFile
108     Open informeFilePath For Append As informeFileNum

110     Select Case Index

            Case 0
112             ValueFrom = Val(GrhReplaceFrom.Text)
114             ValueTo = Val(GrhReplaceTo.Text)

                Dim LayerFrom As Integer, LayerTo As Integer

116             LayerFrom = Val(FromLayer.Text)
118             LayerTo = Val(UpLayer.Text)

120             For y = YMinMapSize To YMaxMapSize
122                 For X = XMinMapSize To XMaxMapSize

124                     With MapData(X, y)

126                         If .Graphic(LayerFrom).grhindex = ValueFrom Then
128                             If ReportOnly.Value = 0 Then
130                                 .Graphic(LayerFrom).grhindex = 0
132                                 Call InitGrh(.Graphic(LayerTo), ValueTo)

134                                 If ValueTo = 0 Then
136                                     .Blocked = 16
138                                     MapInfo.Changed = 1

                                    End If

140                                 Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", cambio de capa al grafico = " & ValueFrom
                                Else
                                    ' Escribir información en el archivo de informe
142                                 Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Grafico buscado = " & ValueFrom

                                    ' crear un archivo de texto llamado informe si no existe
144                                 If Dir(informeFilePath) = "" Then
146                                     FileCopy App.Path & "\..\AO20WEReyarB\Informes.txt", informeFilePath

                                    End If

                                End If

                            End If

                        End With

148                 Next X
150             Next y

                ' Cerrar el archivo de informe
152             Close informeFileNum

154         Case 1
156             ValueFrom = Val(ObjReplaceFrom.Text)
158             ValueTo = Val(ObjReplaceTo.Text)

160             For y = YMinMapSize To YMaxMapSize
162                 For X = XMinMapSize To XMaxMapSize

164                     With MapData(X, y)

166                         If .OBJInfo.objindex = ValueFrom Then
168                             If ReportOnly.Value = 0 Then
170                                 If ValueTo <> 0 Then
172                                     .Graphic(3).grhindex = 0
174                                     Call InitGrh(.ObjGrh, ObjData(ValueTo).grhindex)
176                                     Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y= " & y & ", Se remplaza el Objeto = " & ValueFrom & " por el "; ValueTo
                                    Else
178                                     .Graphic(3).grhindex = 0
180                                     .ObjGrh.grhindex = 0
182                                     .Blocked = 0
184                                     Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y= " & y & ", Se quito el Objeto = " & ValueFrom

                                    End If

186                                 .OBJInfo.objindex = ValueTo
188                                 MapInfo.Changed = 1
                                Else
                                    ' Escribir información en el archivo de informe
190                                 Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Objeto buscado = " & ValueFrom

                                    ' crear un archivo de texto llamado informe si no existe
192                                 If Dir(informeFilePath) = "" Then
194                                     FileCopy App.Path & "\..\AO20WEReyarB\Informes.txt", informeFilePath

                                    End If

                                End If

                            End If

                        End With

196                 Next X
198             Next y

                ' Cerrar el archivo de informe
200             Close informeFileNum

202         Case 2
204             ValueFrom = Val(NpcReplaceFrom.Text)
206             ValueTo = Val(NpcReplaceTo.Text)

208             For y = YMinMapSize To YMaxMapSize
210                 For X = XMinMapSize To XMaxMapSize

212                     With MapData(X, y)

214                         If .NPCIndex = ValueFrom Then
216                             If ReportOnly.Value = 0 Then
218                                 If ValueTo <> 0 Then
220                                     Call MakeChar(NextOpenChar(), NpcData(ValueTo).Body, NpcData(ValueTo).Head, NpcData(ValueTo).Heading, X, y)
                                    Else
222                                     Call EraseChar(.CharIndex)

                                    End If

224                                 .NPCIndex = ValueTo
226                                 MapInfo.Changed = 1
228                                 Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", NPC " & ValueFrom & " remplazado por " & ValueTo
                                Else
                                    ' Escribir información en el archivo de informe
230                                 Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", NPC buscado = " & ValueFrom

                                    ' crear un archivo de texto llamado informe si no existe
232                                 If Dir(informeFilePath) = "" Then
234                                     FileCopy App.Path & "\..\AO20WEReyarB\Informes.txt", informeFilePath

                                    End If

                                End If

                            End If

                        End With

236                 Next X
238             Next y

                ' Cerrar el archivo de informe
240             Close informeFileNum

242         Case 3
244             ValueFrom = Val(TriggerReplaceFrom.Text)
246             ValueTo = Val(TriggerReplaceTo.Text)

248             For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
250                 For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

252                     With MapData(X, y)

254                         If .Trigger = ValueFrom Then
256                             If ReportOnly.Value = 0 Then
258                                 .Trigger = ValueTo
260                                 MapInfo.Changed = 1
262                                 Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Trigger's del grafico " & ValueFrom & " se cambi a  " & ValueTo
                                Else
                                    ' Escribir información en el archivo de informe
264                                 Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Trigger's del grafico " & ValueFrom & " es " & .Trigger

                                    ' crear un archivo de texto llamado informe si no existe
266                                 If Dir(informeFilePath) = "" Then
268                                     FileCopy App.Path & "\..\AO20WEReyarB\Informes.txt", informeFilePath

                                    End If

                                End If

                            End If

                        End With

270                 Next X
272             Next y

                ' Cerrar el archivo de informe
274             Close informeFileNum

276         Case 4
278             LayerFrom = Val(txtCapa.Text)
280             ValueFrom = Val(txtGrh.Text)
282             ValueTo = Val(txtTrigger.Text)

284             For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
286                 For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

288                     With MapData(X, y)

290                         If .Graphic(LayerFrom).grhindex = ValueFrom Then
292                             If ReportOnly.Value = 0 Then
294                                 .Trigger = ValueTo
296                                 MapInfo.Changed = 1
298                                 Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Trigger's del grafico " & ValueFrom & " se cambio a  " & ValueTo
                                Else
                                    ' Escribir información en el archivo de informe
300                                 Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Trigger's del grafico " & ValueFrom & " es " & .Trigger

                                    ' crear un archivo de texto llamado informe si no existe
302                                 If Dir(informeFilePath) = "" Then
304                                     FileCopy App.Path & "\..\AO20WEReyarB\Informes.txt", informeFilePath

                                    End If

                                End If

                            End If

                        End With

306                 Next X
308             Next y

                ' Cerrar el archivo de informe
310             Close informeFileNum

312         Case 5
314             LayerFrom = Val(txt(1).Text)
316             ValueFrom = Val(txt(0).Text)
318             ValueTo = Val(txtTrigger.Text)

320             For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
322                 For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

324                     With MapData(X, y)

326                         If .Graphic(LayerFrom).grhindex = ValueFrom Then
328                             If ReportOnly.Value = 0 Then
330                                 .Blocked = txtNumBloq
332                                 MapInfo.Changed = 1
334                                 Print #informeFileNum, FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Bloqueo del grafico " & ValueFrom & " Se cambia a  " & txtNumBloq
                                Else
                                    ' Escribir información en el archivo de informe
336                                 Print #informeFileNum, FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Bloqueo encontrado en el grafico " & ValueFrom & " es " & .Blocked

                                    ' crear un archivo de texto llamado informe si no existe
338                                 If Dir(informeFilePath) = "" Then
340                                     FileCopy App.Path & "\..\AO20WEReyarB\Informes.txt", informeFilePath

                                    End If

                                End If

                            End If

                        End With

342                 Next X
344             Next y

                ' Cerrar el archivo de informe
346             Close informeFileNum

        End Select

End Sub
