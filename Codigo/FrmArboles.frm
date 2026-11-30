VERSION 5.00
Begin VB.Form FrmArboles 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Insertar Arboles"
   ClientHeight    =   2640
   ClientLeft      =   15765
   ClientTop       =   1755
   ClientWidth     =   2055
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2640
   ScaleWidth      =   2055
   Begin VB.CheckBox Check1 
      Caption         =   "Bloquear"
      Height          =   255
      Left            =   480
      TabIndex        =   11
      Top             =   1200
      Value           =   1  'Checked
      Width           =   1095
   End
   Begin VB.TextBox Text5 
      Height          =   285
      Left            =   1080
      TabIndex        =   10
      Text            =   "0"
      Top             =   840
      Width           =   735
   End
   Begin VB.TextBox Text4 
      Height          =   285
      Left            =   1080
      TabIndex        =   8
      Text            =   "49"
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Left            =   1080
      TabIndex        =   7
      Text            =   "149"
      Top             =   360
      Width           =   735
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   1080
      TabIndex        =   6
      Text            =   "147"
      Top             =   120
      Width           =   735
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   1080
      TabIndex        =   1
      Text            =   "30"
      Top             =   1560
      Width           =   615
   End
   Begin VB.CommandButton Insertar 
      Caption         =   "Insertar arboles"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   2040
      Width           =   1695
   End
   Begin VB.Label Label5 
      Caption         =   "Index n°4:"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label4 
      Caption         =   "Index n°3:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "Index n°2:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   360
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Index n°1:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Cantidad:"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   1560
      Width           =   975
   End
End
Attribute VB_Name = "FrmArboles"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()

        On Error GoTo Form_Load_Err

        Dim lR As Long

100     lR = SetTopMostWindow(FrmArboles.hWnd, True)
        Exit Sub
Form_Load_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmArboles.Form_Load", Erl)

104     Resume Next

End Sub

Private Function RandomTreeY() As Byte

100     Do
102         RandomTreeY = RandomNumber(12, 89)
104     Loop While RandomTreeY >= 21 And RandomTreeY <= 26

End Function

Private Sub Insertar_Click()

        On Error GoTo Insertar_Click_Err

        Dim cantidad As Long

        Dim bloquear As Byte

        Dim objeto   As Long

        Dim X        As Byte

        Dim y        As Byte

        Dim i        As Long

        Dim BuscarX  As Byte

        Dim BuscarY  As Byte

        Dim poner    As Boolean

100     cantidad = Text1.Text

102     If cantidad <= 0 Then Exit Sub
104     bloquear = check1

        Dim minx As Byte

        Dim maxx As Byte

        Dim miny As Byte

        Dim maxy As Byte

106     maxy = 8
108     miny = 8
110     minx = 8
112     maxx = 8

114     If Text2 > 0 Then
116         objeto = Text2

118         For i = 1 To cantidad
120             X = RandomNumber(14, 86)
122             y = RandomTreeY()

124             If MapData(X, y).Graphic(1).grhindex < 1505 Or MapData(X, y).Graphic(1).grhindex > 1520 Then
126                 poner = True

128                 For BuscarX = X - minx To X + maxx
130                     For BuscarY = y - miny To y + maxy

132                         If MapData(BuscarX, BuscarY).OBJInfo.objindex <> 0 Then
134                             If ObjData(MapData(BuscarX, BuscarY).OBJInfo.objindex).ObjType = 4 Then
136                                 poner = False

                                End If

                            End If

138                     Next BuscarY
140                 Next BuscarX

142                 If poner Then
144                     MapData(X, y).Blocked = bloquear * &HF
146                     InitGrh MapData(X, y).ObjGrh, ObjData(objeto).grhindex
148                     MapData(X, y).OBJInfo.objindex = Text2
150                     MapData(X, y).OBJInfo.Amount = 1

                    End If

152                 If MapData(X, y).Graphic(MAP_LAYER_OBJECTS).grhindex <> MapData(X, y).objGrh.grhindex Then MapData(X, y).Graphic(MAP_LAYER_OBJECTS) = MapData(X, y).objGrh
                Else
154                 i = i - 1

                End If

156         Next i

        End If

158     i = 0

160     If Text3 > 0 Then
162         objeto = Text3

164         For i = 1 To cantidad
166             X = RandomNumber(14, 86)
168             y = RandomTreeY()

170             If MapData(X, y).Graphic(1).grhindex < 1505 Or MapData(X, y).Graphic(1).grhindex > 1520 Then
172                 poner = True

174                 For BuscarX = X - minx To X + maxx
176                     For BuscarY = y - miny To y + maxy

178                         If MapData(BuscarX, BuscarY).OBJInfo.objindex <> 0 Then
180                             If ObjData(MapData(BuscarX, BuscarY).OBJInfo.objindex).ObjType = 4 Then
182                                 poner = False

                                End If

                            End If

184                     Next BuscarY
186                 Next BuscarX

188                 If poner Then
190                     MapData(X, y).Blocked = bloquear * &HF
192                     InitGrh MapData(X, y).ObjGrh, ObjData(objeto).grhindex
194                     MapData(X, y).OBJInfo.objindex = Text3
196                     MapData(X, y).OBJInfo.Amount = 1

                    End If

198                 If MapData(X, y).Graphic(MAP_LAYER_OBJECTS).grhindex <> MapData(X, y).objGrh.grhindex Then MapData(X, y).Graphic(MAP_LAYER_OBJECTS) = MapData(X, y).objGrh
                Else
200                 i = i - 1

                End If

202         Next i

        End If

204     i = 0

206     If Text4 > 0 Then
208         objeto = Text4

210         For i = 1 To cantidad
212             X = RandomNumber(14, 86)
214             y = RandomTreeY()

216             If MapData(X, y).Graphic(1).grhindex < 1505 Or MapData(X, y).Graphic(1).grhindex > 1520 Then
218                 poner = True

220                 For BuscarX = X - minx To X + maxx
222                     For BuscarY = y - miny To y + maxy

224                         If MapData(BuscarX, BuscarY).OBJInfo.objindex <> 0 Then
226                             If ObjData(MapData(BuscarX, BuscarY).OBJInfo.objindex).ObjType = 4 Then
228                                 poner = False

                                End If

                            End If

230                     Next BuscarY
232                 Next BuscarX

234                 If poner Then
236                     MapData(X, y).Blocked = bloquear * &HF
238                     InitGrh MapData(X, y).ObjGrh, ObjData(objeto).grhindex
240                     MapData(X, y).OBJInfo.objindex = Text4
242                     MapData(X, y).OBJInfo.Amount = 1

                    End If

244                 If MapData(X, y).Graphic(MAP_LAYER_OBJECTS).grhindex <> MapData(X, y).objGrh.grhindex Then MapData(X, y).Graphic(MAP_LAYER_OBJECTS) = MapData(X, y).objGrh
                Else
246                 i = i - 1

                End If

248         Next i

        End If

250     If Text5 > 0 Then
252         objeto = Text5

254         For i = 1 To cantidad
256             X = RandomNumber(14, 86)
258             y = RandomTreeY()

260             If MapData(X, y).Graphic(1).grhindex < 1505 Or MapData(X, y).Graphic(1).grhindex > 1520 Then
262                 poner = True

264                 For BuscarX = X - minx To X + maxx
266                     For BuscarY = y - miny To y + maxy

268                         If MapData(BuscarX, BuscarY).OBJInfo.objindex <> 0 Then
270                             If ObjData(MapData(BuscarX, BuscarY).OBJInfo.objindex).ObjType = 4 Then
272                                 poner = False

                                End If

                            End If

274                     Next BuscarY
276                 Next BuscarX

278                 If poner Then
280                     MapData(X, y).Blocked = bloquear * &HF
282                     InitGrh MapData(X, y).ObjGrh, ObjData(objeto).grhindex
284                     MapData(X, y).OBJInfo.objindex = Text5
286                     MapData(X, y).OBJInfo.Amount = 1

                    End If

288                 If MapData(X, y).Graphic(MAP_LAYER_OBJECTS).grhindex <> MapData(X, y).objGrh.grhindex Then MapData(X, y).Graphic(MAP_LAYER_OBJECTS) = MapData(X, y).objGrh
                Else
290                 i = i - 1

                End If

292         Next i

        End If

294     Call AddtoRichTextBox(FrmMain.RichTextBox1, "Se agregaron " & cantidad & " arboles al mapa.", 255, 255, 255, False, True, False)
296     Call DibujarMiniMapa
298     DibujarMiniMapaParaMAPA
300     MapInfo.Changed = 1
        Exit Sub
Insertar_Click_Err:
302     Call RegistrarError(Err.Number, Err.Description, "FrmArboles.Insertar_Click", Erl)

304     Resume Next

End Sub
