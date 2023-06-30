VERSION 5.00
Begin VB.Form DesplazarTranslados 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Desplazar Translados"
   ClientHeight    =   4845
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7140
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4845
   ScaleWidth      =   7140
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox DestinoDerecha 
      Height          =   375
      Left            =   5520
      TabIndex        =   20
      Text            =   "13"
      Top             =   2040
      Width           =   495
   End
   Begin VB.TextBox ActualXDerecha 
      Height          =   285
      Left            =   4560
      TabIndex        =   18
      Text            =   "92"
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox DesplazadaXDerecha 
      Height          =   375
      Left            =   4560
      TabIndex        =   17
      Text            =   "88"
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox DestinoIzquierda 
      Height          =   375
      Left            =   1200
      TabIndex        =   16
      Text            =   "87"
      Top             =   2160
      Width           =   495
   End
   Begin VB.TextBox DesplazadaXIzquierda 
      Height          =   375
      Left            =   2040
      TabIndex        =   15
      Text            =   "12"
      Top             =   2400
      Width           =   495
   End
   Begin VB.TextBox ActualXIzquierda 
      Height          =   285
      Left            =   2040
      TabIndex        =   14
      Text            =   "9"
      Top             =   2040
      Width           =   495
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Procesar"
      Height          =   615
      Left            =   2880
      TabIndex        =   12
      Top             =   1920
      Width           =   1575
   End
   Begin VB.TextBox DestinoYInferior 
      Height          =   285
      Left            =   3720
      TabIndex        =   11
      Text            =   "11"
      Top             =   3900
      Width           =   495
   End
   Begin VB.TextBox DestinoSuperior 
      Height          =   285
      Left            =   3480
      TabIndex        =   9
      Text            =   "90"
      Top             =   340
      Width           =   495
   End
   Begin VB.TextBox DesplazadaYInferior 
      Height          =   285
      Left            =   4680
      TabIndex        =   7
      Text            =   "91"
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox DesplazadaYSuperior 
      Height          =   285
      Left            =   4680
      TabIndex        =   5
      Text            =   "10"
      Top             =   920
      Width           =   495
   End
   Begin VB.TextBox ActualYInferior 
      Height          =   285
      Left            =   3000
      TabIndex        =   3
      Text            =   "94"
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox ActualYSuperior 
      Height          =   285
      Left            =   2880
      TabIndex        =   1
      Text            =   "7"
      Top             =   920
      Width           =   495
   End
   Begin VB.Label Label8 
      Caption         =   "Actual X"
      Height          =   255
      Left            =   4440
      TabIndex        =   19
      Top             =   1680
      Width           =   735
   End
   Begin VB.Label Label7 
      Caption         =   "Actual X"
      Height          =   255
      Left            =   2040
      TabIndex        =   13
      Top             =   1800
      Width           =   735
   End
   Begin VB.Label Label6 
      Caption         =   "Destino Y="
      Height          =   255
      Left            =   2880
      TabIndex        =   10
      Top             =   3960
      Width           =   1095
   End
   Begin VB.Label Label5 
      Caption         =   "Destino Y="
      Height          =   255
      Left            =   2640
      TabIndex        =   8
      Top             =   360
      Width           =   1095
   End
   Begin VB.Shape Shape2 
      Height          =   3135
      Left            =   1800
      Top             =   720
      Width           =   3615
   End
   Begin VB.Label Label4 
      Caption         =   "Desplazar a Y="
      Height          =   255
      Left            =   3480
      TabIndex        =   6
      Top             =   3405
      Width           =   1095
   End
   Begin VB.Label Label3 
      Caption         =   "Desplazar a Y="
      Height          =   255
      Left            =   3480
      TabIndex        =   4
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Actual Y="
      Height          =   255
      Left            =   2160
      TabIndex        =   2
      Top             =   3405
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Actual Y="
      Height          =   255
      Left            =   2040
      TabIndex        =   0
      Top             =   960
      Width           =   1095
   End
   Begin VB.Shape Shape1 
      Height          =   2895
      Left            =   1920
      Top             =   840
      Width           =   3375
   End
End
Attribute VB_Name = "DesplazarTranslados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Sub Command1_Click()
    
        On Error GoTo Command1_Click_Err
    
        Dim X As Byte

        Dim y As Byte

100     For X = 13 To 87
102         For y = ActualYSuperior To ActualYSuperior

104             If MapData(X, y).TileExit.Map <> 0 Then
106                 MapData(X, DesplazadaYSuperior).TileExit.Map = MapData(X, y).TileExit.Map
108                 MapData(X, DesplazadaYSuperior).TileExit.X = MapData(X, y).TileExit.X
110                 MapData(X, DesplazadaYSuperior).TileExit.y = DestinoSuperior
112                 MapData(X, y).TileExit.Map = 0
114                 MapData(X, y).TileExit.X = 0
116                 MapData(X, y).TileExit.y = 0

                End If

118         Next y
120     Next X

122     For X = 13 To 87
124         For y = ActualYInferior To ActualYInferior

126             If MapData(X, y).TileExit.Map <> 0 Then
128                 MapData(X, DesplazadaYInferior).TileExit.Map = MapData(X, y).TileExit.Map
130                 MapData(X, DesplazadaYInferior).TileExit.X = MapData(X, y).TileExit.X
132                 MapData(X, DesplazadaYInferior).TileExit.y = DestinoYInferior
134                 MapData(X, y).TileExit.Map = 0
136                 MapData(X, y).TileExit.X = 0
138                 MapData(X, y).TileExit.y = 0

                End If

140         Next y
142     Next X

144     For X = ActualXIzquierda To ActualXIzquierda
146         For y = 11 To 90

148             If MapData(X, y).TileExit.Map <> 0 Then
150                 MapData(DesplazadaXIzquierda, y).TileExit.Map = MapData(X, y).TileExit.Map
152                 MapData(DesplazadaXIzquierda, y).TileExit.X = DestinoIzquierda
154                 MapData(DesplazadaXIzquierda, y).TileExit.y = MapData(X, y).TileExit.y
156                 MapData(X, y).TileExit.Map = 0
158                 MapData(X, y).TileExit.X = 0
160                 MapData(X, y).TileExit.y = 0

                End If

162         Next y
164     Next X

166     For X = ActualXDerecha To ActualXDerecha
168         For y = 11 To 90

170             If MapData(X, y).TileExit.Map <> 0 Then
172                 MapData(DesplazadaXDerecha, y).TileExit.Map = MapData(X, y).TileExit.Map
174                 MapData(DesplazadaXDerecha, y).TileExit.X = DestinoDerecha
176                 MapData(DesplazadaXDerecha, y).TileExit.y = MapData(X, y).TileExit.y
178                 MapData(X, y).TileExit.Map = 0
180                 MapData(X, y).TileExit.X = 0
182                 MapData(X, y).TileExit.y = 0

                End If

184         Next y
186     Next X
    
        Exit Sub

Command1_Click_Err:
188     Call RegistrarError(Err.Number, Err.Description, "DesplazarTranslados.Command1_Click", Erl)

190     Resume Next
    
End Sub
