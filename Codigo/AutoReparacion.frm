VERSION 5.00
Begin VB.Form AutoReparacion 
   Caption         =   "Autoreparacion de mapas"
   ClientHeight    =   2835
   ClientLeft      =   20160
   ClientTop       =   8460
   ClientWidth     =   4965
   LinkTopic       =   "Form4"
   ScaleHeight     =   2835
   ScaleWidth      =   4965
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
      Left            =   840
      TabIndex        =   5
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton CmdAgregar 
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
      Left            =   3240
      TabIndex        =   2
      Top             =   360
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
      Left            =   1920
      TabIndex        =   1
      Text            =   "1"
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton CmdEliminar 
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
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   1455
   End
   Begin WorldEditor.lvButtons_H cmdCerrar 
      Height          =   495
      Left            =   2640
      TabIndex        =   3
      Top             =   2160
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
      Left            =   600
      TabIndex        =   7
      Top             =   2280
      Width           =   1575
   End
   Begin VB.Label LvlCorresponde 
      Caption         =   "Ese GRH corresponde al Grafico"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   1920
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
      Left            =   480
      TabIndex        =   4
      Top             =   1080
      Width           =   2175
   End
End
Attribute VB_Name = "AutoReparacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdAgregar_Click()
Dim iniFilePath As String
Dim grhNumber As Long
Dim fileContent As String
Dim newContent As String
Dim fileNumber As Integer
Dim Index As Long
Dim agregarNumero As Boolean

    iniFilePath = App.Path & "\..\AO20WEReyarB\BloqGrafXY.ini"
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
            MsgBox "El número ya existe en el archivo INI."
            Exit Sub
        Else
            ' Pedir confirmación para agregar el número
            agregarNumero = MsgBox("El número no existe en el archivo INI. ¿Deseas agregarlo?", vbYesNo) = vbYes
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

End Sub




Private Sub cmdCerrar_Click()
Unload Me
End Sub


Private Sub CmdEliminar_Click()

    Dim filePath As String
    Dim searchValue As String
    Dim fileContent As String
    Dim newValue As String
    
    ' Obtener la ruta del archivo
    filePath = App.Path & "\..\AO20WEReyarB\BloqGrafXY.ini"
    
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
        MsgBox "El valor " & searchValue & " no se encontró en el archivo en BloqGrafXY.ini.", vbInformation
    Else
        ' Mostrar confirmación y guardar los cambios
        If MsgBox("Se encontró el valor " & searchValue & " en BloqGrafXY.ini. ¿Deseas eliminarlo?", vbQuestion + vbYesNo) = vbYes Then
            Open filePath For Output As #1
            Print #1, newValue
            Close #1
        End If
    End If
    
    Call CmdEliminarXY_Click
End Sub

Private Sub CmdEliminarXY_Click()

    Dim filePath As String
    Dim searchValue As String
    Dim fileContent As String
    Dim newValue As String

    ' Obtener la ruta del archivo
    filePath = App.Path & "\..\AO20WEReyarB\BloqEnXY.ini"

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
        MsgBox "El valor no se encontró en el archivo en BloqEnXY.ini.", vbInformation
    Else
        ' Mostrar confirmación y guardar los cambios
        If MsgBox("Se encontró el valor en BloqEnXY.ini. ¿Deseas eliminarlo?", vbQuestion + vbYesNo) = vbYes Then
            Open filePath For Output As #1
            Print #1, newValue
            Close #1
        End If
    End If
End Sub
Private Sub TxtNroGRH_Change()
        
    If TxtNroGRH.Text <> "" And IsNumeric(TxtNroGRH.Text) = True Then
        If TxtNroGRH.Text > MaxGrhs Then Exit Sub
        If TxtNroGRH.Text < 1 Then Exit Sub
        lblPNG.Caption = GrhData(TxtNroGRH.Text).FileNum

    End If
End Sub


