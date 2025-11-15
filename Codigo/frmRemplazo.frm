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
      Left            =   4680
      TabIndex        =   38
      Top             =   4560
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
      Left            =   6120
      Top             =   3480
   End
   Begin VB.CheckBox AllMaps 
      Caption         =   "Todos los mapas"
      Height          =   375
      Left            =   4680
      TabIndex        =   29
      Top             =   4080
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      Caption         =   "Triggers"
      Height          =   855
      Left            =   4680
      TabIndex        =   22
      Top             =   1560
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
         Text            =   "0"
         Top             =   330
         Width           =   735
      End
      Begin VB.TextBox NpcReplaceFrom 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   720
         TabIndex        =   17
         Text            =   "0"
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
      Height          =   1335
      Index           =   1
      Left            =   4680
      TabIndex        =   10
      Top             =   120
      Width           =   4095
      Begin VB.OptionButton OptRemplazarGrafico 
         Caption         =   "Remplazar X Grafico"
         Height          =   255
         Left            =   1800
         TabIndex        =   49
         Top             =   480
         Width           =   1935
      End
      Begin VB.OptionButton OptRemplazarObjeto 
         Caption         =   "Remplazar X Objeto"
         Height          =   195
         Left            =   1800
         TabIndex        =   48
         Top             =   240
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.TextBox ObjReplaceFrom 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   840
         TabIndex        =   12
         Text            =   "0"
         Top             =   330
         Width           =   735
      End
      Begin VB.TextBox ObjReplaceTo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   840
         TabIndex        =   11
         Text            =   "0"
         Top             =   840
         Width           =   735
      End
      Begin WorldEditor.lvButtons_H Reemplazar 
         Height          =   375
         Index           =   1
         Left            =   2640
         TabIndex        =   13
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
         Caption         =   "X Objeto"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   14
         Top             =   840
         Width           =   630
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

Private Sub Form_Load()

    ' Otros códigos de inicialización del formulario
    Dim i As Integer ' Declarar la variable i

    ' Verificar el valor inicial de ReportOnly
    If ReportOnly.Value = 1 Then
        Reemplazar(0).Caption = "Informar"

        For i = 1 To 5
            Reemplazar(i).Caption = "Informar"
        Next i

    Else
        Reemplazar(0).Caption = "Remplazar"

        For i = 1 To 5
            Reemplazar(i).Caption = "Remplazar"
        Next i

    End If

End Sub

Private Sub ReportOnly_Click()

    ' Verificar el nuevo valor de ReportOnly.Value
    Dim i As Integer ' Declarar la variable i

    If ReportOnly.Value = 1 Then
        Reemplazar(0).Caption = "Informar"

        For i = 1 To 5
            Reemplazar(i).Caption = "Informar"
        Next i

    Else
        Reemplazar(0).Caption = "Remplazar"

        For i = 1 To 5
            Reemplazar(i).Caption = "Remplazar"
        Next i

    End If

End Sub

Private Sub FromLayer_Change()
    FromLayer.Text = Val(FromLayer.Text)

End Sub

Private Sub txtGrh_Change()
    txtGrh.Text = Val(txtGrh.Text)

End Sub

Private Sub GrhReplaceFrom_Change()
    GrhReplaceFrom.Text = Val(GrhReplaceFrom.Text)

    If SameGrh.Value = vbChecked Then
        GrhReplaceTo.Text = GrhReplaceFrom.Text

    End If

End Sub

Private Sub GrhReplaceTo_Change()
    GrhReplaceTo.Text = Val(GrhReplaceTo.Text)

End Sub

Private Sub UpLayer_Change()
    UpLayer.Text = Val(UpLayer.Text)

End Sub

Private Sub IterateMaps_Timer()
    Call ReplaceOnMap(Replacing)

    If ReportOnly.Value = 0 Then
        If MapInfo.Changed = 1 Then
            Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

        End If

    End If

    If Not FrmMain.MapPest(5).visible Then
        IterateMaps.Enabled = False
        Exit Sub

    End If

    Call FrmMain.NextMap

End Sub

Private Sub NpcReplaceFrom_Change()
    NpcReplaceFrom.Text = Val(NpcReplaceFrom.Text)

End Sub

Private Sub NpcReplaceTo_Change()
    NpcReplaceTo.Text = Val(NpcReplaceTo.Text)

End Sub

Private Sub ObjReplaceFrom_Change()
    ObjReplaceFrom.Text = Val(ObjReplaceFrom.Text)

End Sub

Private Sub ObjReplaceTo_Change()
    ObjReplaceTo.Text = Val(ObjReplaceTo.Text)

End Sub

Private Sub Reemplazar_Click(Index As Integer)

    Dim changeabletext  As String

    Dim informeFilePath As String

    informeFilePath = App.Path & "\..\WE2024\Informes.txt"

    ' Verificar si el archivo existe
    If Dir(informeFilePath) <> "" Then
        ' Si existe, eliminar el archivo
        Kill informeFilePath

    End If

    If AllMaps.Value = vbChecked Then
        If ReportOnly.Value = 0 Then
            changeabletext = " remplazar "
        Else
            changeabletext = " buscar "

        End If

        If MsgBox("¿Está seguro que desea" & changeabletext & "en todos los mapas?", vbYesNo, "Reemplazar o Busqueda") = vbYes Then

            Dim FileName As String

            FileName = PATH_Save & NameMap_Save & "1.csm"

            If FileExist(FileName, vbArchive) = False Then
                Unload Me
                MsgBox "Primero abre algún mapa de la carpeta a convertir.", vbOKOnly, "Error"
                Exit Sub

            End If

            Call AbrirMapa(FileName)
            Replacing = Index
            IterateMaps.Enabled = True

        End If

    Else
        Call ReplaceOnMap(Index)

    End If

    Call MsgBox("Tarea finalizada")

End Sub

'Private Sub ConvertirInformeAExcel()
'    Dim informeFilePath As String
'    Dim csvFilePath As String
'    Dim informeFileNum As Integer
'    Dim csvFileNum As Integer
'    Dim linea As String
'    Dim columnas() As String
'    Dim encabezado As String
'    Dim i As Integer
'
'    ' Definir la ruta del archivo de informe y el archivo CSV
'    informeFilePath = App.Path & "\..\WE2024\Informes.txt"
'    csvFilePath = App.Path & "\..\WE2024\Informes.csv"
'
'    ' Verificar si el archivo de informe existe
'    If Dir(informeFilePath) = "" Then
'        MsgBox "No se encontró el archivo Informes.txt.", vbExclamation, "Error"
'        Exit Sub
'    End If
'
'    ' Eliminar el archivo CSV si ya existe
'    If Dir(csvFilePath) <> "" Then
'        Kill csvFilePath
'    End If
'
'    ' Abrir el archivo de informe para lectura
'    informeFileNum = FreeFile
'    Open informeFilePath For Input As #informeFileNum
'
'    ' Crear y abrir el archivo CSV para escritura
'    csvFileNum = FreeFile
'    Open csvFilePath For Output As #csvFileNum
'
'    ' Escribir el encabezado en el archivo CSV
'      encabezado = "Mapa, Posición X,Posición Y, NPC, Exp/HP,Factor, Valores, Exp/Oro,Factor, Valores, Nombre del NPC, Resultado"
'
'    Print #csvFileNum, encabezado
'
'    ' Leer el archivo de informe línea por línea
'    Do While Not EOF(informeFileNum)
'        Line Input #informeFileNum, linea
'
'        ' Separar la línea por ";"
'        columnas = Split(linea, ";")
'
'        ' Recorrer las columnas y escribirlas en el CSV, separadas por comas
'        For i = LBound(columnas) To UBound(columnas)
'            If i = UBound(columnas) Then
'                ' Si es la última columna, no agregar la coma al final
'                Print #csvFileNum, columnas(i);
'            Else
'                ' Agregar la coma entre columnas
'                Print #csvFileNum, columnas(i) & ",";
'            End If
'        Next i
'
'        ' Agregar una nueva línea en el archivo CSV
'        Print #csvFileNum,
'
'    Loop
'
'    ' Cerrar ambos archivos
'    Close #informeFileNum
''    Close #csvFileNum
''
''    ' Llamar a la función para abrir y agregar filtros en Excel
''    AbrirCSVConFiltros csvFilePath
''
'    MsgBox "Informe convertido a CSV correctamente y abierto en Excel con filtros.", vbInformation, "Proceso completado"
'End Sub
'Private Sub AbrirCSVConFiltros(csvFilePath As String)
'    Dim xlApp As Object
'    Dim xlBook As Object
'    Dim xlSheet As Object
'
'    ' Crear una nueva instancia de Excel
'    Set xlApp = CreateObject("Excel.Application")
'
'    ' Hacer visible la instancia de Excel
'    xlApp.visible = True
'
'    ' Abrir el archivo CSV en Excel
'    Set xlBook = xlApp.Workbooks.Open(csvFilePath)
'
'    ' Seleccionar la primera hoja de cálculo
'    Set xlSheet = xlBook.Sheets(1)
'
'    ' Agregar filtros a las columnas (1:7 cubre desde la columna A hasta G, ajustar si es necesario)
'    xlSheet.Rows("1:1").AutoFilter
'
'    ' Guardar el archivo como un archivo de Excel (.xlsx)
'    xlBook.SaveAs Replace(csvFilePath, ".csv", ".xlsx"), 51 ' 51 es el código para XLSX
'
'    ' Cerrar el libro de Excel
'    xlBook.Close SaveChanges:=True
'
'    ' Cerrar la aplicación de Excel
''    xlApp.Quit
'
'    ' Liberar los objetos
'    Set xlSheet = Nothing
'    Set xlBook = Nothing
'    Set xlApp = Nothing
'End Sub
Private Sub SameGrh_Click()

    If SameGrh.Value = vbChecked Then
        GrhReplaceTo.Text = GrhReplaceFrom.Text
        GrhReplaceTo.Enabled = False
    Else
        GrhReplaceTo.Enabled = True

    End If

End Sub

Private Sub TriggerReplaceFrom_Change()
    TriggerReplaceFrom.Text = Val(TriggerReplaceFrom.Text)

End Sub

Private Sub TriggerReplaceTo_Change()
    TriggerReplaceTo.Text = Val(TriggerReplaceTo.Text)

End Sub

Private Sub ReplaceOnMap(ByVal Index As Integer)

    Dim ValueFrom       As Long, ValueTo As Long

    Dim informeFileNum  As Integer

    Dim informeFilePath As String

    Dim BordeX          As Integer, BordeY As Integer

    BordeX = 11
    BordeY = 8

    Dim X As Integer, y As Integer

    ' Obtener la ruta del archivo de informe
    informeFilePath = App.Path & "\..\WE2024\Informes.txt"
    ' Verificar si el archivo existe
    '106     If Dir(informeFilePath) <> "" Then
    '            ' Si existe, eliminar el archivo
    '            Kill informeFilePath
    '        End If
    ' Abrir el archivo de informe para escritura
    informeFileNum = FreeFile
    Call EnsureFileIsUtf8(informeFilePath)
    Open informeFilePath For Binary As informeFileNum
    Call WriteUtf8Bom(informeFileNum)

    Select Case Index

        Case 0
            ValueFrom = Val(GrhReplaceFrom.Text)
            ValueTo = Val(GrhReplaceTo.Text)

            Dim LayerFrom As Integer, LayerTo As Integer

            LayerFrom = Val(FromLayer.Text)
            LayerTo = Val(UpLayer.Text)

            For LayerFrom = 1 To 4 'Busco en todas las capas
                For y = YMinMapSize To YMaxMapSize
                    For X = XMinMapSize To XMaxMapSize

                        With MapData(X, y)

                            If .Graphic(LayerFrom).grhindex = ValueFrom Then
                                If ReportOnly.Value = 0 Then
                                    .Graphic(LayerFrom).grhindex = 0
                                    Call InitGrh(.Graphic(LayerTo), ValueTo)

                                    If ValueTo = 0 Then
                                        .Blocked = 15
                                        MapInfo.Changed = 1

                                    End If

                                    MapInfo.Changed = 1
                                    Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                            ", cambio de capa al grafico = " & ValueFrom)
                                Else
                                    Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                            ", Grafico buscado = " & ValueFrom)
                                        Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y= " & y & _
                                                ", Se remplaza el Objeto = " & ValueFrom & " por el "; ValueTo)
                                        Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y= " & y & _
                                                ", Se remplaza el Grafico = " & ValueFrom & " por el "; ValueTo)
                                    Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y= " & y & _
                                            ", Se quito el Objeto = " & ValueFrom)
                                Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Objeto buscado = " & _
                                        ValueFrom)
                                End If

                            End If

                            Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & " Y=" & y & "; Obj: " & MapData(X, y).OBJInfo.objindex & " ; ObjType= " & ObjData( _
                                    y).OBJInfo.Amount)
                                Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", NPC " & ValueFrom & _
                                        " remplazado por " & ValueTo)
                                    Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", NPC buscado = " _
                                            & ValueFrom)
                                    Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; Valores del NPC muy altos!")

                                    Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; NPCs no deberan dar oro.")
                                    Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; El NPC est bien.")
                                    Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; El NPC no tiene HP y da Experiencia ")

                                    Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; El NPC no tiene HP da exp y Oro")
                                    Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; El NPC Solo da Oro - Ver que no supere el 10% de su vida")
                                    Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; NPC no calificado.")

                            Call PrintUtf8(informeFileNum, "NPC buscado Nro." & ValueFrom & "  Nombre " & NpcData(MapData(X, y).npcIndex).Name & ". Se encuentra en el "; FrmMain.MapPest( _
                                    4).Caption & " X=" & X & ", Y=" & y)
                                Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                        ", Trigger's del grafico " & ValueFrom & " se cambi a  " & ValueTo)
                                Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                        ", Trigger's del grafico " & ValueFrom & " es " & .Trigger)
                                Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                        ", Trigger's del grafico " & ValueFrom & " se cambio a  " & ValueTo)
                                Call PrintUtf8(informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                        ", Trigger's del grafico " & ValueFrom & " es " & .Trigger)
                                Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Bloqueo del grafico " & ValueFrom & " Se cambia a  " & txtNumBloq)
                                Call PrintUtf8(informeFileNum, FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Bloqueo encontrado en el grafico " & ValueFrom & " es " & .Blocked)
                                    ElseIf OptRemplazarGrafico.Value = True Then

                                    End If

                                Else
                                    .Graphic(3).grhindex = 0
                                    .ObjGrh.grhindex = 0
                                    .Blocked = 0
                                    Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y= " & y & _
                                            ", Se quito el Objeto = " & ValueFrom

                                End If

                                If OptRemplazarObjeto.Value = True Then
                                    .OBJInfo.objindex = ValueTo
                                    MapInfo.Changed = 1

                                End If

                            Else
                                ' Escribir información en el archivo de informe
                                Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Objeto buscado = " & _
                                        ValueFrom

                                ' crear un archivo de texto llamado informe si no existe
                                If Dir(informeFilePath) = "" Then
                                    FileCopy App.Path & "\..\WE2024\Informes.txt", informeFilePath

                                End If

                            End If

                        ElseIf .OBJInfo.objindex > 0 And ValueFrom = 0 Then
                            'Escribir información en el archivo de informe
                            Print #informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & " Y=" & y & "; Obj: " & MapData(X, y).OBJInfo.objindex & " ; ObjType= " & ObjData( _
                                    MapData(X, y).OBJInfo.objindex).ObjType & "; Nombre:" & ObjData(MapData(X, y).OBJInfo.objindex).Name & " ; Cant.:" & MapData(X, _
                                    y).OBJInfo.Amount

                            ' crear un archivo de texto llamado informe si no existe
                            If Dir(informeFilePath) = "" Then
                                FileCopy App.Path & "\..\WE2024\Informes.txt", informeFilePath

                            End If

                        End If

                    End With

                Next X
            Next y

            ' Cerrar el archivo de informe
            Close informeFileNum

        Case 2
            ValueFrom = Val(NpcReplaceFrom.Text)
            ValueTo = Val(NpcReplaceTo.Text)

            For y = YMinMapSize To YMaxMapSize
                For X = XMinMapSize To XMaxMapSize

                    With MapData(X, y)

                        If .npcIndex = ValueFrom Then
                            If ReportOnly.Value = 0 Then
                                If ValueTo <> 0 Then
                                    Call MakeChar(NextOpenChar(), NpcData(ValueTo).Body, NpcData(ValueTo).Head, NpcData(ValueTo).Heading, X, y)
                                Else
                                    Call EraseChar(.CharIndex)

                                End If

                                .npcIndex = ValueTo
                                MapInfo.Changed = 1
                                Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", NPC " & ValueFrom & _
                                        " remplazado por " & ValueTo
                            Else

                                ' Escribir información en el archivo de informe
                                If ValueTo <> 0 Then
                                    Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", NPC buscado = " _
                                            & ValueFrom

                                End If

                                ' crear un archivo de texto llamado informe si no existe
                                If Dir(informeFilePath) = "" Then
                                    FileCopy App.Path & "\..\WE2024\Informes.txt", informeFilePath

                                End If

                            End If

                        ElseIf .npcIndex > 0 And ValueFrom = 0 Then

                            ' Escribir información en el archivo de informeNpcData
                            Dim valorOroExp As Double

                            ' Verificar si MaxHP es mayor que 0 para evitar división por cero
                            If NpcData(MapData(X, y).npcIndex).GiveGld > 0 And NpcData(MapData(X, y).npcIndex).GiveExp > 0 Then
                                valorOroExp = NpcData(MapData(X, y).npcIndex).GiveGld / NpcData(MapData(X, y).npcIndex).GiveExp
                            Else
                                valorOroExp = 0

                            End If

                            Dim valorExpHP As Double

                            ' Verificar si MaxHP es mayor que 0 para evitar división por cero
                            If NpcData(MapData(X, y).npcIndex).MaxHP > 0 And NpcData(MapData(X, y).npcIndex).GiveExp > 0 Then
                                valorExpHP = NpcData(MapData(X, y).npcIndex).GiveExp / NpcData(MapData(X, y).npcIndex).MaxHP
                            Else
                                valorExpHP = 0

                            End If

                            ' Usar Select Case para manejar diferentes valores de valorExpHP y valorOroExp
                            Select Case True

                                Case valorExpHP > 1.3 Or valorOroExp > 3
                                    ' Mensaje si valorExpHP es mayor que 1.3 o valorOroExp es mayor que 3
                                    Print #informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            Format(valorExpHP, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, y).npcIndex).MaxHP & _
                                            "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; ¡Valores del NPC muy altos!"

                                Case (valorExpHP >= 1 And valorExpHP <= 1.3) And valorOroExp > 0
                                    ' Mensaje si valorExpHP es menor o igual que 1.3 y valorOroExp es mayor que 0
                                    Print #informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            Format(valorExpHP, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, y).npcIndex).MaxHP & _
                                            "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; NPCs no deberían dar oro."

                                Case (valorExpHP > 0 And valorExpHP <= 0.99) And valorOroExp < 0.9
                                    ' Mensaje si valorExpHP es mayor que 0 y valorOroExp es menor que 0.9
                                    Print #informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            Format(valorExpHP, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, y).npcIndex).MaxHP & _
                                            "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; El NPC está bien."

                                Case (NpcData(MapData(X, y).npcIndex).MaxHP = 0 And NpcData(MapData(X, y).npcIndex).GiveExp > 0) And NpcData(MapData(X, y).npcIndex).GiveGld = 0
                                    ' Mensaje si valorExpHP es 0 y GiveExp es mayor que 0 pero no da oro
                                    Print #informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            Format(valorExpHP, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, y).npcIndex).MaxHP & _
                                            "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; El NPC no tiene HP y da Experiencia "

                                Case (NpcData(MapData(X, y).npcIndex).MaxHP = 0 And NpcData(MapData(X, y).npcIndex).GiveExp > 0) And NpcData(MapData(X, y).npcIndex).GiveGld > 0
                                    ' Mensaje si valorExpHP es 0 y GiveExp es mayor que 0 pero da Oro
                                    Print #informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            Format(valorExpHP, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, y).npcIndex).MaxHP & _
                                            "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; El NPC no tiene HP da exp y Oro"

                                Case (NpcData(MapData(X, y).npcIndex).MaxHP > 0 And NpcData(MapData(X, y).npcIndex).GiveExp = 0) And NpcData(MapData(X, y).npcIndex).GiveGld > 0
                                    ' Mensaje si valorExpHP es 0 y GiveExp es mayor que 0 pero da Oro
                                    Print #informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            Format(valorExpHP, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, y).npcIndex).MaxHP & _
                                            "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; El NPC Solo da Oro - Ver que no supere el 10% de su vida"

                                Case Else
                                    ' Mensaje para cualquier otro caso que no esté contemplado
                                    Print #informeFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & y & "; NPCs: " & MapData(X, y).npcIndex & " ; " & "EXP/HP ; " & _
                                            Format(valorExpHP, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, y).npcIndex).MaxHP & _
                                            "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(MapData(X, y).npcIndex).GiveExp & "/" & NpcData(MapData(X, _
                                            y).npcIndex).GiveGld & "); " & NpcData(MapData(X, y).npcIndex).Name & " ; NPC no calificado."

                            End Select

                            ' crear un archivo de texto llamado informe si no existe
                            If Dir(informeFilePath) = "" Then
                                FileCopy App.Path & "\..\WE2024\Informes.txt", informeFilePath

                            End If

                        End If

                        If .npcIndex = ValueFrom And .npcIndex <> 0 Then
                            Print #informeFileNum, "NPC buscado Nro." & ValueFrom & "  Nombre " & NpcData(MapData(X, y).npcIndex).Name & ". Se encuentra en el "; FrmMain.MapPest( _
                                    4).Caption & " X=" & X & ", Y=" & y

                        End If

                    End With

                Next X
            Next y

            ' Cerrar el archivo de informe
            Close informeFileNum

        Case 3
            ValueFrom = Val(TriggerReplaceFrom.Text)
            ValueTo = Val(TriggerReplaceTo.Text)

            For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
                For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

                    With MapData(X, y)

                        If .Trigger = ValueFrom Then
                            If ReportOnly.Value = 0 Then
                                .Trigger = ValueTo
                                MapInfo.Changed = 1
                                Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                        ", Trigger's del grafico " & ValueFrom & " se cambi a  " & ValueTo
                            Else
                                ' Escribir información en el archivo de informe
                                Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                        ", Trigger's del grafico " & ValueFrom & " es " & .Trigger

                                ' crear un archivo de texto llamado informe si no existe
                                If Dir(informeFilePath) = "" Then
                                    FileCopy App.Path & "\..\WE2024\Informes.txt", informeFilePath

                                End If

                            End If

                        End If

                    End With

                Next X
            Next y

            ' Cerrar el archivo de informe
            Close informeFileNum

        Case 4
            LayerFrom = Val(txtCapa.Text)
            ValueFrom = Val(txtGrh.Text)
            ValueTo = Val(txtTrigger.Text)

            For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
                For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

                    With MapData(X, y)

                        If .Graphic(LayerFrom).grhindex = ValueFrom Then
                            If ReportOnly.Value = 0 Then
                                .Trigger = ValueTo
                                MapInfo.Changed = 1
                                Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                        ", Trigger's del grafico " & ValueFrom & " se cambio a  " & ValueTo
                            Else
                                ' Escribir información en el archivo de informe
                                Print #informeFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & _
                                        ", Trigger's del grafico " & ValueFrom & " es " & .Trigger

                                ' crear un archivo de texto llamado informe si no existe
                                If Dir(informeFilePath) = "" Then
                                    FileCopy App.Path & "\..\WE2024\Informes.txt", informeFilePath

                                End If

                            End If

                        End If

                    End With

                Next X
            Next y

            ' Cerrar el archivo de informe
            Close informeFileNum

        Case 5
            LayerFrom = Val(txt(1).Text)
            ValueFrom = Val(txt(0).Text)
            ValueTo = Val(txtTrigger.Text)

            For y = YMinMapSize + BordeY To YMaxMapSize - BordeY
                For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

                    With MapData(X, y)

                        If .Graphic(LayerFrom).grhindex = ValueFrom Then
                            If ReportOnly.Value = 0 Then
                                .Blocked = txtNumBloq
                                MapInfo.Changed = 1
                                Print #informeFileNum, FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Bloqueo del grafico " & ValueFrom & " Se cambia a  " & txtNumBloq
                            Else
                                ' Escribir información en el archivo de informe
                                Print #informeFileNum, FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & y & ", Bloqueo encontrado en el grafico " & ValueFrom & " es " & .Blocked

                                ' crear un archivo de texto llamado informe si no existe
                                If Dir(informeFilePath) = "" Then
                                    FileCopy App.Path & "\..\WE2024\Informes.txt", informeFilePath

                                End If

                            End If

                        End If

                    End With

                Next X
            Next y

            ' Cerrar el archivo de informe
            Close informeFileNum

    End Select

End Sub
