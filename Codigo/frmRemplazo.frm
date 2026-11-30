VERSION 5.00
Begin VB.Form frmRemplazo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Reemplazo de grficos"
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
         Caption         =   "Reemplazar"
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
         Caption         =   "Grfico"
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
         Caption         =   "Bloqueo = Nro"
         Height          =   195
         Left            =   240
         TabIndex        =   41
         Top             =   750
         Width           =   1035
      End
   End
   Begin VB.CheckBox ReportOnly 
      Caption         =   "Solo informar"
      Height          =   255
      Left            =   4680
      TabIndex        =   38
      Top             =   4560
      Value           =   1  'Checked
      Width           =   1935
   End
   Begin VB.Frame FraTriggerS 
      Caption         =   "Triggers"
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
         Caption         =   "Reemplazar"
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
         Caption         =   "Triggers ="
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
   Begin WorldEditor.lvButtons_H btnVerInforme 
      Height          =   375
      Left            =   4680
      TabIndex        =   48
      Top             =   2640
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
      Caption         =   "Leer informe"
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
         Caption         =   "Reemplazar"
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
         Caption         =   "Trigger Nro"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   27
         Top             =   360
         Width           =   810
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
      Caption         =   "NPC"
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
         Caption         =   "Reemplazar"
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
         Caption         =   "NPC Nro"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   20
         Top             =   360
         Width           =   600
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
         Caption         =   "Reemplazar X Grfico"
         Height          =   255
         Left            =   1800
         TabIndex        =   49
         Top             =   480
         Width           =   1935
      End
      Begin VB.OptionButton OptRemplazarObjeto 
         Caption         =   "Reemplazar X Objeto"
         Height          =   195
         Left            =   1800
         TabIndex        =   50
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
         Caption         =   "Reemplazar"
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
      Caption         =   "Grfico"
      Height          =   1335
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4455
      Begin VB.CheckBox SameGrh 
         Caption         =   "Mismo grfico"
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
         Caption         =   "Reemplazar"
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
         Caption         =   "Grfico"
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
Dim MultiSearchInitialized As Boolean
Dim MultiSearchList() As Long
Dim MultiSearchFound() As Boolean

Private Sub ResetMultiSearchTracking()

    MultiSearchInitialized = False

End Sub

Private Sub InitMultiSearchTracking(ByRef objectIndexes() As Long)

        Dim i As Long

    ReDim MultiSearchList(LBound(objectIndexes) To UBound(objectIndexes))
    ReDim MultiSearchFound(LBound(objectIndexes) To UBound(objectIndexes))

    For i = LBound(objectIndexes) To UBound(objectIndexes)
        MultiSearchList(i) = objectIndexes(i)
        MultiSearchFound(i) = False
    Next i

    MultiSearchInitialized = True

End Sub

Private Sub MarkMultiSearchFound(ByVal objectIndex As Long)

        Dim pos As Long

    If Not MultiSearchInitialized Then Exit Sub

    pos = FindObjectIndexPosition(MultiSearchList, objectIndex)
    If pos >= 0 Then MultiSearchFound(pos) = True

End Sub

Private Sub WriteMultiSearchNotFoundReport(ByVal reportFileNum As Integer)

        Dim reportIndex As Long

    If Not MultiSearchInitialized Then Exit Sub

    For reportIndex = LBound(MultiSearchList) To UBound(MultiSearchList)
        If Not MultiSearchFound(reportIndex) Then
            Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - Objeto buscado no encontrado en ningun mapa = " & MultiSearchList(reportIndex)
        End If
    Next reportIndex

    MultiSearchInitialized = False

End Sub

Private Sub UpdateActionButtonsCaption(ByVal reportMode As Boolean)

        Dim captionText As String
        Dim i           As Integer

100     captionText = IIf(reportMode, "Informar", "Reemplazar")

102     For i = Reemplazar.LBound To Reemplazar.UBound
104         Reemplazar(i).Caption = captionText
106     Next i

End Sub

Private Function GetReportFilePath() As String

100     GetReportFilePath = App.Path & "\Informes.txt"

End Function

Private Function OpenReportFile() As Integer

        Dim fileNum As Integer

100     fileNum = FreeFile
102     Open GetReportFilePath() For Append As #fileNum

104     OpenReportFile = fileNum

End Function

Private Sub CloseReportFile(ByRef fileNum As Integer)

100     If fileNum <> 0 Then
102         Close #fileNum
104         fileNum = 0
        End If

End Sub

Private Sub btnVerInforme_Click()

        Dim reportPath As String
        Dim commandLine As String

100     reportPath = GetReportFilePath()

102     If Dir(reportPath) = vbNullString Then
104         MsgBox "No existe el archivo de informe todavia: " & reportPath, vbExclamation, "Leer informe"
            Exit Sub
        End If

106     If LenB(Dir("C:\Program Files\Notepad++\notepad++.exe")) > 0 Then
108         commandLine = Chr$(34) & "C:\Program Files\Notepad++\notepad++.exe" & Chr$(34) & " " & Chr$(34) & reportPath & Chr$(34)
110     ElseIf LenB(Dir("C:\Program Files (x86)\Notepad++\notepad++.exe")) > 0 Then
112         commandLine = Chr$(34) & "C:\Program Files (x86)\Notepad++\notepad++.exe" & Chr$(34) & " " & Chr$(34) & reportPath & Chr$(34)
        Else
114         commandLine = "notepad.exe " & Chr$(34) & reportPath & Chr$(34)
        End If

116     Call Shell(commandLine, vbNormalFocus)

End Sub

Private Sub Form_Load()

        ' Otros cdigos de inicializacin del formulario
100     Call UpdateActionButtonsCaption(ReportOnly.value = vbChecked)
102     Call ResetMultiSearchTracking

End Sub

Private Sub ReportOnly_Click()

        ' Verificar el nuevo valor de ReportOnly.Value
100     Call UpdateActionButtonsCaption(ReportOnly.value = vbChecked)
102     Call ResetMultiSearchTracking

End Sub

Private Sub FromLayer_Change()
100     FromLayer.Text = Val(FromLayer.Text)

End Sub

Private Sub txtGrh_Change()
100     txtGrh.Text = Val(txtGrh.Text)

End Sub

Private Sub GrhReplaceFrom_Change()
100     GrhReplaceFrom.Text = Val(GrhReplaceFrom.Text)

102     If SameGrh.value = vbChecked Then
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

    If ReportOnly.value = 0 Then
        If MapInfo.Changed = 1 Then
            Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

        End If

    End If

    If Not FrmMain.MapPest(5).visible Then
        IterateMaps.Enabled = False

        If ReportOnly.value = vbChecked Then
            Dim finalReportFile As Integer
            finalReportFile = OpenReportFile()
            Call WriteMultiSearchNotFoundReport(finalReportFile)
            Call CloseReportFile(finalReportFile)
        End If

        Call MsgBox("Tarea finalizada")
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

If InStr(ObjReplaceFrom.Text, ",") = 0 Then
ObjReplaceFrom.Text = Val(ObjReplaceFrom.Text)
        End If

End Sub

Private Sub ObjReplaceTo_Change()
100     ObjReplaceTo.Text = Val(ObjReplaceTo.Text)

End Sub

Private Sub Reemplazar_Click(index As Integer)

        Dim changeabletext  As String
        Dim informeFilePath As String
        Dim reportOnlyMode  As Boolean
        Dim fileNum         As Integer

100     informeFilePath = GetReportFilePath()
102     reportOnlyMode = (ReportOnly.value = vbChecked)
103     Call ResetMultiSearchTracking

104     If reportOnlyMode Then
106         If Dir(informeFilePath) <> "" Then
                On Error GoTo ReportFileInUse
108             fileNum = FreeFile
110             Open informeFilePath For Input Lock Read Write As #fileNum
112             Close #fileNum
114             Kill informeFilePath
                On Error GoTo 0
            End If
        End If

116     If AllMaps.value = vbChecked Then
118         If reportOnlyMode Then
120             changeabletext = " buscar "
            Else
122             changeabletext = " reemplazar "
            End If

124         If MsgBox("Est seguro que desea" & changeabletext & "en todos los mapas?", vbYesNo, "Reemplazar o Bsqueda") = vbYes Then

                Dim filename As String

126             filename = PATH_Save & NameMap_Save & "1.csm"

128             If FileExist(filename, vbArchive) = False Then
130                 Unload Me
132                 MsgBox "Primero abre algn mapa de la carpeta a convertir.", vbOKOnly, "Error"
                    Exit Sub

                End If

134             Call AbrirMapa(filename)
136             Replacing = index
138             IterateMaps.Enabled = True

            End If

        Else
140         Call ReplaceOnMap(index)

            If reportOnlyMode Then
                Dim finalReportFile As Integer
                finalReportFile = OpenReportFile()
                Call WriteMultiSearchNotFoundReport(finalReportFile)
                Call CloseReportFile(finalReportFile)
            End If

142         Call MsgBox("Tarea finalizada")

        End If

        Exit Sub

ReportFileInUse:
144     If fileNum <> 0 Then Close #fileNum
146     MsgBox "No se pudo preparar el archivo de informe. Verifique que no est en uso.", vbExclamation, "Archivo de informe"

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
'        MsgBox "No se encontr el archivo Informes.txt.", vbExclamation, "Error"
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
'      encabezado = "Mapa, Posicin X,Posicin Y, NPC, Exp/HP,Factor, Valores, Exp/Oro,Factor, Valores, Nombre del NPC, Resultado"
'
'    Print #csvFileNum, encabezado
'
'    ' Leer el archivo de informe lnea por lnea
'    Do While Not EOF(informeFileNum)
'        Line Input #informeFileNum, linea
'
'        ' Separar la lnea por ";"
'        columnas = Split(linea, ";")
'
'        ' Recorrer las columnas y escribirlas en el CSV, separadas por comas
'        For i = LBound(columnas) To UBound(columnas)
'            If i = UBound(columnas) Then
'                ' Si es la ltima columna, no agregar la coma al final
'                Print #csvFileNum, columnas(i);
'            Else
'                ' Agregar la coma entre columnas
'                Print #csvFileNum, columnas(i) & ",";
'            End If
'        Next i
'
'        ' Agregar una nueva lnea en el archivo CSV
'        Print #csvFileNum,
'
'    Loop
'
'    ' Cerrar ambos archivos
'    Close #informeFileNum
''    Close #csvFileNum
''
''    ' Llamar a la funcin para abrir y agregar filtros en Excel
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
'    ' Seleccionar la primera hoja de clculo
'    Set xlSheet = xlBook.Sheets(1)
'
'    ' Agregar filtros a las columnas (1:7 cubre desde la columna A hasta G, ajustar si es necesario)
'    xlSheet.Rows("1:1").AutoFilter
'
'    ' Guardar el archivo como un archivo de Excel (.xlsx)
'    xlBook.SaveAs Replace(csvFilePath, ".csv", ".xlsx"), 51 ' 51 es el cdigo para XLSX
'
'    ' Cerrar el libro de Excel
'    xlBook.Close SaveChanges:=True
'
'    ' Cerrar la aplicacin de Excel
''    xlApp.Quit
'
'    ' Liberar los objetos
'    Set xlSheet = Nothing
'    Set xlBook = Nothing
'    Set xlApp = Nothing
'End Sub
Private Sub SameGrh_Click()

100     If SameGrh.value = vbChecked Then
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

Private Sub ReplaceOnMap(ByVal index As Integer)

        Dim reportFileNum As Integer
        Dim BordeX        As Integer
        Dim BordeY        As Integer

100     BordeX = 11
102     BordeY = 8

        On Error GoTo HandleError

104     reportFileNum = OpenReportFile()

106     Select Case index

            Case 0
108             Call ReplaceGraphics(reportFileNum)
110         Case 1
112             Call ReplaceObjects(reportFileNum)
114         Case 2
116             Call ReplaceNpcs(reportFileNum)
118         Case 3
120             Call ReplaceTriggers(reportFileNum, BordeX, BordeY)
122         Case 4
124             Call AssignTriggerToGraphic(reportFileNum, BordeX, BordeY)
126         Case 5
128             Call ReplaceBlocks(reportFileNum, BordeX, BordeY)

        End Select

130     Call CloseReportFile(reportFileNum)
        Exit Sub

HandleError:
132     Call CloseReportFile(reportFileNum)
134     Err.Raise Err.Number, Err.Source, Err.Description

End Sub

Private Sub ReplaceGraphics(ByVal reportFileNum As Integer)

        Dim valueFrom   As Long
        Dim valueTo     As Long
        Dim targetLayer As Integer
        Dim layerIndex  As Integer
        Dim X           As Integer
        Dim Y           As Integer

100     valueFrom = Val(GrhReplaceFrom.Text)
102     valueTo = Val(GrhReplaceTo.Text)
104     targetLayer = Val(UpLayer.Text)

106     For layerIndex = 1 To 4 'Busco en todas las capas
108         For Y = YMinMapSize To YMaxMapSize
110             For X = XMinMapSize To XMaxMapSize

112                 With MapData(X, Y)

114                     If .Graphic(layerIndex).grhindex = valueFrom Then
116                         If ReportOnly.value = vbChecked Then
118                             Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                        " X=" & X & ", Y= " & Y & ", Capa= " & layerIndex & ", Grfico buscado = " & valueFrom
                            Else
120                             .Graphic(layerIndex).grhindex = 0
122                             Call InitGrh(.Graphic(targetLayer), valueTo)

124                             If valueTo = 0 Then
126                                 .Blocked = 15
                                End If

128                             MapInfo.Changed = 1

130                             Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                        " X=" & X & ", Y= " & Y & ", Capa origen= " & layerIndex & ", cambio de capa al grfico = " & valueFrom
                            End If
                        End If

                    End With

132             Next X
134         Next Y
136     Next layerIndex

End Sub

Private Function ParseObjectSearchList(ByVal rawValue As String, ByRef objectIndexes() As Long) As Boolean

        Dim cleanedValue As String
        Dim values()      As String
        Dim valueText     As String
        Dim i             As Long
        Dim objectIndex   As Long

cleanedValue = Replace(rawValue, " ", "")
If LenB(cleanedValue) = 0 Then Exit Function

Do While Right$(cleanedValue, 1) = ","
    cleanedValue = Left$(cleanedValue, Len(cleanedValue) - 1)
Loop

If LenB(cleanedValue) = 0 Then Exit Function

values = Split(cleanedValue, ",")
ReDim objectIndexes(0 To UBound(values))

For i = LBound(values) To UBound(values)
valueText = Trim$(values(i))
If LenB(valueText) = 0 Or Not IsNumeric(valueText) Then
Exit Function
            End If

objectIndex = CLng(valueText)
If objectIndex <= 0 Then
Exit Function
            End If

objectIndexes(i) = objectIndex
Next i

If cleanedValue <> Replace(rawValue, " ", "") Then ObjReplaceFrom.Text = cleanedValue

ParseObjectSearchList = True

End Function


Private Function FindObjectIndexPosition(ByRef objectIndexes() As Long, ByVal targetObjectIndex As Long) As Long

        Dim i As Long

    FindObjectIndexPosition = -1

    For i = LBound(objectIndexes) To UBound(objectIndexes)
        If objectIndexes(i) = targetObjectIndex Then
            FindObjectIndexPosition = i
            Exit Function
        End If
    Next i

End Function

Private Function ValidateObjectSearchList(ByRef objectIndexes() As Long) As Boolean

        Dim i            As Long
        Dim invalidItems As String

    For i = LBound(objectIndexes) To UBound(objectIndexes)
        If objectIndexes(i) <= 0 Or objectIndexes(i) > NumOBJs Then
            If LenB(invalidItems) > 0 Then invalidItems = invalidItems & ", "
            invalidItems = invalidItems & CStr(objectIndexes(i))
        ElseIf LenB(ObjData(objectIndexes(i)).name) = 0 Then
            If LenB(invalidItems) > 0 Then invalidItems = invalidItems & ", "
            invalidItems = invalidItems & CStr(objectIndexes(i))
        End If
    Next i

    If LenB(invalidItems) > 0 Then
        MsgBox "Los siguientes IDs no existen en OBJ.dat: " & invalidItems, vbExclamation, "Objetos inexistentes"
        Exit Function
    End If

    ValidateObjectSearchList = True

End Function

Private Sub ReplaceObjects(ByVal reportFileNum As Integer)

        Dim valueFrom As Long
        Dim valueTo   As Long
        Dim X         As Integer
        Dim Y         As Integer
        Dim replacingWithObject As Boolean
        Dim searchList() As Long
        Dim hasSearchList As Boolean

valueFrom = Val(ObjReplaceFrom.Text)
valueTo = Val(ObjReplaceTo.Text)
replacingWithObject = (OptRemplazarObjeto.value = True)
hasSearchList = ParseObjectSearchList(ObjReplaceFrom.Text, searchList)

If ReportOnly.value = vbChecked And valueTo = 0 Then

If Not hasSearchList Then
MsgBox "Para informar varios objetos, ingrese IDs numricos separados por comas en ObjReplaceFrom.", vbExclamation, "Lista de objetos invlida"
                Exit Sub
            End If

        If Not ValidateObjectSearchList(searchList) Then
            Exit Sub
        End If

        If Not MultiSearchInitialized Then
            Call InitMultiSearchTracking(searchList)
        End If

For Y = YMinMapSize To YMaxMapSize
For X = XMinMapSize To XMaxMapSize
With MapData(X, Y)
If .OBJInfo.objindex > 0 Then
                If FindObjectIndexPosition(searchList, .OBJInfo.objindex) >= 0 Then
                    Call MarkMultiSearchFound(.OBJInfo.objindex)
Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                        " X=" & X & ", Y= " & Y & ", Objeto buscado = " & .OBJInfo.objindex
                End If
                        End If
                    End With
Next X
Next Y

            Exit Sub
        End If

If Not ValidateObjectIndex(valueFrom, "ObjReplaceFrom") Then
            Exit Sub
        End If

If replacingWithObject And valueTo <> 0 Then
If Not ValidateObjectIndex(valueTo, "ObjReplaceTo") Then
                Exit Sub
            End If
        End If

For Y = YMinMapSize To YMaxMapSize
For X = XMinMapSize To XMaxMapSize

With MapData(X, Y)

If .OBJInfo.objindex = valueFrom And .OBJInfo.objindex > 0 Then
If ReportOnly.value = vbChecked Then
Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                    " X=" & X & ", Y= " & Y & ", Objeto buscado = " & valueFrom
                        Else
If valueTo <> 0 Then
.Graphic(MAP_LAYER_OBJECTS).grhindex = 0

If replacingWithObject Then
Call InitGrh(.ObjGrh, ObjData(valueTo).grhindex)
Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                            " X=" & X & ", Y= " & Y & ", Se reemplaza el objeto = " & valueFrom & " por el " & valueTo
ElseIf OptRemplazarGrafico.value = True Then
.Graphic(MAP_LAYER_OBJECTS).grhindex = 0
.ObjGrh.grhindex = 0
.OBJInfo.objindex = 0
MapInfo.Changed = 1
Call InitGrh(.Graphic(MAP_LAYER_OBJECTS), valueTo)
Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                            " X=" & X & ", Y= " & Y & ", Se reemplaza el grfico = " & valueFrom & " por el " & valueTo
                                End If
                            Else
.Graphic(MAP_LAYER_OBJECTS).grhindex = 0
.ObjGrh.grhindex = 0
.Blocked = 0
MapInfo.Changed = 1
Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                        " X=" & X & ", Y= " & Y & ", Se quit el objeto = " & valueFrom
                            End If

If OptRemplazarObjeto.value = True Then
.OBJInfo.objindex = valueTo
MapInfo.Changed = 1
                            End If
                        End If
ElseIf .OBJInfo.objindex > 0 And valueFrom = 0 Then
Print #reportFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & " Y=" & Y & "; Obj: " & .OBJInfo.objindex & _
                                " ; ObjType= " & ObjData(.OBJInfo.objindex).ObjType & "; Nombre:" & ObjData(.OBJInfo.objindex).name & _
                                " ; Cant.:" & .OBJInfo.Amount
                    End If

                End With

Next X
Next Y

End Sub

Private Function ValidateObjectIndex(ByVal objectIndex As Long, ByVal fieldDescription As String) As Boolean

100     If objectIndex <= 0 Or objectIndex > NumOBJs Then
102         Call ShowInvalidObjectMessage(objectIndex, fieldDescription)
            Exit Function
        End If

104     If LenB(ObjData(objectIndex).name) = 0 Then
106         Call ShowInvalidObjectMessage(objectIndex, fieldDescription)
            Exit Function
        End If

108     ValidateObjectIndex = True

End Function

Private Sub ShowInvalidObjectMessage(ByVal objectIndex As Long, ByVal fieldDescription As String)

        Dim message As String

100     message = "El valor ingresado en " & fieldDescription & " (#" & objectIndex & ") no corresponde a ningn objeto cargado." & _
                vbCrLf & "Verifique los datos del archivo OBJ.dat."

102     MsgBox message, vbExclamation, "Objeto inexistente"

End Sub

Private Sub ReplaceNpcs(ByVal reportFileNum As Integer)

        Dim valueFrom   As Long
        Dim valueTo     As Long
        Dim X           As Integer
        Dim Y           As Integer
        Dim valorOroExp As Double
        Dim valorExpHP  As Double

100     valueFrom = Val(NpcReplaceFrom.Text)
102     valueTo = Val(NpcReplaceTo.Text)

104     For Y = YMinMapSize To YMaxMapSize
106         For X = XMinMapSize To XMaxMapSize

108             With MapData(X, Y)

110                 If .npcIndex = valueFrom Then
112                     If ReportOnly.value = vbChecked Then
114                         If valueTo <> 0 Then
116                             Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                        " X=" & X & ", Y=" & Y & ", NPC buscado = " & valueFrom
                            End If
                        Else
118                         If valueTo <> 0 Then
120                             Call MakeChar(NextOpenChar(), NpcData(valueTo).Body, NpcData(valueTo).Head, NpcData(valueTo).Heading, X, Y)
                            Else
122                             Call EraseChar(.CharIndex)
                            End If

124                         .npcIndex = valueTo
126                         MapInfo.Changed = 1
128                         Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                    " X=" & X & ", Y=" & Y & ", NPC " & valueFrom & " reemplazado por " & valueTo
                        End If
130                 ElseIf .npcIndex > 0 And valueFrom = 0 Then
132                     If NpcData(.npcIndex).GiveGld > 0 And NpcData(.npcIndex).GiveExp > 0 Then
134                         valorOroExp = NpcData(.npcIndex).GiveGld / NpcData(.npcIndex).GiveExp
                        Else
136                         valorOroExp = 0
                        End If

138                     If NpcData(.npcIndex).MaxHP > 0 And NpcData(.npcIndex).GiveExp > 0 Then
140                         valorExpHP = NpcData(.npcIndex).GiveExp / NpcData(.npcIndex).MaxHP
                        Else
142                         valorExpHP = 0
                        End If

144                     Select Case True

                            Case valorExpHP > 1.3 Or valorOroExp > 3
146                             Print #reportFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & Y & "; NPCs: " & .npcIndex & " ; " & "EXP/HP ; " & _
                                        Format(valorExpHP, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).MaxHP & _
                                        "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).GiveGld & "); " & _
                                        NpcData(.npcIndex).name & " ; Valores del NPC muy altos!"

148                         Case (valorExpHP >= 1 And valorExpHP <= 1.3) And valorOroExp > 0
150                             Print #reportFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & Y & "; NPCs: " & .npcIndex & " ; " & "EXP/HP ; " & _
                                        Format(valorExpHP, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).MaxHP & _
                                        "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).GiveGld & "); " & _
                                        NpcData(.npcIndex).name & " ; NPCs no deberian dar oro."

152                         Case (valorExpHP > 0 And valorExpHP <= 0.99) And valorOroExp < 0.9
154                             Print #reportFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & Y & "; NPCs: " & .npcIndex & " ; " & "EXP/HP ; " & _
                                        Format(valorExpHP, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).MaxHP & _
                                        "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).GiveGld & "); " & _
                                        NpcData(.npcIndex).name & " ; El NPC est bien."

156                         Case (NpcData(.npcIndex).MaxHP = 0 And NpcData(.npcIndex).GiveExp > 0) And NpcData(.npcIndex).GiveGld = 0
158                             Print #reportFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & Y & "; NPCs: " & .npcIndex & " ; " & "EXP/HP ; " & _
                                        Format(valorExpHP, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).MaxHP & _
                                        "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).GiveGld & "); " & _
                                        NpcData(.npcIndex).name & " ; El NPC no tiene HP y da Experiencia "

160                         Case (NpcData(.npcIndex).MaxHP = 0 And NpcData(.npcIndex).GiveExp > 0) And NpcData(.npcIndex).GiveGld > 0
162                             Print #reportFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & Y & "; NPCs: " & .npcIndex & " ; " & "EXP/HP ; " & _
                                        Format(valorExpHP, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).MaxHP & _
                                        "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).GiveGld & "); " & _
                                        NpcData(.npcIndex).name & " ; El NPC no tiene HP da exp y Oro"

164                         Case (NpcData(.npcIndex).MaxHP > 0 And NpcData(.npcIndex).GiveExp = 0) And NpcData(.npcIndex).GiveGld > 0
166                             Print #reportFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & Y & "; NPCs: " & .npcIndex & " ; " & "EXP/HP ; " & _
                                        Format(valorExpHP, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).MaxHP & _
                                        "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).GiveGld & "); " & _
                                        NpcData(.npcIndex).name & " ; El NPC Solo da Oro - Ver que no supere el 10% de su vida"

168                         Case Else
170                             Print #reportFileNum, FrmMain.MapPest(4).Caption & "; X=" & X & ", Y=" & Y & "; NPCs: " & .npcIndex & " ; " & "EXP/HP ; " & _
                                        Format(valorExpHP, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).MaxHP & _
                                        "); EXP/ORO ;" & Format(valorOroExp, "0.00") & "; (" & NpcData(.npcIndex).GiveExp & "/" & NpcData(.npcIndex).GiveGld & "); " & _
                                        NpcData(.npcIndex).name & " ; NPC no calificado."

                        End Select
                    End If

172                 If .npcIndex = valueFrom And .npcIndex <> 0 Then
174                     Print #reportFileNum, "NPC buscado N " & valueFrom & "  Nombre " & NpcData(.npcIndex).name & ". Se encuentra en el " & _
                                FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & Y
                    End If

                End With

176         Next X
178     Next Y

End Sub

Private Sub ReplaceTriggers(ByVal reportFileNum As Integer, ByVal BordeX As Integer, ByVal BordeY As Integer)

        Dim valueFrom As Long
        Dim valueTo   As Long
        Dim X         As Integer
        Dim Y         As Integer

100     valueFrom = Val(TriggerReplaceFrom.Text)
102     valueTo = Val(TriggerReplaceTo.Text)

104     For Y = YMinMapSize + BordeY To YMaxMapSize - BordeY
106         For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

108             With MapData(X, Y)

110                 If .Trigger = valueFrom Then
112                     If ReportOnly.value = vbChecked Then
114                         Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                    " X=" & X & ", Y=" & Y & ", Triggers del grfico " & valueFrom & " es " & .Trigger
                        Else
116                         .Trigger = valueTo
118                         MapInfo.Changed = 1
120                         Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                    " X=" & X & ", Y=" & Y & ", Triggers del grfico " & valueFrom & " se cambi a " & valueTo
                        End If
                    End If

                End With

122         Next X
124     Next Y

End Sub

Private Sub AssignTriggerToGraphic(ByVal reportFileNum As Integer, ByVal BordeX As Integer, ByVal BordeY As Integer)

        Dim layerFrom As Integer
        Dim valueFrom As Long
        Dim valueTo   As Long
        Dim X         As Integer
        Dim Y         As Integer

100     layerFrom = Val(txtCapa.Text)
102     valueFrom = Val(txtGrh.Text)
104     valueTo = Val(txtTrigger.Text)

106     For Y = YMinMapSize + BordeY To YMaxMapSize - BordeY
108         For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

110             With MapData(X, Y)

112                 If .Graphic(layerFrom).grhindex = valueFrom Then
114                     If ReportOnly.value = vbChecked Then
116                         Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                    " X=" & X & ", Y=" & Y & ", Triggers del grfico " & valueFrom & " es " & .Trigger
                        Else
118                         .Trigger = valueTo
120                         MapInfo.Changed = 1
122                         Print #reportFileNum, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & FrmMain.MapPest(4).Caption & _
                                    " X=" & X & ", Y=" & Y & ", Triggers del grfico " & valueFrom & " se cambi a " & valueTo
                        End If
                    End If

                End With

124         Next X
126     Next Y

End Sub

Private Sub ReplaceBlocks(ByVal reportFileNum As Integer, ByVal BordeX As Integer, ByVal BordeY As Integer)

        Dim layerFrom As Integer
        Dim valueFrom As Long
        Dim X         As Integer
        Dim Y         As Integer

100     layerFrom = Val(txt(1).Text)
102     valueFrom = Val(txt(0).Text)

104     For Y = YMinMapSize + BordeY To YMaxMapSize - BordeY
106         For X = XMinMapSize + BordeX To XMaxMapSize - BordeX

108             With MapData(X, Y)

110                 If .Graphic(layerFrom).grhindex = valueFrom Then
112                     If ReportOnly.value = vbChecked Then
114                         Print #reportFileNum, FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & Y & ", Bloqueo encontrado en el grfico " & _
                                    valueFrom & " es " & .Blocked
                        Else
116                         .Blocked = Val(txtNumBloq.Text)
118                         MapInfo.Changed = 1
120                         Print #reportFileNum, FrmMain.MapPest(4).Caption & " X=" & X & ", Y=" & Y & ", Bloqueo del grfico " & valueFrom & _
                                    " Se cambia a  " & txtNumBloq.Text
                        End If
                    End If

                End With

122         Next X
124     Next Y

End Sub
