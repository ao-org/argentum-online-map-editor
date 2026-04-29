VERSION 5.00
Begin VB.Form frmEditarSuperficie 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Editar superficie"
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5025
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   5025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdEliminar 
      Caption         =   "Eliminar"
      Height          =   375
      Left            =   120
      TabIndex        =   10
      Top             =   3000
      Width           =   1455
   End
   Begin VB.CommandButton cmdGuardar 
      Caption         =   "Guardar"
      Height          =   375
      Left            =   1800
      TabIndex        =   9
      Top             =   3000
      Width           =   1455
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3360
      TabIndex        =   8
      Top             =   3000
      Width           =   1455
   End
   Begin VB.TextBox txtCapa 
      Height          =   285
      Left            =   1320
      TabIndex        =   7
      Top             =   2400
      Width           =   3495
   End
   Begin VB.TextBox txtAlto 
      Height          =   285
      Left            =   1320
      TabIndex        =   5
      Top             =   2040
      Width           =   3495
   End
   Begin VB.TextBox txtAncho 
      Height          =   285
      Left            =   1320
      TabIndex        =   3
      Top             =   1680
      Width           =   3495
   End
   Begin VB.TextBox txtGrhIndice 
      Height          =   285
      Left            =   1320
      TabIndex        =   1
      Top             =   1320
      Width           =   3495
   End
   Begin VB.TextBox txtNombre 
      Height          =   285
      Left            =   1320
      TabIndex        =   12
      Top             =   960
      Width           =   3495
   End
   Begin VB.Label lblNombre 
      AutoSize        =   -1  'True
      Caption         =   ""
      Height          =   195
      Left            =   120
      TabIndex        =   11
      Top             =   360
      Width           =   45
   End
   Begin VB.Label Label4 
      Caption         =   "Capa"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Label Label3 
      Caption         =   "Alto"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   2040
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Ancho"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "GrhIndice"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label Label5 
      Caption         =   "Nombre"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   960
      Width           =   1095
   End
End
Attribute VB_Name = "frmEditarSuperficie"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mReferencia As Long

Public Sub CargarSuperficie(ByVal Referencia As Long)
    Dim Leer As New clsIniReader
    Dim ruta As String
    Dim sec As String

    mReferencia = Referencia
    ruta = App.Path & "\..\Recursos\init\indices.ini"
    sec = "REFERENCIA" & Referencia

    Leer.Initialize ruta

    lblNombre.Caption = "Referencia #" & Referencia
    txtNombre.Text = Leer.GetValue(sec, "Nombre")
    txtGrhIndice.Text = Leer.GetValue(sec, "GrhIndice")
    txtAncho.Text = Leer.GetValue(sec, "Ancho")
    txtAlto.Text = Leer.GetValue(sec, "Alto")
    txtCapa.Text = Leer.GetValue(sec, "Capa")
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdEliminar_Click()
    Dim respuesta As VbMsgBoxResult
    respuesta = MsgBox("Se eliminaran Nombre, GrhIndice, Ancho, Alto y Capa de REFERENCIA" & mReferencia & ". Continuar?", vbQuestion Or vbYesNo, "Eliminar superficie")
    If respuesta <> vbYes Then Exit Sub

    GuardarSuperficie True
    Unload Me
End Sub

Private Sub cmdGuardar_Click()
    GuardarSuperficie False
    Unload Me
End Sub

Private Sub GuardarSuperficie(ByVal EliminarDatos As Boolean)
    Dim ruta As String
    Dim sec As String
    Dim indiceAnterior As Long

    ruta = App.Path & "\..\Recursos\init\indices.ini"
    sec = "REFERENCIA" & mReferencia
    indiceAnterior = FrmMain.lListado(0).ListIndex

    ActualizarReferenciaEnOrden ruta, sec, EliminarDatos
    modIndices.CargarIndicesSuperficie
    SeleccionarReferenciaTrasRecarga EliminarDatos, indiceAnterior
End Sub

Private Sub SeleccionarReferenciaTrasRecarga(ByVal PreferirSiguiente As Boolean, ByVal indiceAnterior As Long)
    Dim i As Long
    Dim refLista As Long
    Dim idxExacto As Long
    Dim idxSiguiente As Long

    idxExacto = -1
    idxSiguiente = -1

    For i = 0 To FrmMain.lListado(0).ListCount - 1
        refLista = Val(ReadField(2, FrmMain.lListado(0).List(i), Asc("#")))

        If refLista = mReferencia Then
            idxExacto = i
            Exit For
        End If

        If refLista > mReferencia Then
            If idxSiguiente = -1 Then idxSiguiente = i
        End If
    Next i

    If PreferirSiguiente Then
        If FrmMain.lListado(0).ListCount > 0 Then
            If indiceAnterior >= 0 And indiceAnterior < FrmMain.lListado(0).ListCount Then
                FrmMain.lListado(0).ListIndex = indiceAnterior
            Else
                FrmMain.lListado(0).ListIndex = FrmMain.lListado(0).ListCount - 1
            End If
        End If
    Else
        If idxExacto > -1 Then
            FrmMain.lListado(0).ListIndex = idxExacto
        ElseIf idxSiguiente > -1 Then
            FrmMain.lListado(0).ListIndex = idxSiguiente
        ElseIf FrmMain.lListado(0).ListCount > 0 Then
            FrmMain.lListado(0).ListIndex = FrmMain.lListado(0).ListCount - 1
        End If
    End If
End Sub

Private Sub ActualizarReferenciaEnOrden(ByVal Archivo As String, ByVal Seccion As String, ByVal EliminarDatos As Boolean)
    Dim hFile As Integer
    Dim contenido As String
    Dim lineas() As String
    Dim salida As String
    Dim i As Long
    Dim enSeccion As Boolean
    Dim linea As String
    Dim clave As String
    Dim p As Long
    Dim actualizadaNombre As Boolean
    Dim actualizadaGrh As Boolean
    Dim actualizadaAncho As Boolean
    Dim actualizadaAlto As Boolean
    Dim actualizadaCapa As Boolean

    hFile = FreeFile
    Open Archivo For Input As #hFile
    contenido = Input$(LOF(hFile), hFile)
    Close #hFile

    lineas = Split(contenido, vbCrLf)

    For i = LBound(lineas) To UBound(lineas)
        linea = lineas(i)

        If Left$(Trim$(linea), 1) = "[" Then
            enSeccion = (UCase$(Trim$(linea)) = "[" & UCase$(Seccion) & "]")
        End If

        If enSeccion Then
            p = InStr(1, linea, "=")
            If p > 0 Then
                clave = UCase$(Trim$(Left$(linea, p - 1)))
                Select Case clave
                    Case "NOMBRE"
                        If EliminarDatos Then GoTo SaltarLinea
                        linea = Left$(linea, p) & Trim$(txtNombre.Text)
                        actualizadaNombre = True
                    Case "GRHINDICE"
                        If EliminarDatos Then GoTo SaltarLinea
                        linea = Left$(linea, p) & Trim$(txtGrhIndice.Text)
                        actualizadaGrh = True
                    Case "ANCHO"
                        If EliminarDatos Then GoTo SaltarLinea
                        linea = Left$(linea, p) & Trim$(txtAncho.Text)
                        actualizadaAncho = True
                    Case "ALTO"
                        If EliminarDatos Then GoTo SaltarLinea
                        linea = Left$(linea, p) & Trim$(txtAlto.Text)
                        actualizadaAlto = True
                    Case "CAPA"
                        If EliminarDatos Then GoTo SaltarLinea
                        linea = Left$(linea, p) & Trim$(txtCapa.Text)
                        actualizadaCapa = True
                End Select
            End If
        End If

        If LenB(salida) = 0 Then
            salida = linea
        Else
            salida = salida & vbCrLf & linea
        End If
        
        If enSeccion And i < UBound(lineas) Then
            If Left$(Trim$(lineas(i + 1)), 1) = "[" Then
                If Not EliminarDatos Then
                    If Not actualizadaNombre Then salida = salida & vbCrLf & "Nombre=" & Trim$(txtNombre.Text)
                    If Not actualizadaGrh Then salida = salida & vbCrLf & "GrhIndice=" & Trim$(txtGrhIndice.Text)
                    If Not actualizadaAncho Then salida = salida & vbCrLf & "Ancho=" & Trim$(txtAncho.Text)
                    If Not actualizadaAlto Then salida = salida & vbCrLf & "Alto=" & Trim$(txtAlto.Text)
                    If Not actualizadaCapa Then salida = salida & vbCrLf & "Capa=" & Trim$(txtCapa.Text)
                End If
            End If
        End If
SaltarLinea:
    Next i
    
    If enSeccion Then
        If Not EliminarDatos Then
            If Not actualizadaNombre Then salida = salida & vbCrLf & "Nombre=" & Trim$(txtNombre.Text)
            If Not actualizadaGrh Then salida = salida & vbCrLf & "GrhIndice=" & Trim$(txtGrhIndice.Text)
            If Not actualizadaAncho Then salida = salida & vbCrLf & "Ancho=" & Trim$(txtAncho.Text)
            If Not actualizadaAlto Then salida = salida & vbCrLf & "Alto=" & Trim$(txtAlto.Text)
            If Not actualizadaCapa Then salida = salida & vbCrLf & "Capa=" & Trim$(txtCapa.Text)
        End If
    End If

    hFile = FreeFile
    Open Archivo For Output As #hFile
    Print #hFile, salida
    Close #hFile
End Sub
