Attribute VB_Name = "modBloqueoCache"
Option Explicit

Private Const BLOQUEO_SECTION As String = "Numeros"
Private Const BLOQUEO_KEY As String = "Valores"

Public Enum EBloqueoTipo
    BloqueoTipoNinguno = 0
    BloqueoTipoSimple = 1
    BloqueoTipoDoble = 2
    BloqueoTipoTriple = 3
    BloqueoTipoArbolMover = 4
    BloqueoTipoParticula = 5
End Enum

Private BloqueoPorTipo As Object
Private BloqueoPorGrh As Object

Public Sub BloqueoCache_Reload()
    Set BloqueoPorTipo = CreateObject("Scripting.Dictionary")
    Set BloqueoPorGrh = CreateObject("Scripting.Dictionary")

    Dim tipo As EBloqueoTipo
    For tipo = BloqueoTipoSimple To BloqueoTipoParticula
        Call CargarTipoDesdeArchivo(tipo)
    Next tipo
End Sub

Public Sub BloqueoCache_Invalidate()
    Set BloqueoPorTipo = Nothing
    Set BloqueoPorGrh = Nothing
End Sub

Public Function BloqueoRegistrar(ByVal grhNumber As Long, _
                                 ByVal tipo As EBloqueoTipo, _
                                 Optional ByVal persistir As Boolean = False) As Boolean
    Call EnsureCache

    BloqueoRegistrar = AgregarInterno(grhNumber, tipo, persistir)
End Function

Public Function BloqueoEliminar(ByVal grhNumber As Long, _
                                ByVal tipo As EBloqueoTipo, _
                                Optional ByVal persistir As Boolean = False) As Boolean
    Call EnsureCache

    BloqueoEliminar = EliminarInterno(grhNumber, tipo, persistir)
End Function

Public Function BloqueoPertenece(ByVal grhNumber As Long, _
                                 ByVal tipo As EBloqueoTipo) As Boolean
    Call EnsureCache

    Dim tipoKey As String
    tipoKey = CStr(tipo)

    If BloqueoPorTipo.Exists(tipoKey) Then
        BloqueoPertenece = BloqueoPorTipo(tipoKey).Exists(CStr(grhNumber))
    End If
End Function

Public Function BloqueoListAsArray(ByVal tipo As EBloqueoTipo) As Long()
    Call EnsureCache

    Dim arr() As Long
    Dim tipoKey As String
    tipoKey = CStr(tipo)

    If BloqueoPorTipo.Exists(tipoKey) Then
        Dim dictTipo As Object
        Set dictTipo = BloqueoPorTipo(tipoKey)

        If dictTipo.Count > 0 Then
            Dim keys() As Variant
            Dim i As Long

            keys = dictTipo.Keys
            ReDim arr(0 To dictTipo.Count - 1)

            For i = 0 To dictTipo.Count - 1
                arr(i) = CLng(keys(i))
            Next i

            Call QuickSortLong(arr, LBound(arr), UBound(arr))
        End If
    End If

    BloqueoListAsArray = arr
End Function

Public Function BloqueoDescripcion(ByVal grhNumber As Long) As String
    Call EnsureCache

    If grhNumber < 1 Then Exit Function

    Dim grhKey As String
    grhKey = CStr(grhNumber)

    If Not BloqueoPorGrh.Exists(grhKey) Then Exit Function

    Dim dictTipos As Object
    Set dictTipos = BloqueoPorGrh(grhKey)

    If dictTipos.Count = 0 Then Exit Function

    Dim keys() As Variant
    Dim textos() As String
    Dim i As Long

    keys = dictTipos.Keys
    ReDim textos(0 To dictTipos.Count - 1)

    For i = 0 To dictTipos.Count - 1
        textos(i) = BloqueoTipoTexto(CLng(keys(i)))
    Next i

    BloqueoDescripcion = Join(textos, ", ")
End Function

Private Sub EnsureCache()
    If BloqueoPorTipo Is Nothing Then
        Call BloqueoCache_Reload
    End If
End Sub

Private Function AgregarInterno(ByVal grhNumber As Long, _
                                ByVal tipo As EBloqueoTipo, _
                                ByVal persistir As Boolean) As Boolean
    If grhNumber < 1 Then Exit Function

    Dim tipoKey As String
    tipoKey = CStr(tipo)

    If BloqueoPorTipo Is Nothing Then Set BloqueoPorTipo = CreateObject("Scripting.Dictionary")
    If BloqueoPorGrh Is Nothing Then Set BloqueoPorGrh = CreateObject("Scripting.Dictionary")

    If Not BloqueoPorTipo.Exists(tipoKey) Then
        Set BloqueoPorTipo(tipoKey) = CreateObject("Scripting.Dictionary")
    End If

    Dim grhKey As String
    grhKey = CStr(grhNumber)

    If BloqueoPorTipo(tipoKey).Exists(grhKey) Then Exit Function

    BloqueoPorTipo(tipoKey).Add grhKey, True

    If Not BloqueoPorGrh.Exists(grhKey) Then
        Set BloqueoPorGrh(grhKey) = CreateObject("Scripting.Dictionary")
    End If

    BloqueoPorGrh(grhKey)(tipoKey) = True

    If persistir Then
        Call EscribirTipo(tipo)
    End If

    AgregarInterno = True
End Function

Private Function EliminarInterno(ByVal grhNumber As Long, _
                                 ByVal tipo As EBloqueoTipo, _
                                 ByVal persistir As Boolean) As Boolean
    If grhNumber < 1 Then Exit Function

    If BloqueoPorTipo Is Nothing Then Exit Function
    If BloqueoPorGrh Is Nothing Then Exit Function

    Dim tipoKey As String
    tipoKey = CStr(tipo)

    If Not BloqueoPorTipo.Exists(tipoKey) Then Exit Function

    Dim dictTipo As Object
    Set dictTipo = BloqueoPorTipo(tipoKey)

    Dim grhKey As String
    grhKey = CStr(grhNumber)

    If Not dictTipo.Exists(grhKey) Then Exit Function

    dictTipo.Remove grhKey

    If dictTipo.Count = 0 Then
        BloqueoPorTipo.Remove tipoKey
    End If

    If BloqueoPorGrh.Exists(grhKey) Then
        Dim dictGrh As Object
        Set dictGrh = BloqueoPorGrh(grhKey)

        If dictGrh.Exists(tipoKey) Then
            dictGrh.Remove tipoKey
        End If

        If dictGrh.Count = 0 Then
            BloqueoPorGrh.Remove grhKey
        End If
    End If

    If persistir Then
        Call EscribirTipo(tipo)
    End If

    EliminarInterno = True
End Function

Private Sub CargarTipoDesdeArchivo(ByVal tipo As EBloqueoTipo)
    Dim valores As Object
    Set valores = LeerBloqueosDesdeArchivo(tipo)

    Dim tipoKey As String
    tipoKey = CStr(tipo)

    If BloqueoPorTipo Is Nothing Then Set BloqueoPorTipo = CreateObject("Scripting.Dictionary")
    If BloqueoPorGrh Is Nothing Then Set BloqueoPorGrh = CreateObject("Scripting.Dictionary")

    If Not BloqueoPorTipo.Exists(tipoKey) Then
        Set BloqueoPorTipo(tipoKey) = CreateObject("Scripting.Dictionary")
    Else
        BloqueoPorTipo(tipoKey).RemoveAll
    End If

    Dim clave As Variant
    For Each clave In valores.Keys
        Call AgregarInterno(CLng(clave), tipo, False)
    Next clave
End Sub

Private Function LeerBloqueosDesdeArchivo(ByVal tipo As EBloqueoTipo) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim ruta As String
    ruta = ObtenerRutaArchivoTipo(tipo)

    If LenB(ruta) = 0 Then
        Set LeerBloqueosDesdeArchivo = dict
        Exit Function
    End If

    Dim buffer As String
    buffer = Space$(16384)

    Dim longitud As Long
    longitud = GetPrivateProfileString(BLOQUEO_SECTION, BLOQUEO_KEY, "", buffer, Len(buffer), ruta)

    If longitud <= 0 Then
        Set LeerBloqueosDesdeArchivo = dict
        Exit Function
    End If

    Dim contenido As String
    contenido = Left$(buffer, longitud)

    Dim partes() As String
    partes = Split(contenido, ",")

    Dim i As Long
    Dim valor As Long

    For i = LBound(partes) To UBound(partes)
        If IsNumeric(Trim$(partes(i))) Then
            valor = CLng(Trim$(partes(i)))
            dict(CStr(valor)) = True
        End If
    Next i

    Set LeerBloqueosDesdeArchivo = dict
End Function

Private Function ObtenerRutaArchivoTipo(ByVal tipo As EBloqueoTipo) As String
    Dim nombreArchivo As String

    Select Case tipo
        Case BloqueoTipoSimple
            nombreArchivo = "BloqEnXY.ini"
        Case BloqueoTipoDoble
            nombreArchivo = "BloqGrafXY.ini"
        Case BloqueoTipoTriple
            nombreArchivo = "BloqEnXYEspeciales.ini"
        Case BloqueoTipoArbolMover
            nombreArchivo = "BloqArbolMoverXY.ini"
        Case BloqueoTipoParticula
            nombreArchivo = "BloqParticulas.ini"
        Case Else
            nombreArchivo = ""
    End Select

    If LenB(nombreArchivo) = 0 Then Exit Function

    Dim rutaPrimaria As String
    rutaPrimaria = App.Path & "\" & nombreArchivo

    If Dir$(rutaPrimaria, vbNormal) <> "" Or Dir$(rutaPrimaria, vbArchive) <> "" Then
        ObtenerRutaArchivoTipo = rutaPrimaria
        Exit Function
    End If

    Dim rutaAlternativa As String
    rutaAlternativa = App.Path & "\..\AO20WEReyarB\" & nombreArchivo

    If Dir$(rutaAlternativa, vbNormal) <> "" Or Dir$(rutaAlternativa, vbArchive) <> "" Then
        ObtenerRutaArchivoTipo = rutaAlternativa
        Exit Function
    End If

    ObtenerRutaArchivoTipo = rutaPrimaria
End Function

Private Sub EscribirTipo(ByVal tipo As EBloqueoTipo)
    Dim ruta As String
    ruta = ObtenerRutaArchivoTipo(tipo)

    If LenB(ruta) = 0 Then Exit Sub

    Dim tipoKey As String
    tipoKey = CStr(tipo)

    Dim dictTipo As Object
    If BloqueoPorTipo.Exists(tipoKey) Then
        Set dictTipo = BloqueoPorTipo(tipoKey)
    Else
        Set dictTipo = CreateObject("Scripting.Dictionary")
    End If

    If dictTipo.Count = 0 Then
        Call writeprivateprofilestring(BLOQUEO_SECTION, BLOQUEO_KEY, vbNullString, ruta)
        Exit Sub
    End If

    Dim keys() As Variant
    Dim arr() As Long
    Dim i As Long

    keys = dictTipo.Keys
    ReDim arr(0 To dictTipo.Count - 1)

    For i = 0 To dictTipo.Count - 1
        arr(i) = CLng(keys(i))
    Next i

    Call QuickSortLong(arr, LBound(arr), UBound(arr))

    Dim contenido As String
    contenido = JoinLongArray(arr, ",")

    Call writeprivateprofilestring(BLOQUEO_SECTION, BLOQUEO_KEY, contenido, ruta)
End Sub

Private Function BloqueoTipoTexto(ByVal tipo As EBloqueoTipo) As String
    Select Case tipo
        Case BloqueoTipoSimple
            BloqueoTipoTexto = "Bloqueo simple (X, Y)"
        Case BloqueoTipoDoble
            BloqueoTipoTexto = "Bloqueo doble (X, Y) + (X, Y+1)"
        Case BloqueoTipoTriple
            BloqueoTipoTexto = "Bloqueo triple (X-1, X, X+1)"
        Case BloqueoTipoArbolMover
            BloqueoTipoTexto = "Bloqueo para mover rbol"
        Case BloqueoTipoParticula
            BloqueoTipoTexto = "Bloqueos con partculas"
        Case Else
            BloqueoTipoTexto = "Bloqueo desconocido"
    End Select
End Function

Private Function JoinLongArray(ByRef arr() As Long, ByVal separador As String) As String
    On Error GoTo JoinLongArray_Err

    Dim inferior As Long
    Dim superior As Long
    Dim i As Long

    inferior = LBound(arr)
    superior = UBound(arr)

    If superior < inferior Then Exit Function

    JoinLongArray = CStr(arr(inferior))

    For i = inferior + 1 To superior
        JoinLongArray = JoinLongArray & separador & CStr(arr(i))
    Next i

    Exit Function
JoinLongArray_Err:
    JoinLongArray = ""
End Function

Private Sub QuickSortLong(ByRef arr() As Long, ByVal first As Long, ByVal last As Long)
    Dim i As Long
    Dim j As Long
    Dim pivot As Long
    Dim temp As Long

    i = first
    j = last
    pivot = arr((first + last) \ 2)

    Do While i <= j
        Do While arr(i) < pivot
            i = i + 1
        Loop

        Do While arr(j) > pivot
            j = j - 1
        Loop

        If i <= j Then
            temp = arr(i)
            arr(i) = arr(j)
            arr(j) = temp
            i = i + 1
            j = j - 1
        End If
    Loop

    If first < j Then Call QuickSortLong(arr, first, j)
    If i < last Then Call QuickSortLong(arr, i, last)
End Sub
