VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsTexManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Const HASH_TABLE_SIZE As Long = 337

Private Type SURFACE_ENTRY_DYN
    FileName As Integer
    UltimoAcceso As Long
    texture As Direct3DTexture8
    Size As Long
    texture_width As Integer
    texture_height As Integer

End Type

Private Type HashNode
    surfaceCount As Integer
    SurfaceEntry() As SURFACE_ENTRY_DYN

End Type

Private TexList(HASH_TABLE_SIZE - 1) As HashNode
Private mD3D                         As D3DX8
Private device                       As Direct3DDevice8
Private mMaxEntries                  As Integer
Private mCantidadGraficos            As Integer
Private mFreeMemoryBytes             As Currency
Private Declare Function GetTickCount Lib "kernel32" () As Long

Private Sub Class_Terminate()
    '**************************************************************
    'Author: Juan Martín Sotuyo Dodero
    'Last Modify Date: 5/04/2005
    '
    '**************************************************************
    On Error GoTo Class_Terminate_Err
    Dim i As Long
    Dim j As Long

    'Destroy every surface in memory
    For i = 0 To HASH_TABLE_SIZE - 1

        With TexList(i)

            For j = 1 To .surfaceCount
                Set .SurfaceEntry(j).texture = Nothing
            Next j

            'Destroy the arrays
            Erase .SurfaceEntry

        End With

    Next i

    Exit Sub
Class_Terminate_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsTexManager.Class_Terminate", Erl)

    Resume Next

End Sub

Public Function GetTexture(ByVal FileName As Integer, _
                           ByRef textwidth As Long, _
                           ByRef textheight As Long) As Direct3DTexture8
    On Error GoTo GetTexture_Err
    If FileName = 0 Then
        Debug.Print "0 GRH ATMPT TO BE LOADED"
        Exit Function

    End If

    Dim i As Long

    ' Search the index on the list
    With TexList(FileName Mod HASH_TABLE_SIZE)

        For i = 1 To .surfaceCount
            If .SurfaceEntry(i).FileName = FileName Then
                .SurfaceEntry(i).UltimoAcceso = GetTickCount
                textwidth = .SurfaceEntry(i).texture_width
                textheight = .SurfaceEntry(i).texture_height
                Set GetTexture = .SurfaceEntry(i).texture
                Exit Function

            End If

        Next i

    End With

    'Not in memory, load it!
    Set GetTexture = CrearGrafico(FileName, textwidth, textheight)
    Exit Function
GetTexture_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsTexManager.GetTexture", Erl)

    Resume Next

End Function

Public Function Init(ByRef D3D8 As D3DX8, _
                     ByRef d3d_device As Direct3DDevice8, _
                     ByVal MaxMemory As Long) As Boolean
    '**************************************************************
    'Author: Juan Martín Sotuyo Dodero
    'Last Modify Date: 5/04/2005
    '
    '**************************************************************
    On Error GoTo Init_Err
    mCantidadGraficos = 0
    'Seteamos el objeto
    Set mD3D = D3D8
    Set device = d3d_device
    mFreeMemoryBytes = MaxMemory
    Init = True
    Exit Function
Init_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsTexManager.Init", Erl)

    Resume Next

End Function

Public Sub MostrarHUDTexturas()
    Dim totalMemoria As Currency
    Dim usoActual    As Currency
    Dim porcentaje   As Double
    Dim texto        As String
    totalMemoria = 512@ * 1024@ * 1024@ ' 512 MB
    usoActual = CalcularUsoMemoria()
    porcentaje = (usoActual / totalMemoria) * 100
    texto = "Texturas activas: " & ContarTexturas() & vbCrLf & _
       "Memoria : " & Format$(usoActual / 1024 / 1024, "0.00") & " MB (" & _
       Format$(porcentaje, "0.0") & "%)"

    With FrmMain.lblHUD
        .Caption = texto

        ' Cambiar color según el uso de memoria
        Select Case porcentaje

            Case Is < 70
                .ForeColor = RGB(0, 128, 0)     ' Verde oscuro clásico

            Case Is < 90
                .ForeColor = vbYellow

            Case Else
                .ForeColor = vbRed

        End Select

    End With

End Sub

Private Function ContarTexturas() As Long
    Dim i As Long

    For i = 0 To HASH_TABLE_SIZE - 1
        ContarTexturas = ContarTexturas + TexList(i).surfaceCount
    Next i

End Function

' Sub mejorado: CrearGrafico - Con manejo progresivo de memoria
Private Function CrearGrafico(ByVal Archivo As Integer, _
                              ByRef texwidth As Long, _
                              ByRef textheight As Long) As Direct3DTexture8
    On Error GoTo ErrHandler
    Dim surface_desc As D3DSURFACE_DESC
    Dim texture_info As D3DXIMAGE_INFO
    Dim Index        As Integer
    Dim PathToFile   As String
    Dim bytArr()     As Byte
    Dim intento      As Integer
    Dim memoriaAntes As Currency, memoriaMax As Currency
    Index = Archivo Mod HASH_TABLE_SIZE
    ' Valor de memoria máxima permitida (ajustable a 512 MB en Currency)
    memoriaMax = 512@ * 1024@ * 1024@ ' 512 MB en bytes
    Call MostrarHUDTexturas

    With TexList(Index)

        ' Si ya hay muchas texturas, empezar a liberar desde el inicio
        Do While .surfaceCount >= 1000 Or CalcularUsoMemoria() >= memoriaMax * 0.8
            If Not RemoveLRU Then Exit Function
        Loop
        .surfaceCount = .surfaceCount + 1
        ReDim Preserve .SurfaceEntry(1 To .surfaceCount) As SURFACE_ENTRY_DYN

        With .SurfaceEntry(.surfaceCount)
            .FileName = Archivo
            .UltimoAcceso = GetTickCount
            #If Compresion = 1 Then
                If Not Extract_File_EX(Graphics, App.Path & "\..\Recursos\OUTPUT\", LTrim(str(Archivo)) & ".png", bytArr) Then
                    Err.Description = "¡No se puede cargar el archivo comprimido #" & Archivo & "!"
                    GoTo ErrHandler

                End If

                For intento = 1 To 10
                    On Error Resume Next
                    Set .texture = mD3D.CreateTextureFromFileInMemoryEx(device, bytArr(0), UBound(bytArr) + 1, _
                       D3DX_DEFAULT, D3DX_DEFAULT, 1, 0, D3DFMT_A8R8G8B8, D3DPOOL_MANAGED, _
                       D3DX_FILTER_NONE, D3DX_FILTER_NONE, &HFF000000, texture_info, ByVal 0)
                    If Err.Number = 0 And Not .texture Is Nothing Then Exit For
                    Err.Clear: Call RemoveLRU: DoEvents
                Next intento

            #Else
                PathToFile = App.Path & "\..\Recursos\Graficos\" & LTrim(str(Archivo)) & ".png"
                If Not FileExist(PathToFile, vbArchive) Then
                    Err.Description = "¡No se puede cargar el archivo #" & Archivo & "!"
                    GoTo ErrHandler

                End If

                If FileLen(PathToFile) = 0 Then
                    Err.Description = "¡El archivo está vacío: " & PathToFile & "!"
                    GoTo ErrHandler

                End If

                For intento = 1 To 10
                    On Error Resume Next
                    Set .texture = mD3D.CreateTextureFromFileEx(device, PathToFile, D3DX_DEFAULT, D3DX_DEFAULT, 1, 0, _
                       D3DFMT_A8R8G8B8, D3DPOOL_MANAGED, D3DX_FILTER_NONE, D3DX_FILTER_NONE, _
                       &HFF000000, texture_info, ByVal 0)
                    If Err.Number = 0 And Not .texture Is Nothing Then Exit For
                    Err.Clear: Call RemoveLRU: DoEvents
                Next intento

            #End If
            If .texture Is Nothing Then
                Err.Description = "No se pudo crear la textura tras liberar memoria."
                GoTo ErrHandler

            End If

            .texture.GetLevelDesc 0, surface_desc
            .texture_width = texture_info.Width
            .texture_height = texture_info.Height
            .Size = CCur(surface_desc.Size)
            texwidth = .texture_width
            textheight = .texture_height
            Set CrearGrafico = .texture

        End With

    End With

    Exit Function
ErrHandler:
    Debug.Print "ERROR EN CrearGrafico >> Archivo #" & Archivo & ": " & Err.Description
    texwidth = 0
    textheight = 0
    Set CrearGrafico = Nothing

End Function

' Devuelve cuántos bytes se están usando en texturas actualmente
Private Function CalcularUsoMemoria() As Currency
    Dim i As Long, j As Long, total As Currency

    For i = 0 To HASH_TABLE_SIZE - 1

        With TexList(i)

            For j = 1 To .surfaceCount
                total = total + .SurfaceEntry(j).Size
            Next j

        End With

    Next i

    CalcularUsoMemoria = total

End Function

Private Function RemoveLRU() As Boolean
    '**************************************************************
    'Author: Juan Martín Sotuyo Dodero
    'Last Modify Date: 3/06/2006
    'Removes the Least Recently Used surface to make some room for new ones
    '**************************************************************
    On Error GoTo RemoveLRU_Err
    Dim LRUi         As Long
    Dim LRUj         As Long
    Dim LRUtime      As Long
    Dim i            As Long
    Dim j            As Long
    Dim surface_desc As D3DSURFACE_DESC
    LRUtime = GetTickCount
    RemoveLRU = False ' Por defecto

    'Buscar textura menos usada
    For i = 0 To HASH_TABLE_SIZE - 1

        With TexList(i)
            If .surfaceCount = 0 Then GoTo ContinueFor

            For j = 1 To .surfaceCount
                If LRUtime > .SurfaceEntry(j).UltimoAcceso Then
                    LRUi = i
                    LRUj = j
                    LRUtime = .SurfaceEntry(j).UltimoAcceso

                End If

            Next j

        End With

ContinueFor:
    Next i

    Debug.Print "Removida textura: index=" & LRUi & ", entrada=" & LRUj
    ' Si no se encontró nada válido
    If TexList(LRUi).surfaceCount = 0 Or LRUj = 0 Then
        Debug.Print "No se encontró ninguna textura para liberar (RemoveLRU)"
        Exit Function

    End If

    ' Validar si la textura existe
    If TexList(LRUi).SurfaceEntry(LRUj).texture Is Nothing Then Exit Function
    ' Obtener tamaño y liberar
    TexList(LRUi).SurfaceEntry(LRUj).texture.GetLevelDesc 0, surface_desc
    Set TexList(LRUi).SurfaceEntry(LRUj).texture = Nothing
    TexList(LRUi).SurfaceEntry(LRUj).FileName = 0

    ' Reacomodar la lista
    With TexList(LRUi)

        For j = LRUj To .surfaceCount - 1
            .SurfaceEntry(j) = .SurfaceEntry(j + 1)
        Next j

        .surfaceCount = .surfaceCount - 1
        If .surfaceCount > 0 Then
            ReDim Preserve .SurfaceEntry(1 To .surfaceCount) As SURFACE_ENTRY_DYN
        Else
            Erase .SurfaceEntry

        End If

    End With

    ' Actualizar memoria disponible
    mFreeMemoryBytes = mFreeMemoryBytes + CCur(surface_desc.Size)
    RemoveLRU = True
    Exit Function
RemoveLRU_Err:
    Call RegistrarError(Err.Number, Err.Description, "clsTexManager.RemoveLRU", Erl)

    Resume Next

End Function
