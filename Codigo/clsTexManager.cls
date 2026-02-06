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
Const GRH_MEMORY_RELEASE_THRESHOLD As Double = 0.7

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

Public Function GetTexture(ByVal FileName As Integer, ByRef textwidth As Long, ByRef textheight As Long) As Direct3DTexture8

        On Error GoTo GetTexture_Err

100     If FileName = 0 Then
102         Debug.Print "0 GRH ATMPT TO BE LOADED"
            Exit Function

        End If

        Dim i As Long

        ' Search the index on the list
104     With TexList(FileName Mod HASH_TABLE_SIZE)

106         For i = 1 To .surfaceCount

108             If .SurfaceEntry(i).FileName = FileName Then
110                 .SurfaceEntry(i).UltimoAcceso = GetTickCount
112                 textwidth = .SurfaceEntry(i).texture_width
114                 textheight = .SurfaceEntry(i).texture_height
116                 Set GetTexture = .SurfaceEntry(i).texture
                    Exit Function

                End If

118         Next i

        End With

        'Not in memory, load it!
120     Set GetTexture = CrearGrafico(FileName, textwidth, textheight)
        Exit Function
GetTexture_Err:
122     Call RegistrarError(Err.Number, Err.Description, "clsTexManager.GetTexture", Erl)

124     Resume Next

End Function

Public Function Init(ByRef D3D8 As D3DX8, ByRef d3d_device As Direct3DDevice8, ByVal MaxMemory As Long) As Boolean

        '**************************************************************
        'Author: Juan Martín Sotuyo Dodero
        'Last Modify Date: 5/04/2005
        '
        '**************************************************************
        On Error GoTo Init_Err

100     mCantidadGraficos = 0
        'Seteamos el objeto
102     Set mD3D = D3D8
104     Set device = d3d_device
106     mFreeMemoryBytes = MaxMemory
108     Init = True
        Exit Function
Init_Err:
110     Call RegistrarError(Err.Number, Err.Description, "clsTexManager.Init", Erl)

112     Resume Next

End Function

Public Sub MostrarHUDTexturas()

        Dim totalMemoria As Currency

        Dim usoActual    As Currency

        Dim porcentaje   As Double

        Dim texto        As String

100     totalMemoria = 512@ * 1024@ * 1024@ ' 512 MB
102     usoActual = CalcularUsoMemoria()
104     porcentaje = (usoActual / totalMemoria) * 100
106     texto = "Texturas activas: " & ContarTexturas() & vbCrLf & "Memoria : " & Format$(usoActual / 1024 / 1024, "0.00") & " MB (" & Format$(porcentaje, "0.0") & "%)"

108     With FrmMain.lblHUD
110         .Caption = texto

            ' Cambiar color según el uso de memoria
112         Select Case porcentaje

                Case Is < 70
114                 .ForeColor = RGB(0, 128, 0)     ' Verde oscuro clásico

116             Case Is < 90
118                 .ForeColor = vbYellow

120             Case Else
122                 .ForeColor = vbRed

            End Select

        End With

End Sub

Private Function ContarTexturas() As Long

        Dim i As Long

100     For i = 0 To HASH_TABLE_SIZE - 1
102         ContarTexturas = ContarTexturas + TexList(i).surfaceCount
104     Next i

End Function

' Sub mejorado: CrearGrafico - Con manejo progresivo de memoria
Private Function CrearGrafico(ByVal Archivo As Integer, ByRef texwidth As Long, ByRef textheight As Long) As Direct3DTexture8

        On Error GoTo ErrHandler

        Dim surface_desc As D3DSURFACE_DESC

        Dim texture_info As D3DXIMAGE_INFO

        Dim Index        As Integer

        Dim PathToFile   As String

        Dim bytArr()     As Byte

        Dim intento      As Integer

        Dim memoriaAntes As Currency, memoriaMax As Currency

100     Index = Archivo Mod HASH_TABLE_SIZE
108         Do While .surfaceCount >= 1000 Or CalcularUsoMemoria() >= memoriaMax * GRH_MEMORY_RELEASE_THRESHOLD
102     memoriaMax = 512@ * 1024@ * 1024@ ' 512 MB en bytes
104     Call MostrarHUDTexturas

106     With TexList(Index)

            ' Si ya hay muchas texturas, empezar a liberar desde el inicio
108         Do While .surfaceCount >= 1000 Or CalcularUsoMemoria() >= memoriaMax * 0.8

110             If Not RemoveLRU Then Exit Function
            Loop
112         .surfaceCount = .surfaceCount + 1
114         ReDim Preserve .SurfaceEntry(1 To .surfaceCount) As SURFACE_ENTRY_DYN

116         With .SurfaceEntry(.surfaceCount)
118             .FileName = Archivo
120             .UltimoAcceso = GetTickCount
                #If Compresion = 1 Then

122                 If Not Extract_File_EX(Graphics, App.Path & "\..\Recursos\OUTPUT\", LTrim(str(Archivo)) & ".png", bytArr) Then
124                     Err.Description = "¡No se puede cargar el archivo comprimido #" & Archivo & "!"
126                     GoTo ErrHandler

                    End If

128                 For intento = 1 To 10

                        On Error Resume Next

130                     Set .texture = mD3D.CreateTextureFromFileInMemoryEx(device, bytArr(0), UBound(bytArr) + 1, D3DX_DEFAULT, D3DX_DEFAULT, 1, 0, D3DFMT_A8R8G8B8, _
                                D3DPOOL_MANAGED, D3DX_FILTER_NONE, D3DX_FILTER_NONE, &HFF000000, texture_info, ByVal 0)

132                     If Err.Number = 0 And Not .texture Is Nothing Then Exit For
134                     Err.Clear: Call RemoveLRU: DoEvents
136                 Next intento

                #Else
138                 PathToFile = App.Path & "\..\Recursos\Graficos\" & LTrim(str(Archivo)) & ".png"

140                 If Not FileExist(PathToFile, vbArchive) Then
142                     Err.Description = "¡No se puede cargar el archivo #" & Archivo & "!"
144                     GoTo ErrHandler

                    End If

146                 If FileLen(PathToFile) = 0 Then
148                     Err.Description = "¡El archivo está vacío: " & PathToFile & "!"
150                     GoTo ErrHandler

                    End If

152                 For intento = 1 To 10

                        On Error Resume Next

154                     Set .texture = mD3D.CreateTextureFromFileEx(device, PathToFile, D3DX_DEFAULT, D3DX_DEFAULT, 1, 0, D3DFMT_A8R8G8B8, D3DPOOL_MANAGED, D3DX_FILTER_NONE, _
                                D3DX_FILTER_NONE, &HFF000000, texture_info, ByVal 0)

156                     If Err.Number = 0 And Not .texture Is Nothing Then Exit For
158                     Err.Clear: Call RemoveLRU: DoEvents
160                 Next intento

                #End If

162             If .texture Is Nothing Then
164                 Err.Description = "No se pudo crear la textura tras liberar memoria."
166                 GoTo ErrHandler

                End If

168             .texture.GetLevelDesc 0, surface_desc
170             .texture_width = texture_info.Width
172             .texture_height = texture_info.Height
174             .Size = CCur(surface_desc.Size)
176             texwidth = .texture_width
178             textheight = .texture_height
180             Set CrearGrafico = .texture

            End With

        End With

        Exit Function
ErrHandler:
182     Debug.Print "ERROR EN CrearGrafico >> Archivo #" & Archivo & ": " & Err.Description
184     texwidth = 0
186     textheight = 0
188     Set CrearGrafico = Nothing

End Function

' Devuelve cuántos bytes se están usando en texturas actualmente
Private Function CalcularUsoMemoria() As Currency

        Dim i As Long, j As Long, total As Currency

100     For i = 0 To HASH_TABLE_SIZE - 1

102         With TexList(i)

104             For j = 1 To .surfaceCount
106                 total = total + .SurfaceEntry(j).Size
108             Next j

            End With

110     Next i

112     CalcularUsoMemoria = total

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

100     LRUtime = GetTickCount
102     RemoveLRU = False ' Por defecto

        'Buscar textura menos usada
104     For i = 0 To HASH_TABLE_SIZE - 1

106         With TexList(i)

108             If .surfaceCount = 0 Then GoTo ContinueFor

110             For j = 1 To .surfaceCount

112                 If LRUtime > .SurfaceEntry(j).UltimoAcceso Then
114                     LRUi = i
116                     LRUj = j
118                     LRUtime = .SurfaceEntry(j).UltimoAcceso

                    End If

120             Next j

            End With

ContinueFor:
122     Next i

124     Debug.Print "Removida textura: index=" & LRUi & ", entrada=" & LRUj

        ' Si no se encontró nada válido
126     If TexList(LRUi).surfaceCount = 0 Or LRUj = 0 Then
128         Debug.Print "No se encontró ninguna textura para liberar (RemoveLRU)"
            Exit Function

        End If

        ' Validar si la textura existe
130     If TexList(LRUi).SurfaceEntry(LRUj).texture Is Nothing Then Exit Function
        ' Obtener tamaño y liberar
132     TexList(LRUi).SurfaceEntry(LRUj).texture.GetLevelDesc 0, surface_desc
134     Set TexList(LRUi).SurfaceEntry(LRUj).texture = Nothing
136     TexList(LRUi).SurfaceEntry(LRUj).FileName = 0

        ' Reacomodar la lista
138     With TexList(LRUi)

140         For j = LRUj To .surfaceCount - 1
142             .SurfaceEntry(j) = .SurfaceEntry(j + 1)
144         Next j

146         .surfaceCount = .surfaceCount - 1

148         If .surfaceCount > 0 Then
150             ReDim Preserve .SurfaceEntry(1 To .surfaceCount) As SURFACE_ENTRY_DYN
            Else
152             Erase .SurfaceEntry

            End If

        End With

        ' Actualizar memoria disponible
154     mFreeMemoryBytes = mFreeMemoryBytes + CCur(surface_desc.Size)
156     RemoveLRU = True
        Exit Function
RemoveLRU_Err:
158     Call RegistrarError(Err.Number, Err.Description, "clsTexManager.RemoveLRU", Erl)

160     Resume Next

End Function
