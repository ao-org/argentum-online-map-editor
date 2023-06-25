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

Private mFreeMemoryBytes             As Long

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

Public Function Init(ByRef D3D8 As D3DX8, _
                     ByRef d3d_device As Direct3DDevice8, _
                     ByVal MaxMemory As Long) As Boolean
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

Private Function CrearGrafico(ByVal Archivo As Integer, _
                              ByRef texwidth As Long, _
                              ByRef textheight As Long) As Direct3DTexture8

        '**************************************************************
        'Author: Juan Martín Sotuyo Dodero
        'menduz was here
        '
        '**************************************************************
        On Error GoTo ErrHandler

        Dim surface_desc As D3DSURFACE_DESC

        Dim texture_info As D3DXIMAGE_INFO

        Dim Index        As Integer

        Dim DirArchico   As String

        Dim bytArr()     As Byte
    
100     Index = Archivo Mod HASH_TABLE_SIZE

102     With TexList(Index)
104         .surfaceCount = .surfaceCount + 1
106         ReDim Preserve .SurfaceEntry(1 To .surfaceCount) As SURFACE_ENTRY_DYN

108         With .SurfaceEntry(.surfaceCount)
                'Nombre
110             .FileName = Archivo
            
                'Ultimo acceso
112             .UltimoAcceso = GetTickCount
            
                '  Dim demora As Long
                '  Dim demoraok As Long
                ' demora = GetTickCount
    
                #If Compresion = 1 Then

114                 If Not Extract_File_EX(Graphics, App.Path & "\..\Recursos\OUTPUT\", LTrim(str(Archivo)) & ".png", bytArr) Then
116                     Err.Description = "¡No se puede cargar el bmp numero" & Archivo & "!"
118                     Call AddtoRichTextBox(FrmMain.RichTextBox1, Err.Description, 255, 255, 255, False, True, False)
                        Exit Function

                    End If
        
                    'demoraok = GetTickCount - demora
                    'Debug.Print "Extract_File_EX Demoro: " & demoraok
        
                    'DirArchico = Windows_Temp_Dir & LTrim(str(Archivo)) & ".png"
        
120                 Set .texture = mD3D.CreateTextureFromFileInMemoryEx(device, bytArr(0), UBound(bytArr) + 1, D3DX_DEFAULT, D3DX_DEFAULT, 1, 0, D3DFMT_A8R8G8B8, D3DPOOL_MANAGED, D3DX_FILTER_NONE, D3DX_FILTER_NONE, &HFF000000, texture_info, ByVal 0)
                #Else

                    Dim PathToFile As String

122                 PathToFile = App.Path & "\..\Recursos\Graficos\" & LTrim(str(Archivo)) & ".png"
        
124                 If Not FileExist(PathToFile, vbArchive) Then
126                     Err.Description = "¡No se puede cargar el bmp numero" & Archivo & "!"
128                     Call AddtoRichTextBox(FrmMain.RichTextBox1, Err.Description, 255, 255, 255, False, True, False)
                        Exit Function

                    End If

130                 Set .texture = mD3D.CreateTextureFromFileEx(device, PathToFile, D3DX_DEFAULT, D3DX_DEFAULT, 1, 0, D3DFMT_A8R8G8B8, D3DPOOL_MANAGED, D3DX_FILTER_NONE, D3DX_FILTER_NONE, &HFF000000, texture_info, ByVal 0)
                #End If
                
132             .texture.GetLevelDesc 0, surface_desc
134             .texture_width = texture_info.Width
136             .texture_height = texture_info.Height
138             .Size = surface_desc.Size
140             texwidth = .texture_width
142             textheight = .texture_height
            
144             Set CrearGrafico = .texture

                ' mFreeMemoryBytes = mFreeMemoryBytes - surface_desc.size
            End With

        End With

        'Debug.Print mFreeMemoryBytes / 1024 / 1024; " MB LIBRES"
    
        'REVISAR Sacamos todo lo que es borrar de la memoria, total ya las pcs evolucionaron..
        '  Do While mFreeMemoryBytes < 0
        '    If Not RemoveLRU() Then
        '        Exit Do
        '     End If
        '  Loop

        Exit Function

ErrHandler:
146     Debug.Print "ERROR EN GRHLOAD>" & Archivo & ".png"

End Function

Private Function RemoveLRU() As Boolean
        '**************************************************************
        'Author: Juan Mart?n Sotuyo Dodero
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
    
        'Check out through the whole list for the least recently used
102     For i = 0 To HASH_TABLE_SIZE - 1

104         With TexList(i)

106             For j = 1 To .surfaceCount

108                 If LRUtime > .SurfaceEntry(j).UltimoAcceso Then
110                     LRUi = i
112                     LRUj = j
114                     LRUtime = .SurfaceEntry(j).UltimoAcceso

                    End If

116             Next j

            End With

118     Next i
    
        'Retrieve the surface desc
120     Call TexList(LRUi).SurfaceEntry(LRUj).texture.GetLevelDesc(0, surface_desc)
    
        'Remove it
122     Set TexList(LRUi).SurfaceEntry(LRUj).texture = Nothing
124     TexList(LRUi).SurfaceEntry(LRUj).FileName = 0
    
        'Move back the list (if necessary)
126     If LRUj Then
128         RemoveLRU = True
        
130         With TexList(LRUi)

132             For j = LRUj To .surfaceCount - 1
134                 .SurfaceEntry(j) = .SurfaceEntry(j + 1)
136             Next j
            
138             .surfaceCount = .surfaceCount - 1

140             If .surfaceCount Then
142                 ReDim Preserve .SurfaceEntry(1 To .surfaceCount) As SURFACE_ENTRY_DYN
                Else
144                 Erase .SurfaceEntry

                End If

            End With

        End If
    
        'Update the used bytes
146     mFreeMemoryBytes = mFreeMemoryBytes + surface_desc.Size
    
        Exit Function

RemoveLRU_Err:
148     Call RegistrarError(Err.Number, Err.Description, "clsTexManager.RemoveLRU", Erl)

150     Resume Next
    
End Function

