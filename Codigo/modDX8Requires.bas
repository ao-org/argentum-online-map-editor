Attribute VB_Name = "modDX8Requires"
Option Explicit

Public vertList(3) As TLVERTEX

Public SurfaceDB   As clsTexManager

Public Type D3D8Textures

    texture As Direct3DTexture8
    texwidth As Long
    texheight As Long

End Type

Public dX        As DirectX8

Public D3D       As Direct3D8

Public D3DDevice As Direct3DDevice8

Public D3DX      As D3DX8

Public Type TLVERTEX

    X As Single
    y As Single
    Z As Single
    rhw As Single
    color As Long
    Specular As Long
    tu As Single
    tv As Single

End Type

Public Type TLVERTEX2

    X As Single
    y As Single
    Z As Single
    rhw As Single
    color As Long
    Specular As Long
    tu1 As Single
    tv1 As Single
    tu2 As Single
    tv2 As Single

End Type

Public Const PI   As Single = 3.14159265358979

Public base_light As Long

Public day_r_old  As Byte

Public day_g_old  As Byte

Public day_b_old  As Byte

Type luzxhora

    r As Long
    g As Long
    b As Long

End Type

Public luz_dia(0 To 24) As luzxhora '¬¬ la hora 24 dura 1 minuto entre las 24 y las 0

'JOJOJO
Public engine           As New clsDX8Engine
'JOJOJO

'To get free bytes in drive
Private Declare Function GetDiskFreeSpace _
                Lib "kernel32" _
                Alias "GetDiskFreeSpaceExA" (ByVal lpRootPathName As String, _
                                             FreeBytesToCaller As Currency, _
                                             BytesTotal As Currency, _
                                             FreeBytesTotal As Currency) As Long

'To get free bytes in RAM

Private pUdtMemStatus As MEMORYSTATUS

Private Type MEMORYSTATUS

    dwLength As Long
    dwMemoryLoad As Long
    dwTotalPhys As Long
    dwAvailPhys As Long
    dwTotalPageFile As Long
    dwAvailPageFile As Long
    dwTotalVirtual As Long
    dwAvailVirtual As Long

End Type

Private Declare Sub GlobalMemoryStatus Lib "kernel32" (lpBuffer As MEMORYSTATUS)

Public Function General_Bytes_To_Megabytes(Bytes As Double) As Double
    
        On Error GoTo General_Bytes_To_Megabytes_Err
    
        Dim dblAns As Double

100     dblAns = (Bytes / 1024) / 1024
102     General_Bytes_To_Megabytes = Format(dblAns, "###,###,##0.00")
    
        Exit Function

General_Bytes_To_Megabytes_Err:
104     Call RegistrarError(Err.Number, Err.Description, "modDX8Requires.General_Bytes_To_Megabytes", Erl)

106     Resume Next
    
End Function

Public Function General_Get_Free_Ram() As Double
        'Return Value in Megabytes
    
        On Error GoTo General_Get_Free_Ram_Err
    
        Dim dblAns As Double

100     GlobalMemoryStatus pUdtMemStatus
102     dblAns = pUdtMemStatus.dwAvailPhys
104     General_Get_Free_Ram = General_Bytes_To_Megabytes(dblAns)
    
        Exit Function

General_Get_Free_Ram_Err:
106     Call RegistrarError(Err.Number, Err.Description, "modDX8Requires.General_Get_Free_Ram", Erl)

108     Resume Next
    
End Function

Public Function General_Get_Free_Ram_Bytes() As Long
    
        On Error GoTo General_Get_Free_Ram_Bytes_Err
    
100     GlobalMemoryStatus pUdtMemStatus
102     General_Get_Free_Ram_Bytes = pUdtMemStatus.dwAvailPhys
    
        Exit Function

General_Get_Free_Ram_Bytes_Err:
104     Call RegistrarError(Err.Number, Err.Description, "modDX8Requires.General_Get_Free_Ram_Bytes", Erl)

106     Resume Next
    
End Function

Public Function ARGB(ByVal r As Long, _
                     ByVal g As Long, _
                     ByVal b As Long, _
                     ByVal A As Long) As Long
    
        On Error GoTo ARGB_Err
        
        Dim c As Long
        
100     If A > 127 Then
102         A = A - 128
104         c = A * 2 ^ 24 Or &H80000000
106         c = c Or r * 2 ^ 16
108         c = c Or g * 2 ^ 8
110         c = c Or b
        Else
112         c = A * 2 ^ 24
114         c = c Or r * 2 ^ 16
116         c = c Or g * 2 ^ 8
118         c = c Or b

        End If
    
120     ARGB = c
    
        Exit Function

ARGB_Err:
122     Call RegistrarError(Err.Number, Err.Description, "modDX8Requires.ARGB", Erl)

124     Resume Next
    
End Function

