Attribute VB_Name = "Module2"
Option Explicit
'--------------------------------------------
'Autor: Leandro Ascierto
'Web: www.leandroascierto.com.ar
'Date: 01/11/2009
'--------------------------------------------
Public Sub Engine_Convert_List(rgb_list() As Long, Long_Color As Long)
    On Error GoTo Engine_Convert_List_Err
    ' / Author: Dunkansdk
    ' / Note: Convierte en array's los D3DColorArgb
    rgb_list(0) = Long_Color
    rgb_list(1) = rgb_list(0)
    rgb_list(2) = rgb_list(0)
    rgb_list(3) = rgb_list(0)
    Exit Sub
Engine_Convert_List_Err:
    Call RegistrarError(Err.Number, Err.Description, "Module2.Engine_Convert_List", Erl)

    Resume Next

End Sub

Public Sub Engine_Draw_Box(ByVal X As Integer, _
                           ByVal y As Integer, _
                           ByVal Width As Integer, _
                           ByVal Height As Integer, _
                           color As Long)
    On Error GoTo Engine_Draw_Box_Err
    ' / Author: Ezequiel Juárez (Standelf)
    ' / Note: Extract to Blisse AO, modified by Dunkansdk
    Dim b_Rect           As RECT
    Dim b_Color(0 To 3)  As Long
    Dim b_Vertex(0 To 3) As TLVERTEX

    With b_Rect
        .Bottom = y + Height
        .Left = X
        .Right = X + Width
        .Top = y

    End With

    Engine_Convert_List b_Color(), color
    Geometry_Create_Box b_Vertex(), b_Rect, b_Rect, b_Color(), 0, 0
    D3DDevice.SetTexture 0, Nothing
    D3DDevice.DrawPrimitiveUP D3DPT_TRIANGLESTRIP, 2, b_Vertex(0), Len(b_Vertex(0))
    Exit Sub
Engine_Draw_Box_Err:
    Call RegistrarError(Err.Number, Err.Description, "Module2.Engine_Draw_Box", Erl)

    Resume Next

End Sub

Public Sub Geometry_Create_Box(ByRef verts() As TLVERTEX, _
                               ByRef dest As RECT, _
                               ByRef src As RECT, _
                               ByRef rgb_list() As Long, _
                               Optional ByRef Textures_Width As Long, _
                               Optional ByRef Textures_Height As Long)
    On Error GoTo Geometry_Create_Box_Err
    ' / Author: Dunkansdk
    ' * v0      * v1
    ' |        /|
    ' |      /  |
    ' |    /    |
    ' |  /      |
    ' |/        |
    ' * v2      * v3
    Dim x_Cor As Single
    Dim y_Cor As Single
    ' * - - - - - - - Vertice 0 -
    x_Cor = dest.Left
    y_Cor = dest.Bottom
    '0 - Bottom left vertex
    If Textures_Width Or Textures_Height Then
        verts(0) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(0), 0, src.Left / Textures_Width + 0.001, (src.Bottom) / Textures_Height)
    Else
        verts(0) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(0), 0, 0, 0)

    End If

    ' * - - - - - - - Vertice 0 -
    ' * - - - - - - - Vertice 1 -
    x_Cor = dest.Left
    y_Cor = dest.Top
    '1 - Top left vertex
    If Textures_Width Or Textures_Height Then
        verts(1) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(1), 0, src.Left / Textures_Width + 0.001, src.Top / Textures_Height + 0.001)
    Else
        verts(1) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(1), 0, 0, 1)

    End If

    ' * - - - - - - - Vertice 1 -
    ' * - - - - - - - Vertice 2 -
    x_Cor = dest.Right
    y_Cor = dest.Bottom
    '2 - Bottom right vertex
    If Textures_Width Or Textures_Height Then
        verts(2) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(2), 0, (src.Right) / Textures_Width, (src.Bottom) / Textures_Height)
    Else
        verts(2) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(2), 0, 1, 0)

    End If

    ' * - - - - - - - Vertice 2 -
    ' * - - - - - - - Vertice 3 -
    x_Cor = dest.Right
    y_Cor = dest.Top
    '3 - Top right vertex
    If Textures_Width Or Textures_Height Then
        verts(3) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(3), 0, (src.Right) / Textures_Width, src.Top / Textures_Height + 0.001)
    Else
        verts(3) = CreateVertex(x_Cor, y_Cor, 0, 1, rgb_list(3), 0, 1, 1)

    End If

    ' * - - - - - - - Vertice 3 -
    Exit Sub
Geometry_Create_Box_Err:
    Call RegistrarError(Err.Number, Err.Description, "Module2.Geometry_Create_Box", Erl)

    Resume Next

End Sub

Public Function CreateVertex(ByVal X As Single, _
                             ByVal y As Single, _
                             ByVal Z As Single, _
                             ByVal rhw As Single, _
                             ByVal color As Long, _
                             ByVal Specular As Long, _
                             tu As Single, _
                             ByVal tv As Single) As TLVERTEX
    On Error GoTo CreateVertex_Err
    ' / Author: Aaron Perkins
    ' / Last Modify Date: 10/07/2002
    CreateVertex.X = X
    CreateVertex.y = y
    CreateVertex.Z = Z
    CreateVertex.rhw = rhw
    CreateVertex.color = color
    CreateVertex.Specular = Specular
    CreateVertex.tu = tu
    CreateVertex.tv = tv
    Exit Function
CreateVertex_Err:
    Call RegistrarError(Err.Number, Err.Description, "Module2.CreateVertex", Erl)

    Resume Next

End Function
