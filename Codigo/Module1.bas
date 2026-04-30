Attribute VB_Name = "Module1"
Option Explicit

'MOTOR DX8 POR LADDER
Public AlphaTecho As Boolean

Public TriggerBox As Byte

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public Declare Function SetPixel Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, ByVal y As Long, ByVal crColor As Long) As Long

Public Function General_Field_Read(ByVal field_pos As Long, ByVal Text As String, ByVal delimiter As String) As String

        '*****************************************************************
        'Author: Juan Martín Sotuyo Dodero
        'Last Modify Date: 11/15/2004
        'Gets a field from a delimited string
        '*****************************************************************
        On Error GoTo General_Field_Read_Err

        Dim i          As Long

        Dim LastPos    As Long

        Dim CurrentPos As Long

100     LastPos = 0
102     CurrentPos = 0

104     For i = 1 To field_pos
106         LastPos = CurrentPos
108         CurrentPos = InStr(LastPos + 1, Text, delimiter, vbBinaryCompare)
110     Next i

112     If CurrentPos = 0 Then
114         General_Field_Read = mid$(Text, LastPos + 1, Len(Text) - LastPos)
        Else
116         General_Field_Read = mid$(Text, LastPos + 1, CurrentPos - LastPos - 1)

        End If

        Exit Function
General_Field_Read_Err:
118     Call RegistrarError(Err.Number, Err.Description, "Module1.General_Field_Read", Erl)

120     Resume Next

End Function

Public Sub DibujarMiniMapa()

100     If Working Then Exit Sub

        Dim map_x   As Long, map_y As Long

        Dim termine As Boolean

        Dim mimapa  As String

        On Error Resume Next

        '102     Debug.Print FrmMain.MapPest(4).Caption
102     mimapa = FrmMain.MapPest(4).Caption & ".bmp"
        '106     Debug.Print FrmMain.MiniMap.image
        '108     Debug.Print FrmMain.MiniMap.Picture
        '110     Debug.Print mimapa
104     FrmMain.MiniMap.Picture = LoadPicture(App.Path & "\Recursos\minimapas\" & mimapa)

106     For map_y = 1 To 100
108         For map_x = 1 To 100

                '
                '            If MMiniMap_capa1 Then
                '                If MapData(map_x, map_y).Graphic(1).grhindex > 0 Then
                '                    SetPixel FrmMain.MiniMap.hdc, map_x - 1, map_y - 1, GrhData(MapData(map_x, map_y).Graphic(1).grhindex).MiniMap_color
                '
                '                End If
                '
                '            End If
                '
                '            If MMiniMap_capa2 Then
                '                If MapData(map_x, map_y).Graphic(2).grhindex > 0 Then
                '                    SetPixel FrmMain.MiniMap.hdc, map_x - 1, map_y - 1, GrhData(MapData(map_x, map_y).Graphic(2).grhindex).MiniMap_color
                '
                '                End If
                '
                '            End If
                '
                '            If MMiniMap_capa3 Then
                '                If MapData(map_x, map_y).Graphic(3).grhindex > 0 Then
                '                    SetPixel FrmMain.MiniMap.hdc, map_x - 1, map_y - 1, GrhData(MapData(map_x, map_y).Graphic(3).grhindex).MiniMap_color
                '
                '                End If
                '
                '            End If
                '
                '            If MMiniMap_capa4 Then
                '                If MapData(map_x, map_y).Graphic(4).grhindex > 0 Then
                '                    SetPixel FrmMain.MiniMap.hdc, map_x - 1, map_y - 1, GrhData(MapData(map_x, map_y).Graphic(4).grhindex).MiniMap_color
                '
                '                End If
                '
                '            End If
                '
110             If MMiniMap_Npcs Then
112                 If MapData(map_x, map_y).npcIndex > 0 Then
114                     SetPixel FrmMain.MiniMap.hdc, map_x - 1, map_y - 1, vbYellow

                    End If

                End If

116             If MMiniMap_objetos Then
118                 If MapData(map_x, map_y).OBJInfo.objindex > 0 Then
120                     SetPixel FrmMain.MiniMap.hdc, map_x - 1, map_y - 1, GrhData(MapData(map_x, map_y).ObjGrh.grhindex).MiniMap_color

                    End If

                End If

122             If MMiniMap_Bloqueos Then
124                 If MapData(map_x, map_y).Blocked > 0 Then
126                     SetPixel FrmMain.MiniMap.hdc, map_x - 1, map_y - 1, vbRed

                    End If

                End If

128             If MMiniMap_particulas Then
130                 If MapData(map_x, map_y).particle_Index > 0 Then
132                     SetPixel FrmMain.MiniMap.hdc, map_x - 1, map_y - 1, vbWhite

                    End If

                End If

                '
                '            If MMiniMap_Nombre Then
                '                FrmMain.MiniMap.CurrentX = 30
                '                FrmMain.MiniMap.CurrentY = 26
                '                FrmMain.MiniMap.Print FrmMain.MapPest(4).Caption
                '
                '            End If
                '
134         Next map_x
136     Next map_y

138     FrmMain.MiniMap.Refresh
140     DibujarMiniMapaParaMAPA

End Sub

Public Function General_Field_Count(ByVal Text As String, ByVal delimiter As Byte) As Long

        On Error GoTo General_Field_Count_Err

        '*****************************************************************
        'Author: Aaron Perkins
        'Last Modify Date: 10/07/2002
        'Count the number of fields in a delimited string
        '*****************************************************************
        'If string is empty there aren't any fields
100     If Len(Text) = 0 Then
            Exit Function

        End If

        Dim i        As Long

        Dim FieldNum As Long

102     FieldNum = 0

104     For i = 1 To Len(Text)

106         If delimiter = CByte(Asc(mid$(Text, i, 1))) Then
108             FieldNum = FieldNum + 1

            End If

110     Next i

112     General_Field_Count = FieldNum + 1
        Exit Function
General_Field_Count_Err:
114     Call RegistrarError(Err.Number, Err.Description, "Module1.General_Field_Count", Erl)

116     Resume Next

End Function

Public Function General_Particle_Create(ByVal ParticulaInd As Long, ByVal X As Integer, ByVal y As Integer, Optional ByVal particle_life As Long = 0) As Long

        On Error GoTo General_Particle_Create_Err

100     If ParticulaInd <= 0 Then Exit Function

        Dim rgb_list(0 To 3) As Long

102     rgb_list(0) = RGB(StreamData(ParticulaInd).colortint(0).r, StreamData(ParticulaInd).colortint(0).g, StreamData(ParticulaInd).colortint(0).b)
104     rgb_list(1) = RGB(StreamData(ParticulaInd).colortint(1).r, StreamData(ParticulaInd).colortint(1).g, StreamData(ParticulaInd).colortint(1).b)
106     rgb_list(2) = RGB(StreamData(ParticulaInd).colortint(2).r, StreamData(ParticulaInd).colortint(2).g, StreamData(ParticulaInd).colortint(2).b)
108     rgb_list(3) = RGB(StreamData(ParticulaInd).colortint(3).r, StreamData(ParticulaInd).colortint(3).g, StreamData(ParticulaInd).colortint(3).b)
110     General_Particle_Create = engine.Particle_Group_Create(X, y, StreamData(ParticulaInd).grh_list, rgb_list(), StreamData(ParticulaInd).NumOfParticles, ParticulaInd, StreamData( _
                ParticulaInd).AlphaBlend, IIf(particle_life = 0, StreamData(ParticulaInd).life_counter, particle_life), StreamData(ParticulaInd).speed, , StreamData( _
                ParticulaInd).X1, StreamData(ParticulaInd).Y1, StreamData(ParticulaInd).angle, StreamData(ParticulaInd).vecx1, StreamData(ParticulaInd).vecx2, StreamData( _
                ParticulaInd).vecy1, StreamData(ParticulaInd).vecy2, StreamData(ParticulaInd).life1, StreamData(ParticulaInd).life2, StreamData(ParticulaInd).friction, StreamData( _
                ParticulaInd).spin_speedL, StreamData(ParticulaInd).gravity, StreamData(ParticulaInd).grav_strength, StreamData(ParticulaInd).bounce_strength, StreamData( _
                ParticulaInd).X2, StreamData(ParticulaInd).Y2, StreamData(ParticulaInd).XMove, StreamData(ParticulaInd).move_x1, StreamData(ParticulaInd).move_x2, StreamData( _
                ParticulaInd).move_y1, StreamData(ParticulaInd).move_y2, StreamData(ParticulaInd).YMove, StreamData(ParticulaInd).spin_speedH, StreamData(ParticulaInd).spin, _
                StreamData(ParticulaInd).grh_resize, StreamData(ParticulaInd).grh_resizex, StreamData(ParticulaInd).grh_resizey)
        Exit Function
General_Particle_Create_Err:
112     Call RegistrarError(Err.Number, Err.Description, "Module1.General_Particle_Create", Erl)

114     Resume Next

End Function

Public Sub CargarParticulasBinary()

        '*************************************
        'Coded by OneZero (onezero_ss@hotmail.com)
        'Last Modified: 6/4/03
        'Loads the Particles.ini file to the ComboBox
        'Edited by Juan Martín Sotuyo Dodero to add speed and life
        '*************************************
        On Error GoTo CargarParticulasBinary_Err

        Dim loopc      As Long

        Dim i          As Long

        Dim GrhListing As String

        Dim TempSet    As String

        Dim ColorSet   As Long

        Dim temp       As Integer

        Dim handle     As Integer

        'Open files
100     handle = FreeFile()

        Dim StreamFile As String

        #If Compresion = 1 Then

102         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT\", "particles.ind", Windows_Temp_Dir, False) Then
104             Err.Description = "¡No se puede cargar el archivo de particles.ind!"
106             MsgBox Err.Description

            End If

108         StreamFile = Windows_Temp_Dir & "particles.ind"
        #Else
110         StreamFile = App.Path & "\..\Recursos\init\particles.ind"
        #End If

        Dim n As Integer

112     n = FreeFile()
114     Open StreamFile For Binary Access Read As #n
        'num de cabezas
116     Get #n, , ParticulasTotales
118     ReDim StreamData(1 To ParticulasTotales) As Stream

        'fill StreamData array with info from Particles.ini
120     For loopc = 1 To ParticulasTotales
122         Get #n, , StreamData(loopc)
124         FrmMain.ListaParticulas.AddItem StreamData(loopc).Name & " - #" & loopc
126     Next loopc

128     Close #n
        Exit Sub
130     ParticulasTotales = Val(General_Var_Get(StreamFile, "INIT", "Total"))

        'resize StreamData array
        'fill StreamData array with info from Particles.ini
132     For loopc = 1 To ParticulasTotales
134         temp = General_Var_Get(StreamFile, Val(loopc), "resize")
136         StreamData(loopc).grh_resize = IIf((temp = -1), True, False)
138         StreamData(loopc).grh_resizex = General_Var_Get(StreamFile, Val(loopc), "rx")
140         StreamData(loopc).grh_resizey = General_Var_Get(StreamFile, Val(loopc), "ry")
142         StreamData(loopc).NumGrhs = General_Var_Get(StreamFile, Val(loopc), "NumGrhs")
144         ReDim StreamData(loopc).grh_list(1 To StreamData(loopc).NumGrhs)
146         GrhListing = General_Var_Get(StreamFile, Val(loopc), "Grh_List")

148         For i = 1 To StreamData(loopc).NumGrhs
150             StreamData(loopc).grh_list(i) = General_Field_Read(str(i), GrhListing, ",")
152         Next i

154         StreamData(loopc).grh_list(i - 1) = StreamData(loopc).grh_list(i - 1)

156         For ColorSet = 1 To 4
158             TempSet = General_Var_Get(StreamFile, Val(loopc), "ColorSet" & ColorSet)
160             StreamData(loopc).colortint(ColorSet - 1).r = General_Field_Read(1, TempSet, ",")
162             StreamData(loopc).colortint(ColorSet - 1).g = General_Field_Read(2, TempSet, ",")
164             StreamData(loopc).colortint(ColorSet - 1).b = General_Field_Read(3, TempSet, ",")
166         Next ColorSet

168         FrmMain.ListaParticulas.AddItem StreamData(loopc).Name & " - #" & loopc
170     Next loopc

        #If Compresion = 1 Then
172         Delete_File Windows_Temp_Dir & "particles.ini"
        #End If
        Exit Sub
CargarParticulasBinary_Err:
174     Call RegistrarError(Err.Number, Err.Description, "Module1.CargarParticulasBinary", Erl)

176     Resume Next

End Sub

Public Sub CargarParticulas()

        '*************************************
        'Coded by OneZero (onezero_ss@hotmail.com)
        'Last Modified: 6/4/03
        'Loads the Particles.ini file to the ComboBox
        'Edited by Juan Martín Sotuyo Dodero to add speed and life
        '*************************************
        On Error GoTo CargarParticulas_Err

        Dim loopc      As Long

        Dim i          As Long

        Dim GrhListing As String

        Dim TempSet    As String

        Dim ColorSet   As Long

        Dim temp       As Integer

        Dim StreamFile As String

        #If Compresion = 1 Then

100         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT\", "particles.ini", Windows_Temp_Dir, False) Then
102             Err.Description = "¡No se puede cargar el archivo de particles.ini!"
104             MsgBox Err.Description

            End If

106         StreamFile = Windows_Temp_Dir & "particles.ini"
        #Else
108         StreamFile = App.Path & "\..\Recursos\init\particles.ini"
        #End If
110     ParticulasTotales = Val(General_Var_Get(StreamFile, "INIT", "Total"))
        'resize StreamData array
112     ReDim StreamData(1 To ParticulasTotales) As Stream

        'fill StreamData array with info from Particles.ini
114     For loopc = 1 To ParticulasTotales
116         StreamData(loopc).Name = General_Var_Get(StreamFile, Val(loopc), "Name")
118         StreamData(loopc).NumOfParticles = General_Var_Get(StreamFile, Val(loopc), "NumOfParticles")
120         StreamData(loopc).X1 = General_Var_Get(StreamFile, Val(loopc), "X1")
122         StreamData(loopc).Y1 = General_Var_Get(StreamFile, Val(loopc), "Y1")
124         StreamData(loopc).X2 = General_Var_Get(StreamFile, Val(loopc), "X2")
126         StreamData(loopc).Y2 = General_Var_Get(StreamFile, Val(loopc), "Y2")
128         StreamData(loopc).angle = General_Var_Get(StreamFile, Val(loopc), "Angle")
130         StreamData(loopc).vecx1 = General_Var_Get(StreamFile, Val(loopc), "VecX1")
132         StreamData(loopc).vecx2 = General_Var_Get(StreamFile, Val(loopc), "VecX2")
134         StreamData(loopc).vecy1 = General_Var_Get(StreamFile, Val(loopc), "VecY1")
136         StreamData(loopc).vecy2 = General_Var_Get(StreamFile, Val(loopc), "VecY2")
138         StreamData(loopc).life1 = General_Var_Get(StreamFile, Val(loopc), "Life1")
140         StreamData(loopc).life2 = General_Var_Get(StreamFile, Val(loopc), "Life2")
142         StreamData(loopc).friction = General_Var_Get(StreamFile, Val(loopc), "Friction")
144         StreamData(loopc).spin = General_Var_Get(StreamFile, Val(loopc), "Spin")
146         StreamData(loopc).spin_speedL = General_Var_Get(StreamFile, Val(loopc), "Spin_SpeedL")
148         StreamData(loopc).spin_speedH = General_Var_Get(StreamFile, Val(loopc), "Spin_SpeedH")
150         StreamData(loopc).AlphaBlend = General_Var_Get(StreamFile, Val(loopc), "AlphaBlend")
152         StreamData(loopc).gravity = General_Var_Get(StreamFile, Val(loopc), "Gravity")
154         StreamData(loopc).grav_strength = General_Var_Get(StreamFile, Val(loopc), "Grav_Strength")
156         StreamData(loopc).bounce_strength = General_Var_Get(StreamFile, Val(loopc), "Bounce_Strength")
158         StreamData(loopc).XMove = General_Var_Get(StreamFile, Val(loopc), "XMove")
160         StreamData(loopc).YMove = General_Var_Get(StreamFile, Val(loopc), "YMove")
162         StreamData(loopc).move_x1 = General_Var_Get(StreamFile, Val(loopc), "move_x1")
164         StreamData(loopc).move_x2 = General_Var_Get(StreamFile, Val(loopc), "move_x2")
166         StreamData(loopc).move_y1 = General_Var_Get(StreamFile, Val(loopc), "move_y1")
168         StreamData(loopc).move_y2 = General_Var_Get(StreamFile, Val(loopc), "move_y2")
170         StreamData(loopc).life_counter = General_Var_Get(StreamFile, Val(loopc), "life_counter")
172         StreamData(loopc).speed = Val(General_Var_Get(StreamFile, Val(loopc), "Speed"))
174         temp = General_Var_Get(StreamFile, Val(loopc), "resize")
176         StreamData(loopc).grh_resize = IIf((temp = -1), True, False)
178         StreamData(loopc).grh_resizex = General_Var_Get(StreamFile, Val(loopc), "rx")
180         StreamData(loopc).grh_resizey = General_Var_Get(StreamFile, Val(loopc), "ry")
182         StreamData(loopc).NumGrhs = General_Var_Get(StreamFile, Val(loopc), "NumGrhs")
184         ReDim StreamData(loopc).grh_list(1 To StreamData(loopc).NumGrhs)
186         GrhListing = General_Var_Get(StreamFile, Val(loopc), "Grh_List")

188         For i = 1 To StreamData(loopc).NumGrhs
190             StreamData(loopc).grh_list(i) = General_Field_Read(str(i), GrhListing, ",")
192         Next i

194         StreamData(loopc).grh_list(i - 1) = StreamData(loopc).grh_list(i - 1)

196         For ColorSet = 1 To 4
198             TempSet = General_Var_Get(StreamFile, Val(loopc), "ColorSet" & ColorSet)
200             StreamData(loopc).colortint(ColorSet - 1).r = General_Field_Read(1, TempSet, ",")
202             StreamData(loopc).colortint(ColorSet - 1).g = General_Field_Read(2, TempSet, ",")
204             StreamData(loopc).colortint(ColorSet - 1).b = General_Field_Read(3, TempSet, ",")
206         Next ColorSet

208         FrmMain.ListaParticulas.AddItem StreamData(loopc).Name & " - #" & loopc
210     Next loopc

        #If Compresion = 1 Then
212         Delete_File Windows_Temp_Dir & "particles.ini"
        #End If
        Exit Sub
CargarParticulas_Err:
214     Call RegistrarError(Err.Number, Err.Description, "Module1.CargarParticulas", Erl)

216     Resume Next

End Sub

Public Sub DibujarMiniMapaParaMAPA()

    '    Dim map_x   As Long, map_y As Long
    '    Dim termine As Boolean
    '
    '    On Error Resume Next
    '
    '    Dim offx As Byte
    '    Dim offy As Byte
    '
    '    offx = 13
    '    FrmMain.MiniMapas2.AutoSize = True
    '
    '    FrmMain.MiniMapas2.BackColor = vbBlack
    '    For map_y = 7 To 94
    '        For map_x = 13 To 89
    '
    '            If MMiniMap_capa1 Then
    '                If MapData(map_x, map_y).Graphic(1).grhindex > 0 Then
    '                    SetPixel FrmMain.MiniMapas2.hdc, map_x - offx, map_y - 8, GrhData(MapData(map_x, map_y).Graphic(1).grhindex).MiniMap_color
    '
    '                End If
    '
    '            End If
    '
    '            If MMiniMap_capa2 Then
    '                If MapData(map_x, map_y).Graphic(2).grhindex > 0 Then
    '                    SetPixel FrmMain.MiniMapas2.hdc, map_x - offx, map_y - 8, GrhData(MapData(map_x, map_y).Graphic(2).grhindex).MiniMap_color
    '
    '                End If
    '
    '            End If
    '
    '            If MMiniMap_capa3 Then
    '                If MapData(map_x, map_y).Graphic(3).grhindex > 0 Then
    '                    SetPixel FrmMain.MiniMapas2.hdc, map_x - offx, map_y - 8, GrhData(MapData(map_x, map_y).Graphic(3).grhindex).MiniMap_color
    '
    '                End If
    '
    '            End If
    '
    '            If MMiniMap_capa4 Then
    '                If MapData(map_x, map_y).Graphic(4).grhindex > 0 Then
    '                    SetPixel FrmMain.MiniMapas2.hdc, map_x - offx, map_y - 8, GrhData(MapData(map_x, map_y).Graphic(4).grhindex).MiniMap_color
    '
    '                End If
    '
    '            End If
    '
    '            If MMiniMap_Npcs Then
    '                If MapData(map_x, map_y).NPCIndex > 0 Then
    '                    SetPixel FrmMain.MiniMapas2.hdc, map_x - offx, map_y - 8, vbYellow
    '
    '                End If
    '
    '            End If
    '
    '            If MMiniMap_objetos Then
    '                If MapData(map_x, map_y).OBJInfo.objindex > 0 Then
    '                    SetPixel FrmMain.MiniMapas2.hdc, map_x - offx, map_y - 8, GrhData(ObjData(MapData(map_x, map_y).OBJInfo.objindex).grhindex).MiniMap_color
    '
    '                End If
    '
    '            End If
    '
    '            If MMiniMap_Bloqueos Then
    '                If MapData(map_x, map_y).Blocked > 0 Then
    '                    SetPixel FrmMain.MiniMapas2.hdc, map_x - offx, map_y - 8, vbRed
    '
    '                End If
    '
    '            End If
    '
    '            If MMiniMap_particulas Then
    '                If MapData(map_x, map_y).particle_Index > 0 Then
    '                    SetPixel FrmMain.MiniMapas2.hdc, map_x - offx, map_y - 8, vbWhite
    '
    '                End If
    '
    '            End If
    '
    '            If MMiniMap_Nombre Then
    '                FrmMain.MiniMapas2.CurrentX = 20
    '                FrmMain.MiniMapas2.CurrentY = 36
    '                FrmMain.MiniMapas2.Print FrmMain.MapPest(4).Caption
    '
    '            End If
    '
    '        Next map_x
    '    Next map_y
    '    FrmMain.MiniMapas2.AutoSize = True
    '
    '    FrmMain.MiniMapas2.Refresh
End Sub

Public Sub ConvertirTodosLosMapas()

100     If Not PythonDisponible() Then

            Dim r As VbMsgBoxResult

102         r = MsgBox("? Python no está instalado o no está en el PATH. ¿Deseás abrir el sitio oficial para descargarlo?", vbYesNo + vbQuestion, "Instalar Python")

104         If r = vbYes Then
106             Shell "cmd /c start https://www.python.org/downloads/", vbNormalFocus
108             MsgBox "Descargá e instalá Python, y luego volvé a ejecutar esta acción.", vbInformation

            End If

            Exit Sub

        End If

110     If Not ScriptExiste() Then
112         MsgBox "?? El script 'convertir_mapas.py' no se encuentra en la carpeta del programa.", vbExclamation
            Exit Sub

        End If

114     If Not PillowDisponible() Then

            Dim respuesta As VbMsgBoxResult

116         respuesta = MsgBox("?? El módulo 'Pillow' de Python no está instalado. ¿Deseás instalarlo ahora?", vbYesNo + vbQuestion, "Instalar Pillow")

118         If respuesta = vbYes Then
120             InstalarPillow

122             If Not PillowDisponible() Then
124                 MsgBox "? Falló la instalación de Pillow. Intentá hacerlo manualmente con: pip install pillow", vbCritical
                    Exit Sub

                End If

            Else
126             MsgBox "? El proceso no puede continuar sin Pillow.", vbExclamation
                Exit Sub

            End If

        End If

        ' === Ejecutar script para todo el rango 1 a 750 ===
        Dim cmd As String

128     cmd = "python """ & App.Path & "\convertir_mapas.py"" 1 750"
130     Shell cmd, vbNormalFocus

End Sub

' === Verifica si Python está en el PATH correctamente ===
Public Function PythonDisponible() As Boolean

        Dim objShell  As Object

        Dim resultado As Integer

        Dim tempFile  As String

100     tempFile = Environ("TEMP") & "\pycheck.txt"

        On Error Resume Next

102     Set objShell = CreateObject("WScript.Shell")
104     resultado = objShell.Run("cmd /c python --version > """ & tempFile & """", 0, True)

        On Error GoTo 0

106     If Dir(tempFile) <> "" Then

            Dim f         As Integer

            Dim contenido As String

108         f = FreeFile
110         Open tempFile For Input As #f
112         Line Input #f, contenido
114         Close #f
116         Kill tempFile
118         PythonDisponible = (InStr(LCase(contenido), "python") > 0)
        Else
120         PythonDisponible = False

        End If

End Function

' === Verifica si el script convertir_mapas.py está presente ===
Public Function ScriptExiste() As Boolean
100     ScriptExiste = (Dir(App.Path & "\convertir_mapas.py") <> "")

End Function

' === Verifica si Pillow está instalado ===
Public Function PillowDisponible() As Boolean

        Dim objShell As Object

100     Set objShell = CreateObject("WScript.Shell")

        On Error Resume Next

102     objShell.Run "cmd /c python -c ""import PIL""", 0, True
104     PillowDisponible = (Err.Number = 0)

        On Error GoTo 0

End Function

' === Instala Pillow usando pip ===
Public Sub InstalarPillow()

        Dim objShell As Object

100     Set objShell = CreateObject("WScript.Shell")

        On Error Resume Next

102     objShell.Run "cmd /c pip install pillow", 1, True

        On Error GoTo 0

End Sub


Public Sub BuscarReferenciasGrafico(ByVal graphicId As Long)

        Dim q As String
        Dim scriptPath As String
        Dim outPath As String
        Dim cmd As String
        Dim rutaGraficos As String
        Dim rutaNpcs As String
        Dim rutaCuerpos As String
        Dim rutaObj As String
        Dim rutaMapas As String
        Dim statusPath As String
        Dim errPath As String

100     q = Chr$(34)
102     scriptPath = App.Path & "\buscar_referencias_grafico.py"
104     outPath = App.Path & "\grafico_referencias.txt"
105     statusPath = App.Path & "\grafico_referencias.status.txt"
106     errPath = App.Path & "\grafico_referencias.error.txt"

107     If Dir(scriptPath) = "" Then
108         MsgBox "No se encontr el script: " & scriptPath, vbExclamation
            Exit Sub
        End If

110     If Not PythonDisponible() Then
112         MsgBox "Python no est disponible en PATH.", vbExclamation
            Exit Sub
        End If

114     rutaGraficos = ResolverPrimerArchivoExistente(Array( _
            App.Path & "\..\Recurso\init\graficos.ini", _
            App.Path & "\..\Recursos\init\graficos.ini"))

116     rutaNpcs = ResolverPrimerArchivoExistente(Array( _
            App.Path & "\..\Recurso\dat\npcs.dat", _
            App.Path & "\..\Recursos\dat\npcs.dat"))

118     rutaCuerpos = ResolverPrimerArchivoExistente(Array( _
            App.Path & "\..\Recurso\init\cuerpos.dat", _
            App.Path & "\..\Recursos\init\cuerpos.dat", _
            App.Path & "\..\Recurso\dat\cuerpos.dat", _
            App.Path & "\..\Recursos\dat\cuerpos.dat"))

120     rutaObj = ResolverPrimerArchivoExistente(Array( _
            App.Path & "\..\Recurso\dat\obj.dat", _
            App.Path & "\..\Recursos\dat\obj.dat"))

122     rutaMapas = ResolverPrimerCarpetaExistente(Array( _
            App.Path & "\..\Recurso\Mapas", _
            App.Path & "\..\Recursos\Mapas", _
            App.Path & "\..\Recurso\dat\mapas", _
            App.Path & "\..\Recursos\dat\mapas"))

124     If LenB(rutaGraficos) = 0 Or LenB(rutaNpcs) = 0 Or LenB(rutaCuerpos) = 0 Or LenB(rutaObj) = 0 Or LenB(rutaMapas) = 0 Then
126         MsgBox "No se pudieron resolver todas las rutas de datos (Recurso/Recursos, init/dat/mapas).", vbExclamation
            Exit Sub
        End If

cmd = "pythonw " & q & scriptPath & q & " " & CStr(graphicId) & _
              " --graficos " & q & rutaGraficos & q & _
              " --npcs " & q & rutaNpcs & q & _
              " --cuerpos " & q & rutaCuerpos & q & _
              " --obj " & q & rutaObj & q & _
              " --mapas " & q & rutaMapas & q & _
              " --out " & q & outPath & q & _
              " --status " & q & statusPath & q

MsgBox "Procesando bsqueda de referencias. Esto puede tardar unos segundos...", vbInformation, "Buscar grfico"
EjecutarBusquedaGrafico cmd, outPath, statusPath, errPath

End Sub

Private Function ResolverPrimerArchivoExistente(ByVal rutas As Variant) As String
        Dim i As Long

100     For i = LBound(rutas) To UBound(rutas)
102         If Dir(CStr(rutas(i))) <> "" Then
104             ResolverPrimerArchivoExistente = CStr(rutas(i))
106             Exit Function
            End If
108     Next i

End Function

Private Function ResolverPrimerCarpetaExistente(ByVal rutas As Variant) As String
        Dim i As Long

100     For i = LBound(rutas) To UBound(rutas)
102         If Dir(CStr(rutas(i)), vbDirectory) <> "" Then
104             ResolverPrimerCarpetaExistente = CStr(rutas(i))
106             Exit Function
            End If
108     Next i

End Function

Private Sub EjecutarBusquedaGrafico(ByVal cmd As String, ByVal outPath As String, ByVal statusPath As String, ByVal errPath As String)

        Dim wsh As Object
        Dim proc As Object
        Dim exitCode As Long
        Dim resumen As String
        Dim iTick As Long

Set wsh = CreateObject("WScript.Shell")
102     Set proc = wsh.Exec(cmd)

    Do While proc.Status = 0
        If Not proc.StdOut.AtEndOfStream Then proc.StdOut.ReadAll
        If Not proc.StdErr.AtEndOfStream Then proc.StdErr.ReadAll
        ActualizarEstadoConBarra statusPath, iTick
        DoEvents
        Sleep 150
    Loop

    If Not proc.StdOut.AtEndOfStream Then proc.StdOut.ReadAll
    If Not proc.StdErr.AtEndOfStream Then proc.StdErr.ReadAll

    exitCode = proc.ExitCode
    ActualizarEstadoConBarra statusPath, iTick
    FrmMain.StatTxt.Text = "[Buscar grfico] Finalizado"
    FrmMain.Caption = "WorldEditor - [Buscar grfico] Finalizado"

If Dir(outPath) = "" Then
106         MsgBox "El script termin (exit code=" & CStr(exitCode) & ") pero no gener el informe." & vbCrLf & _
                "Revise la consola para ver errores.", vbExclamation, "Buscar grfico"
            Exit Sub
        End If

resumen = LeerResumenBusqueda(outPath)
110     MsgBox "Anlisis finalizado (exit code=" & CStr(exitCode) & ")." & vbCrLf & resumen, vbInformation, "Buscar grfico"
Shell "notepad.exe " & Chr$(34) & outPath & Chr$(34), vbNormalFocus

End Sub

Private Function LeerResumenBusqueda(ByVal outPath As String) As String

        Dim f As Integer
        Dim linea As String

100     On Error GoTo LeerResumenBusqueda_Err
f = FreeFile
104     Open outPath For Input As #f
Do While Not EOF(f)
    Line Input #f, linea
110         If InStr(1, linea, "Resultado:", vbTextCompare) > 0 Then
112             LeerResumenBusqueda = linea
114             Exit Do
            End If
116     Loop
118     Close #f
120     If LenB(LeerResumenBusqueda) = 0 Then LeerResumenBusqueda = "No se encontr lnea de resultado en el informe."
122     Exit Function

LeerResumenBusqueda_Err:
124     LeerResumenBusqueda = "No se pudo leer el resumen del informe."

End Function

Private Sub ActualizarEstadoBusqueda(ByVal statusPath As String)

        Dim estado As String

estado = LeerUltimaLinea(statusPath)
If LenB(estado) = 0 Then Exit Sub

        On Error Resume Next
FrmMain.StatTxt.Text = "[Buscar grfico] " & estado
FrmMain.Caption = "WorldEditor - " & estado
        On Error GoTo 0

End Sub

Private Function LeerUltimaLinea(ByVal filePath As String) As String

        Dim f As Integer
        Dim linea As String

If Dir(filePath) = "" Then Exit Function
f = FreeFile
Open filePath For Input As #f
Do While Not EOF(f)
    Line Input #f, linea
    If LenB(linea) <> 0 Then LeerUltimaLinea = linea
Loop
Close #f

End Function


Private Function LeerResumenError(ByVal errPath As String) As String

        Dim f As Integer
        Dim linea As String

100     On Error GoTo LeerResumenError_Err
102     If Dir(errPath) = "" Then
104         LeerResumenError = "Sin detalle de error (archivo no generado)."
106         Exit Function
        End If

108     f = FreeFile
110     Open errPath For Input As #f
112     Do While Not EOF(f)
114         Line Input #f, linea
116         If LenB(Trim$(linea)) <> 0 Then
118             LeerResumenError = linea
120             Exit Do
            End If
122     Loop
124     Close #f

126     If LenB(LeerResumenError) = 0 Then LeerResumenError = "Sin detalle de error en stderr."
128     Exit Function

LeerResumenError_Err:
130     LeerResumenError = "No se pudo leer el archivo de error."

End Function


Private Sub ActualizarEstadoConBarra(ByVal statusPath As String, ByRef iTick As Long)

        Dim estado As String
        Dim barra As String
        Dim msg As String

100     estado = LeerUltimaLinea(statusPath)
102     barra = ConstruirBarraBusqueda(iTick)
104     If LenB(estado) = 0 Then
106         msg = "[Buscar grfico] Procesando " & barra
            Else
108         msg = "[Buscar grfico] " & estado & " " & barra
            End If

        On Error Resume Next
110     AjustarContrasteStatTxt
112     FrmMain.StatTxt.Text = msg
114     FrmMain.Caption = "WorldEditor - " & msg
116     On Error GoTo 0

End Sub

Private Function ConstruirBarraBusqueda(ByRef iTick As Long) As String

        Dim ancho As Long
        Dim llenos As Long

100     ancho = 20
102     iTick = iTick + 1
104     llenos = (iTick Mod (ancho + 1))
106     ConstruirBarraBusqueda = "[" & String$(llenos, "=") & String$(ancho - llenos, ".") & "]"

End Function


Private Sub AnimarBarraBusqueda(ByRef iTick As Long)

    'Deprecated: se mantiene por compatibilidad.
    Dim dummy As String
    dummy = ConstruirBarraBusqueda(iTick)

End Sub


Private Sub AjustarContrasteStatTxt()

        Dim bg As Long

100     bg = FrmMain.StatTxt.BackColor

        ' Si fondo es oscuro, usar texto claro; si no, texto oscuro.
102     If bg = vbBlack Or bg = &H0& Or bg = &H80000008 Then
104         FrmMain.StatTxt.ForeColor = vbWhite
        Else
106         FrmMain.StatTxt.ForeColor = vbBlack
        End If

End Sub
