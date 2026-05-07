Attribute VB_Name = "modGeneral"
'**************************************************************
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'GNU General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'**************************************************************
''
' modGeneral
'
' @remarks Funciones Generales
' @author unkwown
' @version 0.4.11
' @date 20061015
Option Explicit

Public Type typDevMODE

    dmDeviceName       As String * 32
    dmSpecVersion      As Integer
    dmDriverVersion    As Integer
    dmSize             As Integer
    dmDriverExtra      As Integer
    dmFields           As Long
    dmOrientation      As Integer
    dmPaperSize        As Integer
    dmPaperLength      As Integer
    dmPaperWidth       As Integer
    dmScale            As Integer
    dmCopies           As Integer
    dmDefaultSource    As Integer
    dmPrintQuality     As Integer
    dmColor            As Integer
    dmDuplex           As Integer
    dmYResolution      As Integer
    dmTTOption         As Integer
    dmCollate          As Integer
    dmFormName         As String * 32
    dmUnusedPadding    As Integer
    dmBitsPerPel       As Integer
    dmPelsWidth        As Long
    dmPelsHeight       As Long
    dmDisplayFlags     As Long
    dmDisplayFrequency As Long

End Type

Public Declare Function EnumDisplaySettings Lib "user32" Alias "EnumDisplaySettingsA" (ByVal lpszDeviceName As Long, ByVal iModeNum As Long, lptypDevMode As Any) As Boolean

Public Declare Function ChangeDisplaySettings Lib "user32" Alias "ChangeDisplaySettingsA" (lptypDevMode As Any, ByVal dwFlags As Long) As Long

Public Const CCDEVICENAME = 32

Public Const DM_BITSPERPEL = &H40000

Public Const DM_PELSWIDTH = &H80000

Public Const DM_DISPLAYFREQUENCY = &H400000

Public Const DM_PELSHEIGHT = &H100000

Public Const CDS_UPDATEREGISTRY = &H1

Public Const CDS_TEST = &H4

Public Const DISP_CHANGE_SUCCESSFUL = 0

Public Const DISP_CHANGE_RESTART = 1

Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Const CP_UTF8 As Long = 65001
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long

''
' Convierte texto codificado en UTF-8 a Unicode para visualizarlo correctamente.
''
Public Function Utf8ToUnicode(ByVal Text As String) As String

        On Error GoTo Utf8ToUnicode_Err

100     If LenB(Text) = 0 Then
102         Utf8ToUnicode = Text
            Exit Function

        End If

        Dim byteData() As Byte

        Dim byteCount As Long

        Dim wideCount As Long

        Dim wideData() As Byte

104     byteData = StrConv(Text, vbFromUnicode)
106     byteCount = (UBound(byteData) - LBound(byteData)) + 1

108     wideCount = MultiByteToWideChar(CP_UTF8, 0, VarPtr(byteData(0)), byteCount, 0, 0)

110     If wideCount = 0 Then
112         Utf8ToUnicode = Text
            Exit Function

        End If

114     ReDim wideData((wideCount * 2) - 1)

116     If MultiByteToWideChar(CP_UTF8, 0, VarPtr(byteData(0)), byteCount, VarPtr(wideData(0)), wideCount) = 0 Then
118         Utf8ToUnicode = Text
            Exit Function

        End If

120     Utf8ToUnicode = wideData
        Exit Function
Utf8ToUnicode_Err:

122     Utf8ToUnicode = Text

End Function

''
' Realiza acciones de desplasamiento segun las teclas que hallamos precionado
'
Public Sub CheckKeys()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 01/11/08
        '*************************************************
        On Error GoTo CheckKeys_Err

100     If Working Then Exit Sub
102     If HotKeysAllow = False Then Exit Sub
        If MostrarNpcDesc = True Then Exit Sub
103     If GetKeyState(vbKeyUp) < 0 Then
104         If UserPos.Y < 1 Then Exit Sub ' 15
106         If LegalPos(UserPos.X, UserPos.Y - 1) And WalkMode = True Then
108             If dLastWalk + 100 > GetTickCount Then Exit Sub
110             UserPos.Y = UserPos.Y - 1
112             MoveCharbyPos UserCharIndex, UserPos.X, UserPos.Y
114             dLastWalk = GetTickCount
116         ElseIf WalkMode = False Then
118             UserPos.Y = UserPos.Y - 1

            End If

120         bRefreshRadar = True ' Radar
122         FrmMain.SetFocus
            Exit Sub

        End If

124     If GetKeyState(vbKeyRight) < 0 Then
126         If UserPos.X > XMaxMapSize Then Exit Sub ' 82
128         If LegalPos(UserPos.X + 1, UserPos.Y) And WalkMode = True Then
130             If dLastWalk + 100 > GetTickCount Then Exit Sub
132             UserPos.X = UserPos.X + 1
134             MoveCharbyPos UserCharIndex, UserPos.X, UserPos.Y
136             dLastWalk = GetTickCount
138         ElseIf WalkMode = False Then
140             UserPos.X = UserPos.X + 1

            End If

142         bRefreshRadar = True ' Radar
144         FrmMain.SetFocus
            Exit Sub

        End If

146     If GetKeyState(vbKeyDown) < 0 Then
148         If UserPos.Y > XMaxMapSize Then Exit Sub ' 86
150         If LegalPos(UserPos.X, UserPos.Y + 1) And WalkMode = True Then
152             If dLastWalk + 100 > GetTickCount Then Exit Sub
154             UserPos.Y = UserPos.Y + 1
156             MoveCharbyPos UserCharIndex, UserPos.X, UserPos.Y
158             dLastWalk = GetTickCount
160         ElseIf WalkMode = False Then
162             UserPos.Y = UserPos.Y + 1

            End If

164         bRefreshRadar = True ' Radar
166         FrmMain.SetFocus
            Exit Sub

        End If

168     If GetKeyState(vbKeyLeft) < 0 Then
170         If UserPos.X < 1 Then Exit Sub ' 20
172         If LegalPos(UserPos.X - 1, UserPos.Y) And WalkMode = True Then
174             If dLastWalk + 100 > GetTickCount Then Exit Sub
176             UserPos.X = UserPos.X - 1
178             MoveCharbyPos UserCharIndex, UserPos.X, UserPos.Y
180             dLastWalk = GetTickCount
182         ElseIf WalkMode = False Then
184             UserPos.X = UserPos.X - 1

            End If

186         bRefreshRadar = True ' Radar
188         FrmMain.SetFocus
            Exit Sub

        End If

        Exit Sub
CheckKeys_Err:
190     Call RegistrarError(Err.Number, Err.Description, "modGeneral.CheckKeys", Erl)

192     Resume Next

End Sub

Public Sub AjustarOffsetBodyNPC(ByVal BodyIndex As Integer, ByVal DeltaX As Integer, ByVal DeltaY As Integer, Optional ByVal GuardarEnDisco As Boolean = True)

        On Error GoTo AjustarOffsetBodyNPC_Err

        Dim BodyKey    As String
        Dim ArchivoDat As String

        If BodyIndex <= 0 Or BodyIndex > UBound(BodyData) Then Exit Sub

        If MostrarNpcDesc = True And MostrarNpcDescTieneHead = False And DeltaX <> 0 Then
            FrmMain.StatTxt.Text = "Sin Head: no se modifica HeadOffsetX en cuerpos.dat (HeadOffsetY permitido)"
            Exit Sub
        End If

        BodyData(BodyIndex).HeadOffset.X = BodyData(BodyIndex).HeadOffset.X + DeltaX
        BodyData(BodyIndex).HeadOffset.Y = BodyData(BodyIndex).HeadOffset.Y + DeltaY

        ArchivoDat = ObtenerRutaCuerposDat()
        BodyKey = ObtenerBodySectionKey(ArchivoDat, BodyIndex)

        If GuardarEnDisco Then
            Call WriteVar(ArchivoDat, BodyKey, "HeadOffsetX", CStr(BodyData(BodyIndex).HeadOffset.X))
            Call WriteVar(ArchivoDat, BodyKey, "HeadOffsetY", CStr(BodyData(BodyIndex).HeadOffset.Y))
            Call CargarIndicesDeCuerpos
            FrmMain.StatTxt.Text = "Guardado " & BodyKey & " HeadOffsetX=" & BodyData(BodyIndex).HeadOffset.X & " HeadOffsetY=" & BodyData(BodyIndex).HeadOffset.Y & " (" & ArchivoDat & ")"
        Else
            FrmMain.StatTxt.Text = "Preview " & BodyKey & " HeadOffsetX=" & BodyData(BodyIndex).HeadOffset.X & " HeadOffsetY=" & BodyData(BodyIndex).HeadOffset.Y & " (se guarda al cambiar NPC)"
        End If

        Call ActualizarCharsVisualesPorBody(BodyIndex)
        Call ActualizarPreviewOffsetBody(BodyIndex)
        Exit Sub
AjustarOffsetBodyNPC_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.AjustarOffsetBodyNPC", Erl)

        Resume Next

End Sub

Public Sub AjustarOffsetNpcSeleccionado(ByVal NpcIndex As Integer, ByVal DeltaX As Integer, ByVal DeltaY As Integer)

        On Error GoTo AjustarOffsetNpcSeleccionado_Err

        Dim BodyPrincipal As Integer
        Dim BodyIdle      As Integer
        Dim BodyAtaque1   As Integer

        If NpcIndex <= 0 Or NpcIndex > UBound(NpcData) Then Exit Sub

        BodyPrincipal = NpcData(NpcIndex).Body
        BodyIdle = NpcData(NpcIndex).BodyIdle
        BodyAtaque1 = ObtenerBodyAtaque1Npc(NpcIndex)

        If BodyPrincipal > 0 Then AjustarOffsetBodyNPC BodyPrincipal, DeltaX, DeltaY, False
        If BodyIdle > 0 And BodyIdle <> BodyPrincipal Then AjustarOffsetBodyNPC BodyIdle, DeltaX, DeltaY, False
        If BodyAtaque1 > 0 And BodyAtaque1 <> BodyPrincipal And BodyAtaque1 <> BodyIdle Then AjustarOffsetBodyNPC BodyAtaque1, DeltaX, DeltaY, False

        Exit Sub
AjustarOffsetNpcSeleccionado_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.AjustarOffsetNpcSeleccionado", Erl)

        Resume Next

End Sub

Public Sub GuardarOffsetsNpcSeleccionado(ByVal NpcIndex As Integer)

        On Error GoTo GuardarOffsetsNpcSeleccionado_Err

        Dim BodyPrincipal As Integer
        Dim BodyIdle      As Integer
        Dim BodyAtaque1   As Integer

        If NpcIndex <= 0 Or NpcIndex > UBound(NpcData) Then Exit Sub

        BodyPrincipal = NpcData(NpcIndex).Body
        BodyIdle = NpcData(NpcIndex).BodyIdle
        BodyAtaque1 = ObtenerBodyAtaque1Npc(NpcIndex)

        If BodyPrincipal > 0 Then AjustarOffsetBodyNPC BodyPrincipal, 0, 0, True
        If BodyIdle > 0 And BodyIdle <> BodyPrincipal Then AjustarOffsetBodyNPC BodyIdle, 0, 0, True
        If BodyAtaque1 > 0 And BodyAtaque1 <> BodyPrincipal And BodyAtaque1 <> BodyIdle Then AjustarOffsetBodyNPC BodyAtaque1, 0, 0, True

        Exit Sub
GuardarOffsetsNpcSeleccionado_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.GuardarOffsetsNpcSeleccionado", Erl)

        Resume Next

End Sub

Private Sub ActualizarPreviewOffsetBody(ByVal BodyIndex As Integer)

        On Error GoTo ActualizarPreviewOffsetBody_Err

        If MostrarNpcDesc = False Then Exit Sub
        If BodyIndex <= 0 Or BodyIndex > UBound(BodyData) Then Exit Sub

        If MostrarNpcDescBody = BodyIndex Then
            MostrarNpcDescBaseOffsetX = BodyData(BodyIndex).HeadOffset.X
            MostrarNpcDescBaseOffsetY = BodyData(BodyIndex).HeadOffset.Y
        End If

        Exit Sub
ActualizarPreviewOffsetBody_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.ActualizarPreviewOffsetBody", Erl)

End Sub

Public Sub AjustarVelocidadBodyNPC(ByVal BodyIndex As Integer, ByVal DeltaSpeed As Double)

        On Error GoTo AjustarVelocidadBodyNPC_Err

        Dim BodyKey      As String
        Dim ArchivoDat   As String
        Dim SpeedActual  As Double
        Dim SpeedNueva   As Double
        Dim SpeedTexto   As String

        If BodyIndex <= 0 Or BodyIndex > UBound(BodyData) Then Exit Sub

        BodyKey = "BODY" & BodyIndex
        ArchivoDat = ObtenerRutaCuerposDat()
        SpeedTexto = Trim$(GetVar(ArchivoDat, BodyKey, "Speed"))

        If LenB(SpeedTexto) > 0 Then
            SpeedActual = ObtenerMultiplicadorVelocidadBody(BodyIndex)
            SpeedNueva = Round(SpeedActual + DeltaSpeed, 2)
            If SpeedNueva < 0.1 Then SpeedNueva = 0.1

            Call AplicarMultiplicadorVelocidadBody(BodyIndex, SpeedNueva)
            Call ActualizarCharsVisualesPorBody(BodyIndex)

            Call WriteVar(ArchivoDat, BodyKey, "Speed", Replace(CStr(SpeedNueva), ",", "."))
            FrmMain.StatTxt.Text = "Ajustando " & BodyKey & " Speed=" & Replace(CStr(SpeedNueva), ",", ".") & " (" & ArchivoDat & ")"
        Else
            Call AjustarVelocidadAnimacionesBodyEnGraficos(BodyIndex, DeltaSpeed)
        End If

        Exit Sub
AjustarVelocidadBodyNPC_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.AjustarVelocidadBodyNPC", Erl)

        Resume Next

End Sub

Private Sub ActualizarCharsVisualesPorBody(ByVal BodyIndex As Integer)

        On Error GoTo ActualizarCharsVisualesPorBody_Err

        Dim i As Long

        For i = 1 To LastChar
            If CharList(i).active = 1 Then
                If CharList(i).iBody = BodyIndex Then
                    CharList(i).Body = BodyData(BodyIndex)
                End If
            End If
        Next i
        Exit Sub
ActualizarCharsVisualesPorBody_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.ActualizarCharsVisualesPorBody", Erl)

End Sub


Public Sub MoverNpcSeleccionadoDesc(ByVal DeltaX As Integer, ByVal DeltaY As Integer)

        On Error GoTo MoverNpcSeleccionadoDesc_Err

        Dim SourceX As Integer
        Dim SourceY As Integer
        Dim DestX   As Integer
        Dim DestY   As Integer
        Dim NpcIx   As Integer
        Dim Body    As Integer
        Dim Head    As Integer
        Dim Heading As Byte

        If MostrarNpcDesc = False Then Exit Sub

        SourceX = MostrarNpcDescX
        SourceY = MostrarNpcDescY
        DestX = SourceX + DeltaX
        DestY = SourceY + DeltaY

        If DestX < XMinMapSize Or DestX > XMaxMapSize Then Exit Sub
        If DestY < YMinMapSize Or DestY > YMaxMapSize Then Exit Sub

        NpcIx = MapData(SourceX, SourceY).npcIndex
        If NpcIx <= 0 Then
            MostrarNpcDesc = False
            Exit Sub
        End If

        If (MapData(DestX, DestY).Blocked And &HF) <> 0 Then Exit Sub
        If MapData(DestX, DestY).CharIndex > 0 Then Exit Sub
        If MapData(DestX, DestY).npcIndex > 0 Then Exit Sub

        modEdicion.Deshacer_Add "Mover NPC"
        MapInfo.Changed = 1

        If MapData(SourceX, SourceY).CharIndex > 0 Then
            EraseChar MapData(SourceX, SourceY).CharIndex
        End If

        MapData(SourceX, SourceY).npcIndex = 0
        MapData(SourceX, SourceY).CharIndex = 0

        MapData(DestX, DestY).npcIndex = NpcIx
        Body = NpcData(NpcIx).Body
        Head = NpcData(NpcIx).Head
        Heading = NpcData(NpcIx).Heading
        MakeChar NextOpenChar(), Body, Head, Heading, DestX, DestY

        MostrarNpcDescX = DestX
        MostrarNpcDescY = DestY
        FrmMain.StatTxt.Text = "NPC movido a " & DestX & "," & DestY & " (Ctrl + Flechas para mover, Flechas para offset)"

        Exit Sub
MoverNpcSeleccionadoDesc_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.MoverNpcSeleccionadoDesc", Erl)

        Resume Next

End Sub
Public Function ObtenerBodyNpcVisual(ByVal NpcIx As Integer) As Integer

        On Error GoTo ObtenerBodyNpcVisual_Err

        If NpcIx <= 0 Or NpcIx > UBound(NpcData) Then Exit Function

        If NpcData(NpcIx).BodyIdle > 0 Then
            ObtenerBodyNpcVisual = NpcData(NpcIx).BodyIdle
        Else
            ObtenerBodyNpcVisual = NpcData(NpcIx).Body
        End If

        Exit Function
ObtenerBodyNpcVisual_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.ObtenerBodyNpcVisual", Erl)

        ObtenerBodyNpcVisual = 0

End Function

Private Function ObtenerMultiplicadorVelocidadBody(ByVal BodyIndex As Integer) As Double

        On Error GoTo ObtenerMultiplicadorVelocidadBody_Err

        Dim BaseSpeed As Double

        ObtenerMultiplicadorVelocidadBody = 1
        If BodyIndex <= 0 Or BodyIndex > UBound(BodyData) Then Exit Function
        If BodyData(BodyIndex).Walk(1).grhindex <= 0 Then Exit Function

        BaseSpeed = GrhData(BodyData(BodyIndex).Walk(1).grhindex).speed
        If BaseSpeed <= 0 Then Exit Function

        If BodyData(BodyIndex).Walk(1).speed <= 0 Then Exit Function
        ObtenerMultiplicadorVelocidadBody = BaseSpeed / BodyData(BodyIndex).Walk(1).speed
        If ObtenerMultiplicadorVelocidadBody <= 0 Then ObtenerMultiplicadorVelocidadBody = 1
        Exit Function
ObtenerMultiplicadorVelocidadBody_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.ObtenerMultiplicadorVelocidadBody", Erl)

        ObtenerMultiplicadorVelocidadBody = 1

End Function

Private Sub AplicarMultiplicadorVelocidadBody(ByVal BodyIndex As Integer, ByVal Multiplicador As Double)

        On Error GoTo AplicarMultiplicadorVelocidadBody_Err

        Dim Heading As Integer
        Dim BaseSpeed As Double

        If BodyIndex <= 0 Or BodyIndex > UBound(BodyData) Then Exit Sub
        If Multiplicador <= 0 Then Multiplicador = 1

        For Heading = 1 To 4
            If BodyData(BodyIndex).Walk(Heading).grhindex > 0 Then
                BaseSpeed = GrhData(BodyData(BodyIndex).Walk(Heading).grhindex).speed
                If BaseSpeed <= 0 Then BaseSpeed = BodyData(BodyIndex).Walk(Heading).speed
                BodyData(BodyIndex).Walk(Heading).speed = BaseSpeed / Multiplicador
            End If
        Next Heading
        Exit Sub
AplicarMultiplicadorVelocidadBody_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.AplicarMultiplicadorVelocidadBody", Erl)

End Sub


Private Sub AjustarVelocidadAnimacionesBodyEnGraficos(ByVal BodyIndex As Integer, ByVal DeltaSpeed As Double)

        On Error GoTo AjustarVelocidadAnimacionesBodyEnGraficos_Err

        Dim ArchivoGraficos As String
        Dim Heading         As Integer
        Dim GrhIndex        As Long
        Dim GrhKey          As String
        Dim GrhTexto        As String
        Dim Campos()        As String
        Dim UltimoCampo     As Long
        Dim VelocidadActual As Long
        Dim VelocidadNueva  As Long
        Dim GrhsEditados    As String

        ArchivoGraficos = ObtenerRutaGraficosIni()
        If LenB(ArchivoGraficos) = 0 Then Exit Sub

        For Heading = 1 To 4
            GrhIndex = BodyData(BodyIndex).Walk(Heading).grhindex
            If GrhIndex > 0 Then
                GrhKey = "Grh" & GrhIndex

                If InStr(1, GrhsEditados, "|" & GrhKey & "|", vbTextCompare) = 0 Then
                    GrhTexto = Trim$(GetVar(ArchivoGraficos, "GRAPHICS", GrhKey))
                    If LenB(GrhTexto) > 0 Then
                        Campos = Split(GrhTexto, "-")
                        UltimoCampo = UBound(Campos)
                        VelocidadActual = Val(Campos(UltimoCampo))
                        If VelocidadActual <= 0 Then VelocidadActual = 111

                        VelocidadNueva = VelocidadActual - CLng(Sgn(DeltaSpeed) * 111)
                        If VelocidadNueva < 111 Then VelocidadNueva = 111

                        Campos(UltimoCampo) = CStr(VelocidadNueva)
                        Call WriteVar(ArchivoGraficos, "GRAPHICS", GrhKey, Join(Campos, "-"))

                        GrhData(GrhIndex).speed = VelocidadNueva
                        GrhsEditados = GrhsEditados & "|" & GrhKey & "|"
                    End If
                End If

                BodyData(BodyIndex).Walk(Heading).speed = GrhData(GrhIndex).speed
            End If
        Next Heading

        Call ActualizarCharsVisualesPorBody(BodyIndex)
        FrmMain.StatTxt.Text = "Ajustando velocidad de Grh en " & ArchivoGraficos & " (" & BodyIndex & ")"
        Exit Sub
AjustarVelocidadAnimacionesBodyEnGraficos_Err:
        Call RegistrarError(Err.Number, Err.Description, "modGeneral.AjustarVelocidadAnimacionesBodyEnGraficos", Erl)

        Resume Next

End Sub

Private Function ObtenerRutaGraficosIni() As String

        On Error GoTo ObtenerRutaGraficosIni_Err

        Dim Ruta As String

        #If Compresion = 1 Then
            Ruta = Windows_Temp_Dir & "graficos.ini"
            If LenB(Dir$(Ruta)) <> 0 Then
                ObtenerRutaGraficosIni = Ruta
                Exit Function
            End If
        #End If

        Ruta = App.Path & "\..\..\Recursos\init\graficos.ini"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaGraficosIni = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\..\..\Recursos\INIT\graficos.ini"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaGraficosIni = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\..\Recursos\init\graficos.ini"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaGraficosIni = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\Recursos\init\graficos.ini"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaGraficosIni = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\..\..\Recurso\init\graficos.ini"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaGraficosIni = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\..\Recurso\init\graficos.ini"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaGraficosIni = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\Recurso\init\graficos.ini"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaGraficosIni = Ruta
            Exit Function
        End If

        ObtenerRutaGraficosIni = App.Path & "\..\Recursos\init\graficos.ini"
        Exit Function
ObtenerRutaGraficosIni_Err:
        ObtenerRutaGraficosIni = App.Path & "\..\Recursos\init\graficos.ini"

End Function

Private Function ObtenerRutaCuerposDat() As String

        On Error GoTo ObtenerRutaCuerposDat_Err

        Dim Ruta As String

        #If Compresion = 1 Then
            Ruta = Windows_Temp_Dir & "cuerpos.dat"
            If LenB(Dir$(Ruta)) <> 0 Then
                ObtenerRutaCuerposDat = Ruta
                Exit Function
            End If
        #End If

        Ruta = App.Path & "\..\..\Recursos\init\cuerpos.dat"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaCuerposDat = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\..\..\Recursos\INIT\cuerpos.dat"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaCuerposDat = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\..\Recursos\init\cuerpos.dat"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaCuerposDat = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\Recursos\init\cuerpos.dat"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaCuerposDat = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\..\Recursos\INIT\cuerpos.dat"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaCuerposDat = Ruta
            Exit Function
        End If

        Ruta = App.Path & "\Recursos\INIT\cuerpos.dat"
        If LenB(Dir$(Ruta)) <> 0 Then
            ObtenerRutaCuerposDat = Ruta
            Exit Function
        End If

        ObtenerRutaCuerposDat = App.Path & "\..\Recursos\init\cuerpos.dat"
        Exit Function
ObtenerRutaCuerposDat_Err:
        ObtenerRutaCuerposDat = App.Path & "\..\Recursos\init\cuerpos.dat"

End Function

Private Function ObtenerBodyAtaque1Npc(ByVal NpcIndex As Integer) As Integer

        On Error GoTo ObtenerBodyAtaque1Npc_Err

        Dim ArchivoNpcsDat As String
        Dim ValorAtaque1   As String

        ArchivoNpcsDat = App.Path & "\..\Recursos\dat\NPCs.dat"
        If FileExist(ArchivoNpcsDat, vbArchive) = False Then Exit Function

        ValorAtaque1 = Trim$(GetVar(ArchivoNpcsDat, "NPC" & NpcIndex, "Ataque1"))
        If LenB(ValorAtaque1) = 0 Then Exit Function

        ObtenerBodyAtaque1Npc = Val(ValorAtaque1)
        Exit Function
ObtenerBodyAtaque1Npc_Err:
        ObtenerBodyAtaque1Npc = 0

End Function

Private Function ObtenerBodySectionKey(ByVal ArchivoDat As String, ByVal BodyIndex As Integer) As String

        On Error GoTo ObtenerBodySectionKey_Err

        Dim ff                  As Integer
        Dim linea               As String
        Dim seccion             As String
        Dim bodyEsperado        As String
        Dim seccionNormalizada  As String
        Dim sufijo              As String
        Dim i                   As Integer

        bodyEsperado = UCase$("BODY" & CStr(BodyIndex))
        ObtenerBodySectionKey = "BODY" & CStr(BodyIndex)

        If LenB(Dir$(ArchivoDat)) = 0 Then Exit Function

        ff = FreeFile
        Open ArchivoDat For Input As #ff
        Do While Not EOF(ff)
            Line Input #ff, linea
            linea = Trim$(linea)
            If LenB(linea) > 2 Then
                If Left$(linea, 1) = "[" And Right$(linea, 1) = "]" Then
                    seccion = Mid$(linea, 2, Len(linea) - 2)
                    seccionNormalizada = UCase$(Trim$(seccion))

                    If seccionNormalizada = bodyEsperado Then
                        ObtenerBodySectionKey = seccion
                        Exit Do
                    End If

                    i = 1
                    Do While i <= Len(seccionNormalizada)
                        If Mid$(seccionNormalizada, i, 1) <> "_" And Mid$(seccionNormalizada, i, 1) <> "-" And Mid$(seccionNormalizada, i, 1) <> " " Then Exit Do
                        i = i + 1
                    Loop

                    If Mid$(seccionNormalizada, i, 4) = "BODY" Then
                        sufijo = Mid$(seccionNormalizada, i + 4)
                        For i = 1 To Len(sufijo)
                            If Mid$(sufijo, i, 1) <> "_" And Mid$(sufijo, i, 1) <> "-" And Mid$(sufijo, i, 1) <> " " Then Exit For
                        Next i

                        If i <= Len(sufijo) Then
                            sufijo = Mid$(sufijo, i)
                            If Val(sufijo) = BodyIndex Then
                                If CStr(Val(sufijo)) = CStr(BodyIndex) Then
                                    ObtenerBodySectionKey = seccion
                                    Exit Do
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Loop
        Close #ff
        Exit Function
ObtenerBodySectionKey_Err:
        On Error Resume Next
        If ff > 0 Then Close #ff
        ObtenerBodySectionKey = "BODY" & CStr(BodyIndex)

End Function

Public Function ReadField(pos As Integer, Text As String, SepASCII As Integer) As String

        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo ReadField_Err

        Dim i         As Integer

        Dim LastPos   As Integer

        Dim CurChar   As String * 1

        Dim FieldNum  As Integer

        Dim Seperator As String

100     Seperator = Chr(SepASCII)
102     LastPos = 0
104     FieldNum = 0

106     For i = 1 To Len(Text)
108         CurChar = mid(Text, i, 1)

110         If CurChar = Seperator Then
112             FieldNum = FieldNum + 1

114             If FieldNum = pos Then
116                 ReadField = mid(Text, LastPos + 1, (InStr(LastPos + 1, Text, Seperator, vbTextCompare) - 1) - (LastPos))
                    Exit Function

                End If

118             LastPos = i

            End If

120     Next i

122     FieldNum = FieldNum + 1

124     If FieldNum = pos Then
126         ReadField = mid(Text, LastPos + 1)

        End If

        Exit Function
ReadField_Err:
128     Call RegistrarError(Err.Number, Err.Description, "modGeneral.ReadField", Erl)

130     Resume Next

End Function

''
' Completa y corrije un path
'
' @param Path Especifica el path con el que se trabajara
' @return   Nos devuelve el path completado
Private Function autoCompletaPath(ByVal Path As String) As String

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 22/05/06
        '*************************************************
        On Error GoTo autoCompletaPath_Err

100     Path = Replace(Path, "/", "\")

102     If Left(Path, 1) = "\" Then
            ' agrego app.path & path
104         Path = App.Path & Path

        End If

106     If Right(Path, 1) <> "\" Then
            ' me aseguro que el final sea con "\"
108         Path = Path & "\"

        End If

110     autoCompletaPath = Path
        Exit Function
autoCompletaPath_Err:
112     Call RegistrarError(Err.Number, Err.Description, "modGeneral.autoCompletaPath", Erl)

114     Resume Next

End Function

''
' Carga la configuracion del WorldEditor de WorldEditor.ini
'
Private Sub CargarMapIni()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 24/11/08
        '*************************************************
        On Error GoTo Fallo

        Dim tStr As String

        Dim Leer As New clsIniReader

100     IniPath = ResolverRutaWorldEditorIni()

102     If FileExist(IniPath & "WorldEditor.ini", vbArchive) = False Then
            Rem  FrmMain.mnuGuardarUltimaConfig.Checked = True
104         DirGraficos = IniPath & "Graficos\"
106         DirIndex = IniPath & "INIT\"
108         DirMidi = IniPath & "MIDI\"
110         frmMusica.fleMusicas.Path = DirMidi
112         DirDats = IniPath & "..\Recursos\DAT\"
114         UserPos.X = 50
116         UserPos.Y = 50
118         PantallaX = 19
120         PantallaY = 22
122         MsgBox "Falta el archivo 'WorldEditor.ini' de configuración.", vbInformation
            Exit Sub

        End If

124     Call Leer.Initialize(IniPath & "WorldEditor.ini")
        ' Obj de Translado
126     Cfg_TrOBJ = Val(Leer.GetValue("CONFIGURACION", "ObjTranslado"))
128     FrmMain.mnuAutoCapturarTranslados.Checked = Val(Leer.GetValue("CONFIGURACION", "AutoCapturarTrans"))
130     FrmMain.mnuAutoCapturarSuperficie.Checked = Val(Leer.GetValue("CONFIGURACION", "AutoCapturarSup"))
132     FrmMain.mnuUtilizarDeshacer.Checked = Val(Leer.GetValue("CONFIGURACION", "UtilizarDeshacer"))
        Cfg_NpcIdleAnimSpeed = Val(Leer.GetValue("CONFIGURACION", "NpcIdleAnimSpeed"))
        If Cfg_NpcIdleAnimSpeed <= 0 Then Cfg_NpcIdleAnimSpeed = 1
        Call WriteVar(IniPath & "WorldEditor.ini", "CONFIGURACION", "NpcIdleAnimSpeed", Replace(CStr(Cfg_NpcIdleAnimSpeed), ",", "."))
        ' Guardar Ultima Configuracion
        Rem FrmMain.mnuGuardarUltimaConfig.Checked = Val(Leer.GetValue("CONFIGURACION", "GuardarConfig"))
        'Reciente
134     FrmMain.Dialog.InitDir = Leer.GetValue("PATH", "UltimoMapa")
136     tStr = Leer.GetValue("MOSTRAR", "LastPos") ' x-y
138     UserPos.X = Val(ReadField(1, tStr, Asc("-")))
140     UserPos.Y = Val(ReadField(2, tStr, Asc("-")))

142     If UserPos.X < XMinMapSize Or UserPos.X > XMaxMapSize Then
144         UserPos.X = 50

        End If

146     If UserPos.Y < YMinMapSize Or UserPos.Y > YMaxMapSize Then
148         UserPos.Y = 50

        End If

        ' Menu Mostrar
150     FrmMain.mnuVerAutomatico.Checked = Val(Leer.GetValue("MOSTRAR", "ControlAutomatico"))
152     FrmMain.mnuVerCapa2.Checked = Val(Leer.GetValue("MOSTRAR", "Capa2"))
154     FrmMain.mnuVerCapa3.Checked = Val(Leer.GetValue("MOSTRAR", "Capa3"))
156     FrmMain.mnuVerCapa4.Checked = Val(Leer.GetValue("MOSTRAR", "Capa4"))
158     FrmMain.mnuVerTranslados.Checked = Val(Leer.GetValue("MOSTRAR", "Translados"))
160     FrmMain.mnuVerObjetos.Checked = Val(Leer.GetValue("MOSTRAR", "Objetos"))
162     FrmMain.mnuVerNPCs.Checked = Val(Leer.GetValue("MOSTRAR", "NPCs"))
164     FrmMain.mnuVerTriggers.Checked = Val(Leer.GetValue("MOSTRAR", "Triggers"))
166     FrmMain.mnuVerMarco.Checked = Val(Leer.GetValue("MOSTRAR", "Marco")) ' Marco
168     FrmMain.mnuVerGrilla.Checked = Val(Leer.GetValue("MOSTRAR", "Grilla")) ' Grilla
170     VerMarco = FrmMain.mnuVerMarco.Checked
172     VerGrilla = FrmMain.mnuVerGrilla.Checked
174     FrmMain.mnuVerBloqueos.Checked = Val(Leer.GetValue("MOSTRAR", "Bloqueos"))
176     FrmMain.cVerTriggers.value = FrmMain.mnuVerTriggers.Checked
178     FrmMain.cVerBloqueos.value = FrmMain.mnuVerBloqueos.Checked
        ' Tamaño de visualizacion
180     PantallaX = Val(Leer.GetValue("MOSTRAR", "PantallaX"))
182     PantallaY = Val(Leer.GetValue("MOSTRAR", "PantallaY"))

184     If PantallaX > 23 Or PantallaX <= 2 Then PantallaX = 23
186     If PantallaY > 32 Or PantallaY <= 2 Then PantallaY = 32
        ' [GS] 02/10/06
        ' Tamaño de visualizacion en el cliente
188     ClienteHeight = Val(Leer.GetValue("MOSTRAR", "ClienteHeight"))
190     ClienteWidth = Val(Leer.GetValue("MOSTRAR", "ClienteWidth"))

192     If ClienteHeight <= 0 Then ClienteHeight = 13
194     If ClienteWidth <= 0 Then ClienteWidth = 17
196     If FrmMain.cVerBloqueos.value = False Then
198         FrmMain.LvBOpcion(0).BackColor = &H80000000
        Else
200         FrmMain.LvBOpcion(0).BackColor = &H80FF80

        End If

202     If FrmMain.cVerTriggers.value = False Then
204         FrmMain.LvBOpcion(1).BackColor = &H80000000
        Else
206         FrmMain.LvBOpcion(1).BackColor = &H80FF80

        End If

208     If FrmMain.mnuVerCapa1.Checked = False Then
210         FrmMain.LvBOpcion(4).BackColor = &H80000000
        Else
212         FrmMain.LvBOpcion(4).BackColor = &H80FF80

        End If

214     If FrmMain.mnuVerCapa2.Checked = False Then
216         FrmMain.LvBOpcion(5).BackColor = &H80000000
        Else
218         FrmMain.LvBOpcion(5).BackColor = &H80FF80

        End If

220     If FrmMain.mnuVerCapa3.Checked = False Then
222         FrmMain.LvBOpcion(6).BackColor = &H80000000
        Else
224         FrmMain.LvBOpcion(6).BackColor = &H80FF80

        End If

226     If FrmMain.mnuVerCapa4.Checked = False Then
228         FrmMain.LvBOpcion(7).BackColor = &H80000000
        Else
230         FrmMain.LvBOpcion(7).BackColor = &H80FF80

        End If

232     If FrmMain.mnuVerObjetos.Checked = False Then
234         FrmMain.LvBOpcion(2).BackColor = &H80000000
        Else
236         FrmMain.LvBOpcion(2).BackColor = &H80FF80

        End If

238     If FrmMain.mnuVerTriggers.Checked = False Then
240         FrmMain.LvBOpcion(3).BackColor = &H80000000
        Else
242         FrmMain.LvBOpcion(3).BackColor = &H80FF80

        End If

        Exit Sub
Fallo:
244     MsgBox "ERROR " & Err.Number & " en WorldEditor.ini" & vbCrLf & Err.Description, vbCritical

246     Resume Next

End Sub

Private Function ResolverRutaWorldEditorIni() As String
    On Error GoTo ResolverRutaWorldEditorIni_Err

    Dim rutas As Variant
    Dim i As Long
    Dim rutaBase As String

    rutas = Array( _
        App.Path & "\", _
        App.Path & "\..\", _
        App.Path & "\..\..\" _
    )

    For i = LBound(rutas) To UBound(rutas)
        rutaBase = autoCompletaPath(CStr(rutas(i)))
        If FileExist(rutaBase & "WorldEditor.ini", vbArchive) Then
            ResolverRutaWorldEditorIni = rutaBase
            Exit Function
        End If
    Next i

    ResolverRutaWorldEditorIni = autoCompletaPath(App.Path & "\")
    Exit Function

ResolverRutaWorldEditorIni_Err:
    ResolverRutaWorldEditorIni = autoCompletaPath(App.Path & "\")
End Function

Public Function TomarBPP() As Integer

        On Error GoTo TomarBPP_Err

        Dim ModoDeVideo As typDevMODE

100     Call EnumDisplaySettings(0, -1, ModoDeVideo)
102     TomarBPP = CInt(ModoDeVideo.dmBitsPerPel)
        Exit Function
TomarBPP_Err:
104     Call RegistrarError(Err.Number, Err.Description, "modGeneral.TomarBPP", Erl)

106     Resume Next

End Function

Public Sub CambioDeVideo()

        '*************************************************
        'Author: Loopzer
        '*************************************************
        On Error GoTo CambioDeVideo_Err

        Exit Sub

        Dim ModoDeVideo As typDevMODE

        Dim r           As Long

100     Call EnumDisplaySettings(0, -1, ModoDeVideo)

102     If ModoDeVideo.dmPelsWidth < 1024 Or ModoDeVideo.dmPelsHeight < 768 Then

104         Select Case MsgBox("La aplicacion necesita una resolucion minima de 1024 X 768 ,¿Acepta el Cambio de resolucion?", vbInformation + vbOKCancel, "World Editor")

                Case vbOK
106                 ModoDeVideo.dmPelsWidth = 1024
108                 ModoDeVideo.dmPelsHeight = 768
110                 ModoDeVideo.dmFields = DM_PELSWIDTH Or DM_PELSHEIGHT
112                 r = ChangeDisplaySettings(ModoDeVideo, CDS_TEST)

114                 If r <> 0 Then
116                     MsgBox "Error al cambiar la resolucion, La aplicacion se cerrara."
118                     End

                    End If

120             Case vbCancel
122                 End

            End Select

        End If

        Exit Sub
CambioDeVideo_Err:
124     Call RegistrarError(Err.Number, Err.Description, "modGeneral.CambioDeVideo", Erl)

126     Resume Next

End Sub

Public Sub Main()

        '*************************************************
        'Author: Unkwown
        'Last modified: 25/11/08 - GS
        '*************************************************
        On Error Resume Next

100     CambioDeVideo

        Dim OffsetCounterX As Integer

        Dim OffsetCounterY As Integer

        Dim Chkflag        As Integer

102     Windows_Temp_Dir = General_Get_Temp_Dir
104     Call CargarMapIni
106     Call IniciarCabecera(MiCabecera)
108     ColorAmb = 0 'Luz Base por defecto
110     FormatoIAO = True

112     If FileExist(IniPath & "WorldEditor.jpg", vbArchive) Then frmCargando.picture1.Picture = LoadPicture(IniPath & "WorldEditor.jpg")
114     frmCargando.verX = "v" & App.Major & "." & App.Minor & "." & App.Revision
116     frmCargando.Show
118     frmCargando.SetFocus
120     DoEvents
122     Call InitTileEngine(FrmMain.hWnd, FrmMain.MainViewShp.top + 47, FrmMain.MainViewShp.Left + 4, 32, 32, PantallaX, PantallaY, 9)
        'Display form handle, View window offset from 0,0 of display form, Tile Size, Display size in tiles, Screen buffer
124     Call modIndices.CargarMoldes
126     Call modIndices.CargarIndicesDeGraficos
128     frmCargando.X.Caption = "Cargando Indice de Superficies..."
130     modIndices.CargarIndicesSuperficie
132     DoEvents
134     frmCargando.X.Caption = "Indexando Cargado de Imagenes..."
136     DoEvents
138     Call CargarParticulasBinary
140     Set LightA = New clsLight
142     Call engine.Engine_Init
144     Call engine.setup_ambient
146     frmCargando.P1.visible = True
148     frmCargando.L(0).visible = True
150     frmCargando.X.Caption = "Cargando Cuerpos..."
152     modIndices.CargarIndicesDeCuerpos
154     DoEvents
156     frmCargando.P2.visible = True
158     frmCargando.L(1).visible = True
160     frmCargando.X.Caption = "Cargando Cabezas..."
162     modIndices.CargarIndicesDeCabezas
164     DoEvents
166     frmCargando.P3.visible = True
168     frmCargando.L(2).visible = True
170     frmCargando.X.Caption = "Cargando NPC's..."
172     modIndices.CargarIndicesNPC
174     DoEvents
176     frmCargando.P4.visible = True
178     frmCargando.L(3).visible = True
180     frmCargando.X.Caption = "Cargando Objetos..."
182     modIndices.CargarIndicesOBJ
184     DoEvents
186     frmCargando.P5.visible = True
188     frmCargando.L(4).visible = True
190     frmCargando.X.Caption = "Cargando Triggers..."
192     modIndices.CargarIndicesTriggers
194     DoEvents
196     frmCargando.P6.visible = True
198     frmCargando.L(5).visible = True
200     DoEvents
        'frmCargando.SetFocus
202     frmCargando.X.Caption = "Iniciando Ventana de Edición..."
204     DoEvents

206     If LenB(Dir(App.Path & "\manual\index.html", vbArchive)) = 0 Then

        End If

208     MMiniMap_capa2 = True
210     MMiniMap_capa1 = True
212     engine.Map_Base_Light_Set RGB(255, 255, 255)
214     frmCargando.Hide
216     FrmMain.Show
218     modMapIO.NuevoMapa
220     DoEvents

222     With MainDestRect
224         .Left = (TilePixelWidth * TileBufferSize) - TilePixelWidth
226         .top = (TilePixelHeight * TileBufferSize) - TilePixelHeight
228         .Right = .Left + MainViewWidth
230         .Bottom = .top + MainViewHeight

        End With

232     With MainViewRect
234         .Left = (FrmMain.Left / Screen.TwipsPerPixelX) + MainViewLeft
236         .top = (FrmMain.top / Screen.TwipsPerPixelY) + MainViewTop
238         .Right = .Left + MainViewWidth
240         .Bottom = .top + MainViewHeight

        End With

242     prgRun = True
244     cFPS = 0
246     Chkflag = 0
248     dTiempoGT = GetTickCount
250     maskBloqueo = &HF
252     engine.Start

254     If MapInfo.Changed = 1 Then
256         If MsgBox(MSGMod, vbExclamation + vbYesNo) = vbYes Then
                'modMapIO.GuardarMapa FrmMain.Dialog.FileName
258             Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

            End If

        End If

260     LiberarDirectSound

        Dim f

262     For Each f In Forms

264         Unload f
        Next
266     End

End Sub

Public Function GetVar(file As String, Main As String, var As String) As String

        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo GetVar_Err

        Dim L        As Integer

        Dim char     As String

        Dim sSpaces  As String ' This will hold the input that the program will retrieve

        Dim szReturn As String ' This will be the defaul value if the string is not found

100     szReturn = vbNullString
102     sSpaces = Space(5000) ' This tells the computer how long the longest string can be. If you want, you can change the number 75 to any number you wish
104     GetPrivateProfileString Main, var, szReturn, sSpaces, Len(sSpaces), file
106     GetVar = RTrim(sSpaces)
108     GetVar = Left(GetVar, Len(GetVar) - 1)
        Exit Function
GetVar_Err:
110     Call RegistrarError(Err.Number, Err.Description, "modGeneral.GetVar", Erl)

112     Resume Next

End Function

Public Sub WriteVar(file As String, Main As String, var As String, value As String)

        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo WriteVar_Err

100     writeprivateprofilestring Main, var, value, file
        Exit Sub
WriteVar_Err:
102     Call RegistrarError(Err.Number, Err.Description, "modGeneral.WriteVar", Erl)

104     Resume Next

End Sub

Public Sub ToggleWalkMode()

        '*************************************************
        'Author: Unkwown
        'Last modified: 28/05/06 - GS
        '*************************************************
        On Error GoTo fin:

100     If WalkMode = False Then
102         WalkMode = True
        Else
104         FrmMain.mnuModoCaminata.Checked = False
106         WalkMode = False

        End If

108     If WalkMode = False Then
            'Erase character
110         Call EraseChar(UserCharIndex)
112         MapData(UserPos.X, UserPos.Y).CharIndex = 0
        Else

            'MakeCharacter
114         If LegalPos(UserPos.X, UserPos.Y) = False Then
                Dim spawnX As Integer
                Dim spawnY As Integer

116             If FindNearestValidWalkPos(UserPos.X, UserPos.Y, spawnX, spawnY) Then
118                 UserPos.X = spawnX
120                 UserPos.Y = spawnY
                Else
122                 MsgBox "ERROR: Ubicacion ilegal. mover el mapa para este modo"
124                 WalkMode = False
                    Exit Sub

                End If

            End If

126         If LegalPos(UserPos.X, UserPos.Y) Then
128             Call MakeChar(NextOpenChar(), 1, 1, SOUTH, UserPos.X, UserPos.Y)
130             UserCharIndex = MapData(UserPos.X, UserPos.Y).CharIndex
132             FrmMain.mnuModoCaminata.Checked = True
            Else
134             MsgBox "ERROR: Ubicacion ilegal. mover el mapa para este modo"
136             WalkMode = False

            End If

        End If

fin:

End Sub

Private Function FindNearestValidWalkPos(ByVal centerX As Integer, ByVal centerY As Integer, ByRef OutX As Integer, ByRef OutY As Integer) As Boolean

        On Error GoTo FindNearestValidWalkPos_Err

        Dim radius As Integer
        Dim xStart As Integer
        Dim xEnd As Integer
        Dim yStart As Integer
        Dim yEnd As Integer
        Dim X As Integer
        Dim Y As Integer

100     For radius = 0 To 24
102         xStart = centerX - radius
104         xEnd = centerX + radius
106         yStart = centerY - radius
108         yEnd = centerY + radius

110         For Y = yStart To yEnd
112             For X = xStart To xEnd
114                 If IsValidWalkSpawnTile(X, Y) Then
116                     OutX = X
118                     OutY = Y
120                     FindNearestValidWalkPos = True
                        Exit Function

                    End If
                Next X
            Next Y
        Next radius

122     FindNearestValidWalkPos = False
        Exit Function
FindNearestValidWalkPos_Err:
124     Call RegistrarError(Err.Number, Err.Description, "modGeneral.FindNearestValidWalkPos", Erl)

126     FindNearestValidWalkPos = False

End Function

Private Function IsValidWalkSpawnTile(ByVal X As Integer, ByVal Y As Integer) As Boolean

        On Error GoTo IsValidWalkSpawnTile_Err

100     IsValidWalkSpawnTile = False

102     If X < XMinMapSize Or X > XMaxMapSize Then Exit Function
104     If Y < YMinMapSize Or Y > YMaxMapSize Then Exit Function
106     If MapData(X, Y).CharIndex > 0 Then Exit Function

108     If (MapData(X, Y).Blocked And &HF) <> 0 Then Exit Function

110     IsValidWalkSpawnTile = True
        Exit Function
IsValidWalkSpawnTile_Err:
112     Call RegistrarError(Err.Number, Err.Description, "modGeneral.IsValidWalkSpawnTile", Erl)

End Function

Public Sub FixCoasts(ByVal grhindex As Long, ByVal X As Integer, ByVal Y As Integer)

        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo FixCoasts_Err

100     If grhindex = 7284 Or grhindex = 7290 Or grhindex = 7291 Or grhindex = 7297 Or grhindex = 7300 Or grhindex = 7301 Or grhindex = 7302 Or grhindex = 7303 Or grhindex = 7304 Or _
                grhindex = 7306 Or grhindex = 7308 Or grhindex = 7310 Or grhindex = 7311 Or grhindex = 7313 Or grhindex = 7314 Or grhindex = 7315 Or grhindex = 7316 Or grhindex = _
                7317 Or grhindex = 7319 Or grhindex = 7321 Or grhindex = 7325 Or grhindex = 7326 Or grhindex = 7327 Or grhindex = 7328 Or grhindex = 7332 Or grhindex = 7338 Or _
                grhindex = 7339 Or grhindex = 7345 Or grhindex = 7348 Or grhindex = 7349 Or grhindex = 7350 Or grhindex = 7351 Or grhindex = 7352 Or grhindex = 7349 Or grhindex = _
                7350 Or grhindex = 7351 Or grhindex = 7354 Or grhindex = 7357 Or grhindex = 7358 Or grhindex = 7360 Or grhindex = 7362 Or grhindex = 7363 Or grhindex = 7365 Or _
                grhindex = 7366 Or grhindex = 7367 Or grhindex = 7368 Or grhindex = 7369 Or grhindex = 7371 Or grhindex = 7373 Or grhindex = 7375 Or grhindex = 7376 Then MapData(X, _
                Y).Graphic(2).grhindex = 0
        Exit Sub
FixCoasts_Err:
102     Call RegistrarError(Err.Number, Err.Description, "modGeneral.FixCoasts", Erl)

104     Resume Next

End Sub

Public Function RandomNumber(ByVal LowerBound As Variant, ByVal UpperBound As Variant) As Single

        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo RandomNumber_Err

100     Randomize Timer
102     RandomNumber = (UpperBound - LowerBound + 1) * Rnd + LowerBound
        Exit Function
RandomNumber_Err:
104     Call RegistrarError(Err.Number, Err.Description, "modGeneral.RandomNumber", Erl)

106     Resume Next

End Function

Public Function RandomNumber2(ByVal LowerBound As Variant, ByVal UpperBound As Variant) As Long

        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo RandomNumber2_Err

100     Randomize Timer
102     RandomNumber2 = (UpperBound - LowerBound + 1) * Rnd + LowerBound
        Exit Function
RandomNumber2_Err:
104     Call RegistrarError(Err.Number, Err.Description, "modGeneral.RandomNumber2", Erl)

106     Resume Next

End Function

''
' Actualiza todos los Chars en el mapa
'
Public Sub RefreshAllChars()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 28/05/06
        '*************************************************
        On Error Resume Next

        Dim loopc As Integer

100     FrmMain.ApuntadorRadar.Move UserPos.X - 12, UserPos.Y - 10
102     bRefreshRadar = False

End Sub

''
' Actualiza el Caption del menu principal
'
' @param Trabajando Indica el path del mapa con el que se esta trabajando
' @param Editado Indica si el mapa esta editado
Public Sub CaptionWorldEditor(ByVal Trabajando As String, ByVal Editado As Boolean)

        On Error GoTo CaptionWorldEditor_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
100     If Trabajando = vbNullString Then
102         Trabajando = "Nuevo Mapa"

        End If

104     FrmMain.Caption = "WorldEditor v" & App.Major & "." & App.Minor & " Build " & App.Revision & " - [" & Trabajando & "]"

106     If Editado = True Then
108         FrmMain.Caption = FrmMain.Caption & " (modificado)"

        End If

        Exit Sub
CaptionWorldEditor_Err:
110     Call RegistrarError(Err.Number, Err.Description, "modGeneral.CaptionWorldEditor", Erl)

112     Resume Next

End Sub

Private Sub LoadClientSetup()

        '**************************************************************
        'Author: Juan Martín Sotuyo Dodero (Maraxus)
        'Last Modify Date: 26/05/2006
        '26/05/2005 - GS . DirIndex
        '**************************************************************
        On Error GoTo LoadClientSetup_Err

        Dim fHandle As Integer

100     fHandle = FreeFile
102     Open DirIndex & "ao.dat" For Binary Access Read Lock Write As fHandle
104     Get fHandle, , ClientSetup
106     Close fHandle
        Exit Sub
LoadClientSetup_Err:
108     Call RegistrarError(Err.Number, Err.Description, "modGeneral.LoadClientSetup", Erl)

110     Resume Next

End Sub

Sub CargarZonas()

        On Error Resume Next

        Dim archivoC As String

100     archivoC = App.Path & "\..\Recursos\Dat\zonas.dat"

102     If Not FileExist(archivoC, vbArchive) Then
            'TODO : Si hay que reinstalar, porque no cierra???
104         Call MsgBox("ERROR: no se ha podido cargar las zonas. Falta el archivo zonas.dat, reinstale el juego", vbCritical + vbOKOnly)
            Exit Sub

        End If

        Dim i As Integer

        Dim e As Integer

106     NumZonas = GetVar(archivoC, "Config", "Cantidad")
108     ReDim Zonas(1 To NumZonas)

110     For i = 1 To NumZonas
112         Zonas(i).Nombre = GetVar(archivoC, "Zona" & CStr(i), "Nombre")
114         Zonas(i).Mapa = CInt(GetVar(archivoC, "Zona" & CStr(i), "Mapa"))
116         Zonas(i).X1 = CInt(GetVar(archivoC, "Zona" & CStr(i), "X1"))
118         Zonas(i).Y1 = CInt(GetVar(archivoC, "Zona" & CStr(i), "Y1"))
120         Zonas(i).X2 = CInt(GetVar(archivoC, "Zona" & CStr(i), "X2"))
122         Zonas(i).Y2 = CInt(GetVar(archivoC, "Zona" & CStr(i), "Y2"))
124         Zonas(i).Terreno = CByte(Val(GetVar(archivoC, "Zona" & CStr(i), "Terreno")))
126         Zonas(i).Segura = CByte(GetVar(archivoC, "Zona" & CStr(i), "Segura"))
128         Zonas(i).MagiaSinEfecto = CByte(GetVar(archivoC, "Zona" & CStr(i), "MagiaSinEfecto"))
130         Zonas(i).InviSinEfecto = CByte(GetVar(archivoC, "Zona" & CStr(i), "InviSinEfecto"))
132         Zonas(i).TieneNpcInvocacion = CByte(GetVar(archivoC, "Zona" & CStr(i), "TieneNpcInvocacion"))
134         Zonas(i).niebla = CByte(GetVar(archivoC, "Zona" & CStr(i), "Niebla"))
136         Zonas(i).NieblaR = CByte(GetVar(archivoC, "Zona" & CStr(i), "NieblaR"))
138         Zonas(i).NieblaG = CByte(GetVar(archivoC, "Zona" & CStr(i), "NieblaG"))
140         Zonas(i).NieblaB = CByte(GetVar(archivoC, "Zona" & CStr(i), "NieblaB"))
142         Zonas(i).Restringir = GetVar(archivoC, "Zona" & CStr(i), "Restringir")
144         Zonas(i).NivelMaximo = GetVar(archivoC, "Zona" & CStr(i), "NivelMaximo")
146         Zonas(i).NivelMinimo = GetVar(archivoC, "Zona" & CStr(i), "NivelMinimo")
148         Zonas(i).ResuSinEfecto = GetVar(archivoC, "Zona" & CStr(i), "ResuSinEfecto")
150         Zonas(i).OcultarNombre = CByte(Val(GetVar(archivoC, "Zona" & CStr(i), "OcultarNombre")))
152         Zonas(i).Musica = CByte(Val(GetVar(archivoC, "Zona" & CStr(i), "Musica")))

154         For e = 1 To 5
156             Zonas(i).Musicas(e) = Val(GetVar(archivoC, "Zona" & CStr(i), "Musica" & e))
158         Next e

160         For e = 1 To 5
162             Zonas(i).Sonido(e) = Val(GetVar(archivoC, "Zona" & CStr(i), "Sonido" & e))
164         Next e
166     Next i

168     Call FrmMain.DibujarZonas 'Ver Reyarb

End Sub
