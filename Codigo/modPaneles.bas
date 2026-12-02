Attribute VB_Name = "modPaneles"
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
' modPaneles
'
' @remarks Funciones referentes a los Paneles de Funcion
' @author gshaxor@gmail.com
' @version 0.3.28
' @date 20060530
Option Explicit

Private Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private Const WM_SETREDRAW As Long = &HB

Public Sub EstSelectPanel(ByVal Numero As Byte, ByVal Activado As Boolean)

        On Error GoTo EstSelectPanel_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 30/05/06
        '*************************************************
100     If Activado = True Then
102         FrmMain.SelectPanel(Numero).GradientMode = lv_Bottom2Top
104         FrmMain.SelectPanel(Numero).HoverBackColor = FrmMain.SelectPanel(Numero).GradientColor

106         If FrmMain.mnuVerAutomatico.Checked = True Then

108             Select Case Numero

                    Case 0

110                     If FrmMain.cCapas.Text = 4 Then
112                         FrmMain.mnuVerCapa(4).Tag = CInt(FrmMain.mnuVerCapa(4).Checked)
114                         FrmMain.mnuVerCapa(4).Checked = True
116                     ElseIf FrmMain.cCapas.Text = 3 Then
118                         FrmMain.mnuVerCapa(3).Tag = CInt(FrmMain.mnuVerCapa(3).Checked)
120                         FrmMain.mnuVerCapa(3).Checked = True
122                     ElseIf FrmMain.cCapas.Text = 2 Then
124                         FrmMain.mnuVerCapa(2).Tag = CInt(FrmMain.mnuVerCapa(2).Checked)
126                         FrmMain.mnuVerCapa(2).Checked = True

                        End If

128                 Case 2
130                     FrmMain.cVerBloqueos.Tag = CInt(FrmMain.cVerBloqueos.Value)
132                     FrmMain.cVerBloqueos.Value = True
134                     FrmMain.mnuVerBloqueos.Checked = FrmMain.cVerBloqueos.Value

136                 Case 6
138                     FrmMain.cVerTriggers.Tag = CInt(FrmMain.cVerTriggers.Value)
140                     FrmMain.cVerTriggers.Value = True
142                     FrmMain.mnuVerTriggers.Checked = FrmMain.cVerTriggers.Value

                End Select

            End If

        Else
144         FrmMain.SelectPanel(Numero).HoverBackColor = FrmMain.SelectPanel(Numero).BackColor
146         FrmMain.SelectPanel(Numero).GradientMode = lv_NoGradient

148         If FrmMain.mnuVerAutomatico.Checked = True Then

150             Select Case Numero

                    Case 0

152                     If FrmMain.cCapas.Text = 4 Then
154                         If LenB(FrmMain.mnuVerCapa(3).Tag) <> 0 Then FrmMain.mnuVerCapa(4).Checked = CBool(FrmMain.mnuVerCapa(4).Tag)
156                     ElseIf FrmMain.cCapas.Text = 3 Then

158                         If LenB(FrmMain.mnuVerCapa(3).Tag) <> 0 Then FrmMain.mnuVerCapa(3).Checked = CBool(FrmMain.mnuVerCapa(3).Tag)
160                     ElseIf FrmMain.cCapas.Text = 2 Then

162                         If LenB(FrmMain.mnuVerCapa(2).Tag) <> 0 Then FrmMain.mnuVerCapa(2).Checked = CBool(FrmMain.mnuVerCapa(2).Tag)

                        End If

164                 Case 2

166                     If LenB(FrmMain.cVerBloqueos.Tag) = 0 Then FrmMain.cVerBloqueos.Tag = 0
168                     FrmMain.cVerBloqueos.Value = CBool(FrmMain.cVerBloqueos.Tag)
170                     FrmMain.mnuVerBloqueos.Checked = FrmMain.cVerBloqueos.Value

172                 Case 6

174                     If LenB(FrmMain.cVerTriggers.Tag) = 0 Then FrmMain.cVerTriggers.Tag = 0
176                     FrmMain.cVerTriggers.Value = CBool(FrmMain.cVerTriggers.Tag)
178                     FrmMain.mnuVerTriggers.Checked = FrmMain.cVerTriggers.Value

                End Select

            End If

        End If

        Exit Sub
EstSelectPanel_Err:
180     Call RegistrarError(Err.Number, Err.Description, "modPaneles.EstSelectPanel", Erl)

182     Resume Next

End Sub

''
' Muestra los controles que componen a la funcion seleccionada del Panel
'
' @param Numero Especifica el numero de Funcion
' @param Ver Especifica si se va a ver o no
' @param Normal Inidica que ahi que volver todo No visible
Public Sub VerFuncion(ByVal Numero As Byte, ByVal Ver As Boolean, Optional Normal As Boolean)

        On Error GoTo VerFuncion_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 24/11/08
        '*************************************************
100     If Normal = True Then
102         Call VerFuncion(vMostrando, False, False)

        End If

104     Select Case Numero

            Case 0 ' Superficies
106             FrmMain.lListado(0).visible = Ver
108             FrmMain.cFiltro(0).visible = Ver
110             FrmMain.cCapas.visible = Ver
112             FrmMain.cGrh.visible = Ver
114             FrmMain.cQuitarEnEstaCapa.visible = Ver
116             FrmMain.cQuitarEnTodasLasCapas.visible = Ver
118             FrmMain.cSeleccionarSuperficie.visible = Ver
120             FrmMain.lbFiltrar(0).visible = Ver
122             FrmMain.lbCapas.visible = Ver
124             FrmMain.lbGrh.visible = Ver
126             FrmMain.PreviewGrh.visible = Ver

128             If Ver = True Then
130                 FrmMain.StatTxt.Top = 655
132                 FrmMain.StatTxt.Height = 37
                Else
134                 FrmMain.StatTxt.Top = 416
136                 FrmMain.StatTxt.Height = 270

                End If

138         Case 1 ' Translados
140             FrmMain.lMapN.visible = Ver
142             FrmMain.lXhor.visible = Ver
144             FrmMain.lYver.visible = Ver
146             FrmMain.tTMapa.visible = Ver
148             FrmMain.tTX.visible = Ver
150             FrmMain.tTY.visible = Ver
152             FrmMain.cInsertarTrans.visible = Ver
154             FrmMain.cInsertarTransOBJ.visible = Ver
156             FrmMain.cUnionManual.visible = Ver
158             FrmMain.cUnionAuto.visible = Ver
160             FrmMain.cQuitarTrans.visible = Ver

162         Case 2 ' Bloqueos
164             FrmMain.cQuitarBloqueo.visible = Ver
166             FrmMain.cInsertarBloqueo.visible = Ver
168             FrmMain.cVerBloqueos.visible = Ver

                Dim i As Integer

170             For i = 0 To 3
172                 FrmMain.chkBloqueo(i).visible = Ver
                Next
174             FrmMain.BloqAll.visible = Ver

176         Case 3  ' NPCs
178             FrmMain.lListado(1).visible = Ver
180             FrmMain.cFiltro(1).visible = Ver
182             FrmMain.lbFiltrar(1).visible = Ver
184             FrmMain.lNumFunc(Numero - 3).visible = Ver
186             FrmMain.cNumFunc(Numero - 3).visible = Ver
188             FrmMain.cInsertarFunc(Numero - 3).visible = Ver
190             FrmMain.cQuitarFunc(Numero - 3).visible = Ver
192             FrmMain.cAgregarFuncalAzar(Numero - 3).visible = Ver
194             FrmMain.lCantFunc(Numero - 3).visible = Ver
196             FrmMain.cCantFunc(Numero - 3).visible = Ver
9402            FrmMain.cMoverNpc.visible = Ver
9404            If Not Ver Then Call CancelNpcMove

198         Case 4 ' NPCs Hostiles

                'frmMain.lListado(1).Visible = Ver
                'frmMain.cFiltro(1).Visible = Ver
                'frmMain.lbFiltrar(1).Visible = Ver
                'frmMain.lNumFunc(Numero - 3).Visible = Ver
                'frmMain.cNumFunc(Numero - 3).Visible = Ver
                'frmMain.cInsertarFunc(Numero - 3).Visible = Ver
                'frmMain.cQuitarFunc(Numero - 3).Visible = Ver
                'frmMain.cAgregarFuncalAzar(Numero - 3).Visible = Ver
                'frmMain.lCantFunc(Numero - 3).Visible = Ver
                'frmMain.cCantFunc(Numero - 3).Visible = Ver
200         Case 5 ' OBJs
202             FrmMain.lListado(3).visible = Ver
204             FrmMain.cFiltro(3).visible = Ver
206             FrmMain.lbFiltrar(3).visible = Ver
208             FrmMain.lNumFunc(Numero - 3).visible = Ver
210             FrmMain.cNumFunc(Numero - 3).visible = Ver
212             FrmMain.cInsertarFunc(Numero - 3).visible = Ver
214             FrmMain.cQuitarFunc(Numero - 3).visible = Ver
216             FrmMain.cAgregarFuncalAzar(Numero - 3).visible = Ver
218             FrmMain.lCantFunc(Numero - 3).visible = Ver
220             FrmMain.cCantFunc(Numero - 3).visible = Ver

222         Case 6 ' Triggers
224             FrmMain.cQuitarTrigger.visible = Ver
226             FrmMain.cInsertarTrigger.visible = Ver
228             FrmMain.cVerTriggers.visible = Ver
230             FrmMain.lListado(4).visible = Ver
232             FrmMain.TiggerEspecial.visible = Ver

            Case 7 ' Particulas
236             FrmMain.insertarParticula.visible = Ver
238             FrmMain.numerodeparticula.visible = Ver
240             FrmMain.quitarparticula.visible = Ver
242             FrmMain.ListaParticulas.visible = Ver
9200            FrmMain.txtParticleFilter.visible = Ver
244             FrmMain.mnuVerParticulas.Checked = True

246         Case 8 ' Luces
248             FrmMain.Label8.visible = Ver
250             FrmMain.insertarLuz.visible = Ver
252             FrmMain.RangoLuz.visible = Ver
254             FrmMain.QuitarLuz.visible = Ver
256             FrmMain.LuzColor.visible = Ver
258             FrmMain.mnuVerLuces.Checked = True

        End Select

260     If Ver = True Then
262         vMostrando = Numero

264         If Numero < 0 Or Numero > 8 Then Exit Sub
266         If FrmMain.SelectPanel(Numero).Value = False Then
268             FrmMain.SelectPanel(Numero).Value = True

            End If

        Else

270         If Numero < 0 Or Numero > 8 Then Exit Sub
272         If FrmMain.SelectPanel(Numero).Value = True Then
274             FrmMain.SelectPanel(Numero).Value = False

            End If

        End If

        Exit Sub
VerFuncion_Err:
276     Call RegistrarError(Err.Number, Err.Description, "modPaneles.VerFuncion", Erl)

278     Resume Next

End Sub

''
' Filtra del Listado de Elementos de una Funcion
'
' @param Numero Indica la funcion a Filtrar
Public Sub Filtrar(ByVal Numero As Byte)
        On Error GoTo Filtrar_Err

100     If FrmMain.cFiltro(Numero).ListCount > 5 Then
102         FrmMain.cFiltro(Numero).RemoveItem 0

        End If

104     FrmMain.cFiltro(Numero).AddItem FrmMain.cFiltro(Numero).Text
106     Call FillFilteredList(Numero, FrmMain.cFiltro(Numero).Text)
        Exit Sub
Filtrar_Err:
108     Call RegistrarError(Err.Number, Err.Description, "modPaneles.Filtrar", Erl)

110     Resume Next

End Sub

Public Sub FillFilteredList(ByVal Numero As Byte, ByVal filterText As String)

        On Error GoTo FillFilteredList_Err

        Dim vMaximo     As Integer

        Dim vDatos      As String

        Dim NumI        As Integer

        Dim i           As Integer

        Dim searchText  As String

        Dim displayText As String

100     searchText = UCase$(Trim$(filterText))
102     Call SendMessageLong(FrmMain.lListado(Numero).hWnd, WM_SETREDRAW, 0, 0)
104     FrmMain.lListado(Numero).Clear

106     Select Case Numero

            Case 0 ' superficie
108             vMaximo = MaxSup

110         Case 1 ' NPCs
112             vMaximo = NumNPCs - 1

114         Case 3 ' Objetos
116             vMaximo = NumOBJs - 1

        End Select

118     For i = 0 To vMaximo

120         Select Case Numero

                Case 0 ' superficie
122                 vDatos = SupData(i).Name
124                 NumI = i

126             Case 1 ' NPCs
128                 vDatos = NpcData(i + 1).Name
130                 NumI = i + 1

132             Case 3 ' Objetos
134                 vDatos = ObjData(i + 1).Name
136                 NumI = i + 1

            End Select

138         If LenB(vDatos) > 0 Then
140             displayText = vDatos & " - #" & NumI

142             If LenB(searchText) = 0 Or InStr(1, UCase$(displayText), searchText, vbBinaryCompare) > 0 Then
144                 Call FrmMain.lListado(Numero).AddItem(displayText)
                End If

            End If

        Next

146     Call SendMessageLong(FrmMain.lListado(Numero).hWnd, WM_SETREDRAW, 1, 0)
148     Call FrmMain.lListado(Numero).Refresh
        Exit Sub
FillFilteredList_Err:
150     Call SendMessageLong(FrmMain.lListado(Numero).hWnd, WM_SETREDRAW, 1, 0)
152     Call RegistrarError(Err.Number, Err.Description, "modPaneles.FillFilteredList", Erl)

154     Resume Next

End Sub

Public Function DameGrhIndex(ByVal GrhIn As Long) As Long
        On Error GoTo DameGrhIndex_Err

100     DameGrhIndex = SupData(GrhIn).Grh

102     If SupData(GrhIn).Width > 0 Then
104         frmConfigSup.MOSAICO.Value = vbChecked
106         frmConfigSup.mAncho.Text = SupData(GrhIn).Width
108         frmConfigSup.mLargo.Text = SupData(GrhIn).Height
        Else
110         frmConfigSup.MOSAICO.Value = vbUnchecked
112         frmConfigSup.mAncho.Text = "0"
114         frmConfigSup.mLargo.Text = "0"

        End If

        Exit Function
DameGrhIndex_Err:
116     Call RegistrarError(Err.Number, Err.Description, "modPaneles.DameGrhIndex", Erl)

118     Resume Next

End Function

Public Sub fPreviewGrh(ByVal GrhIn As Long)

        '*************************************************
        'Author: Unkwown
        'Last modified: 22/05/06
        '*************************************************
        On Error GoTo fPreviewGrh_Err

100     If Val(GrhIn) < 1 Then
102         FrmMain.cGrh.Text = MaxGrhs
            Exit Sub

        End If

104     If Val(GrhIn) > MaxGrhs Then
106         FrmMain.cGrh.Text = 1
            Exit Sub

        End If

        'Change CurrentGrh
108     CurrentGrh.grhindex = GrhIn
110     CurrentGrh.Started = 1
112     CurrentGrh.FrameCounter = 1
        Exit Sub
fPreviewGrh_Err:
114     Call RegistrarError(Err.Number, Err.Description, "modPaneles.fPreviewGrh", Erl)

116     Resume Next

End Sub

''
' Indica la accion de mostrar Vista Previa de la Superficie seleccionada
'
Public Sub VistaPreviaDeSup()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 26/05/06
        '*************************************************
        On Error Resume Next

        Dim SR  As RECT, DR As RECT

        Dim aux As Long

        Dim Tem As Long

        Dim w   As Long, h As Long

100     If CurrentGrh.grhindex = 0 Then Exit Sub
102     frmGrafico.ShowPic = frmGrafico.PICTURE1

104     If frmConfigSup.MOSAICO = vbUnchecked Then
106         DR.Left = 0
108         DR.Top = 0
110         DR.Bottom = (GrhData(CurrentGrh.grhindex).pixelHeight)
112         DR.Right = (GrhData(CurrentGrh.grhindex).pixelWidth)
114         SR.Left = GrhData(CurrentGrh.grhindex).sX
116         SR.Top = GrhData(CurrentGrh.grhindex).sY
118         SR.Bottom = SR.Top + (GrhData(CurrentGrh.grhindex).pixelHeight)
120         SR.Right = SR.Left + (GrhData(CurrentGrh.grhindex).pixelWidth)
122         h = frmConfigSup.mLargo.Text

124         If h <= 0 Then h = 1
126         w = frmConfigSup.mAncho.Text

128         If w <= 0 Then w = 1
130         aux = Val(FrmMain.cGrh.Text) + (((1 + 1) Mod h) * w) + ((1 + 1) Mod w)
132         Call Grh_Render_To_Hdc(FrmMain.PreviewGrh, (aux), 0, 0, False)
        Else

            Dim X    As Integer, y As Integer, j As Integer, i As Integer

            Dim ww   As Integer, hh As Integer

            Dim Cont As Integer

134         hh = Val(frmConfigSup.mLargo)
136         ww = Val(frmConfigSup.mAncho)
138         Call D3DDevice.Clear(0, ByVal 0, D3DCLEAR_TARGET, 0, 1#, 0)

140         For i = 1 To hh
142             For j = 1 To ww
144                 DR.Left = (j - 1) * 32
146                 DR.Top = (i - 1) * 32
148                 DR.Right = j * 32
150                 DR.Bottom = i * 32
152                 SR.Left = GrhData(CurrentGrh.grhindex).sX
154                 SR.Top = GrhData(CurrentGrh.grhindex).sY
156                 SR.Right = SR.Left + GrhData(CurrentGrh.grhindex).pixelWidth
158                 SR.Bottom = SR.Top + GrhData(CurrentGrh.grhindex).pixelHeight
160                 Call Grh_Render_To_HdcSinBorrar(FrmMain.PreviewGrh, (CurrentGrh.grhindex), j * 32, i * 32)

162                 If Cont < hh * ww Then Cont = Cont + 1
164                 CurrentGrh.grhindex = CurrentGrh.grhindex + 1
                Next
            Next
166         CurrentGrh.grhindex = CurrentGrh.grhindex - Cont

        End If

End Sub
