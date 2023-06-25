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

''
' Activa/Desactiva el Estado de la Funcion en el Panel Superior
'
' @param Numero Especifica en numero de funcion
' @param Activado Especifica si esta o no activado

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
112                         FrmMain.mnuVerCapa4.Tag = CInt(FrmMain.mnuVerCapa4.Checked)
114                         FrmMain.mnuVerCapa4.Checked = True
116                     ElseIf FrmMain.cCapas.Text = 3 Then
118                         FrmMain.mnuVerCapa3.Tag = CInt(FrmMain.mnuVerCapa3.Checked)
120                         FrmMain.mnuVerCapa3.Checked = True
122                     ElseIf FrmMain.cCapas.Text = 2 Then
124                         FrmMain.mnuVerCapa2.Tag = CInt(FrmMain.mnuVerCapa2.Checked)
126                         FrmMain.mnuVerCapa2.Checked = True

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
154                         If LenB(FrmMain.mnuVerCapa3.Tag) <> 0 Then FrmMain.mnuVerCapa4.Checked = CBool(FrmMain.mnuVerCapa4.Tag)
156                     ElseIf FrmMain.cCapas.Text = 3 Then

158                         If LenB(FrmMain.mnuVerCapa3.Tag) <> 0 Then FrmMain.mnuVerCapa3.Checked = CBool(FrmMain.mnuVerCapa3.Tag)
160                     ElseIf FrmMain.cCapas.Text = 2 Then

162                         If LenB(FrmMain.mnuVerCapa2.Tag) <> 0 Then FrmMain.mnuVerCapa2.Checked = CBool(FrmMain.mnuVerCapa2.Tag)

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

Public Sub VerFuncion(ByVal Numero As Byte, _
                      ByVal Ver As Boolean, _
                      Optional Normal As Boolean)
    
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
106             FrmMain.lListado(0).Visible = Ver
108             FrmMain.cFiltro(0).Visible = Ver
110             FrmMain.cCapas.Visible = Ver
112             FrmMain.cGrh.Visible = Ver
114             FrmMain.cQuitarEnEstaCapa.Visible = Ver
116             FrmMain.cQuitarEnTodasLasCapas.Visible = Ver
118             FrmMain.cSeleccionarSuperficie.Visible = Ver
120             FrmMain.lbFiltrar(0).Visible = Ver
122             FrmMain.lbCapas.Visible = Ver
124             FrmMain.lbGrh.Visible = Ver
126             FrmMain.PreviewGrh.Visible = Ver

128             If Ver = True Then
130                 FrmMain.StatTxt.Top = 655
132                 FrmMain.StatTxt.Height = 37
                Else
134                 FrmMain.StatTxt.Top = 416
136                 FrmMain.StatTxt.Height = 270

                End If

138         Case 1 ' Translados
140             FrmMain.lMapN.Visible = Ver
142             FrmMain.lXhor.Visible = Ver
144             FrmMain.lYver.Visible = Ver
146             FrmMain.tTMapa.Visible = Ver
148             FrmMain.tTX.Visible = Ver
150             FrmMain.tTY.Visible = Ver
152             FrmMain.cInsertarTrans.Visible = Ver
154             FrmMain.cInsertarTransOBJ.Visible = Ver
156             FrmMain.cUnionManual.Visible = Ver
158             FrmMain.cUnionAuto.Visible = Ver
160             FrmMain.cQuitarTrans.Visible = Ver

162         Case 2 ' Bloqueos
164             FrmMain.cQuitarBloqueo.Visible = Ver
166             FrmMain.cInsertarBloqueo.Visible = Ver
168             FrmMain.cVerBloqueos.Visible = Ver

                Dim i As Integer

170             For i = 0 To 3
172                 FrmMain.chkBloqueo(i).Visible = Ver
                Next
174             FrmMain.BloqAll.Visible = Ver
            
176         Case 3  ' NPCs
178             FrmMain.lListado(1).Visible = Ver
180             FrmMain.cFiltro(1).Visible = Ver
182             FrmMain.lbFiltrar(1).Visible = Ver
184             FrmMain.lNumFunc(Numero - 3).Visible = Ver
186             FrmMain.cNumFunc(Numero - 3).Visible = Ver
188             FrmMain.cInsertarFunc(Numero - 3).Visible = Ver
190             FrmMain.cQuitarFunc(Numero - 3).Visible = Ver
192             FrmMain.cAgregarFuncalAzar(Numero - 3).Visible = Ver
194             FrmMain.lCantFunc(Numero - 3).Visible = Ver
196             FrmMain.cCantFunc(Numero - 3).Visible = Ver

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
202             FrmMain.lListado(3).Visible = Ver
204             FrmMain.cFiltro(3).Visible = Ver
206             FrmMain.lbFiltrar(3).Visible = Ver
208             FrmMain.lNumFunc(Numero - 3).Visible = Ver
210             FrmMain.cNumFunc(Numero - 3).Visible = Ver
212             FrmMain.cInsertarFunc(Numero - 3).Visible = Ver
214             FrmMain.cQuitarFunc(Numero - 3).Visible = Ver
216             FrmMain.cAgregarFuncalAzar(Numero - 3).Visible = Ver
218             FrmMain.lCantFunc(Numero - 3).Visible = Ver
220             FrmMain.cCantFunc(Numero - 3).Visible = Ver

222         Case 6 ' Triggers
224             FrmMain.cQuitarTrigger.Visible = Ver
226             FrmMain.cInsertarTrigger.Visible = Ver
228             FrmMain.cVerTriggers.Visible = Ver
230             FrmMain.lListado(4).Visible = Ver
232             FrmMain.TiggerEspecial.Visible = Ver

234         Case 7 ' Particulas
236             FrmMain.insertarParticula.Visible = Ver
238             FrmMain.numerodeparticula.Visible = Ver
240             FrmMain.quitarparticula.Visible = Ver
242             FrmMain.ListaParticulas.Visible = Ver
244             FrmMain.mnuVerParticulas.Checked = True
    
246         Case 8 ' Luces
248             FrmMain.Label8.Visible = Ver
250             FrmMain.insertarLuz.Visible = Ver
252             FrmMain.RangoLuz.Visible = Ver
254             FrmMain.QuitarLuz.Visible = Ver
256             FrmMain.LuzColor.Visible = Ver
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
        '*************************************************
        'Author: ^[GS]^
        'Last modified: 26/05/06
        '*************************************************
    
        On Error GoTo Filtrar_Err

        Dim vMaximo As Integer

        Dim vDatos  As String

        Dim NumI    As Integer

        Dim i       As Integer

        Dim j       As Integer
    
100     If FrmMain.cFiltro(Numero).ListCount > 5 Then
102         FrmMain.cFiltro(Numero).RemoveItem 0

        End If

104     FrmMain.cFiltro(Numero).AddItem FrmMain.cFiltro(Numero).Text
106     FrmMain.lListado(Numero).Clear
        
108     Select Case Numero

            Case 0 ' superficie
110             vMaximo = MaxSup

112         Case 1 ' NPCs
114             vMaximo = NumNPCs - 1

116         Case 2 ' NPCs Hostiles

                'vMaximo = NumNPCsHOST - 1
118         Case 3 ' Objetos
120             vMaximo = NumOBJs - 1

        End Select
    
122     For i = 0 To vMaximo
    
124         Select Case Numero

                Case 0 ' superficie
126                 vDatos = SupData(i).Name
128                 NumI = i

130             Case 1 ' NPCs
132                 vDatos = NpcData(i + 1).Name
134                 NumI = i + 1

136             Case 2 ' NPCs Hostiles

                    'vDatos = NpcData(i + 500).name
                    'NumI = i + 500
138             Case 3 ' Objetos
140                 vDatos = ObjData(i + 1).Name
142                 NumI = i + 1

            End Select
        
144         If LenB(vDatos) > 0 Then
        
146             For j = 1 To Len(vDatos)
    
148                 If UCase$(mid$(vDatos & str(i), j, Len(FrmMain.cFiltro(Numero).Text))) = UCase$(FrmMain.cFiltro(Numero).Text) Or LenB(FrmMain.cFiltro(Numero).Text) = 0 Then
150                     FrmMain.lListado(Numero).AddItem vDatos & " - #" & NumI
                        Exit For
    
                    End If
    
                Next

            End If

        Next
    
        Exit Sub

Filtrar_Err:
152     Call RegistrarError(Err.Number, Err.Description, "modPaneles.Filtrar", Erl)

154     Resume Next
    
End Sub

Public Function DameGrhIndex(ByVal GrhIn As Long) As Long
        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
    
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
102     frmGrafico.ShowPic = frmGrafico.picture1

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
