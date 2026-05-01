Attribute VB_Name = "ModLadder"

Public Working             As Boolean

Public MMiniMap_capa1      As Boolean

Public MMiniMap_capa2      As Boolean

Public MMiniMap_capa3      As Boolean

Public MMiniMap_capa4      As Boolean

Public MMiniMap_Npcs       As Boolean

Public MMiniMap_objetos    As Boolean

Public MMiniMap_Bloqueos   As Boolean

Public MMiniMap_particulas As Boolean

Public MMiniMap_Nombre     As Boolean

Public ToWorldMap2         As Boolean

Public Radio               As Byte

Public MapaActual          As Integer

'Compresion
Private Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long

Private Const MAX_LENGTH = 512

Option Explicit

Public Const SWP_NOMOVE = 2

Public Const SWP_NOSIZE = 1

Public Const FLAGS = SWP_NOMOVE Or SWP_NOSIZE

Public Const HWND_TOPMOST = -1

Public Const HWND_NOTOPMOST = -2

Declare Function SetWindowPos _
        Lib "user32" (ByVal hWnd As Long, _
                      ByVal hWndInsertAfter As Long, _
                      ByVal X As Long, _
                      ByVal y As Long, _
                      ByVal cx As Long, _
                      ByVal cy As Long, _
                      ByVal wFlags As Long) As Long

Public Function SetTopMostWindow(hWnd As Long, Topmost As Boolean) As Long

        On Error GoTo SetTopMostWindow_Err

100     If Topmost = True Then 'Make the window topmost
102         SetTopMostWindow = SetWindowPos(hWnd, HWND_TOPMOST, 0, 0, 0, 0, FLAGS)
        Else
104         SetTopMostWindow = SetWindowPos(hWnd, HWND_NOTOPMOST, 0, 0, 0, 0, FLAGS)
106         SetTopMostWindow = False

        End If

        Exit Function
SetTopMostWindow_Err:
108     Call RegistrarError(Err.Number, Err.Description, "ModLadder.SetTopMostWindow", Erl)

110     Resume Next

End Function

Public Sub Obtener_RGB(ByVal color As Long, Rojo As Byte, Verde As Byte, Azul As Byte)

        On Error GoTo Obtener_RGB_Err

100     Azul = (color And 16711680) / 65536
102     Verde = (color And 65280) / 256
104     Rojo = color And 255
        Exit Sub
Obtener_RGB_Err:
106     Call RegistrarError(Err.Number, Err.Description, "ModLadder.Obtener_RGB", Erl)

108     Resume Next

End Sub

Public Function General_Get_Temp_Dir() As String

        '**************************************************************
        'Author: Augusto José Rando
        'Last Modify Date: 6/11/2005
        'Gets windows temporary directory
        '**************************************************************
        On Error GoTo General_Get_Temp_Dir_Err

        Dim s As String

        Dim c As Long

100     s = Space$(MAX_LENGTH)
102     c = GetTempPath(MAX_LENGTH, s)

104     If c > 0 Then
106         If c > Len(s) Then
108             s = Space$(c + 1)
110             c = GetTempPath(MAX_LENGTH, s)

            End If

        End If

112     General_Get_Temp_Dir = IIf(c > 0, Left$(s, c), "")
        Exit Function
General_Get_Temp_Dir_Err:
114     Call RegistrarError(Err.Number, Err.Description, "ModLadder.General_Get_Temp_Dir", Erl)

116     Resume Next

End Function

Public Sub SetWorkingState(ByVal IsWorking As Boolean, Optional ByVal StatusMessage As String = "")

        On Error GoTo SetWorkingState_Err

100     Working = IsWorking
102     FrmMain.MousePointer = IIf(IsWorking, 11, 0)

104     If IsWorking Then
106         If Len(StatusMessage) = 0 Then StatusMessage = "Procesando script... por favor espere."
108         FrmMain.StatTxt.Text = StatusMessage
110         Call AddtoRichTextBox(FrmMain.RichTextBox1, StatusMessage, 255, 255, 0, True, False, False)
        Else
112         If Len(StatusMessage) = 0 Then StatusMessage = "Tarea finalizada."
114         FrmMain.StatTxt.Text = StatusMessage
116         Call AddtoRichTextBox(FrmMain.RichTextBox1, StatusMessage, 0, 255, 0, False, True, False)

        End If

        Exit Sub
SetWorkingState_Err:
118     Call RegistrarError(Err.Number, Err.Description, "ModLadder.SetWorkingState", Erl)

120     Resume Next

End Sub

Sub AddtoRichTextBox(ByRef RichTextBox As RichTextBox, _
                     ByVal Text As String, _
                     Optional ByVal red As Integer = -1, _
                     Optional ByVal green As Integer, _
                     Optional ByVal blue As Integer, _
                     Optional ByVal bold As Boolean = False, _
                     Optional ByVal italic As Boolean = False, _
                     Optional ByVal bCrLf As Boolean = False)

        On Error GoTo AddtoRichTextBox_Err

        '******************************************
        'Adds text to a Richtext box at the bottom.
        'Automatically scrolls to new text.
        'Text box MUST be multiline and have a 3D
        'apperance!
        'Pablo (ToxicWaste) 01/26/2007 : Now the list refeshes properly.
        'Juan Martín Sotuyo Dodero (Maraxus) 03/29/2007 : Replaced ToxicWaste's code for extra performance.
        '******************************************r
100     With RichTextBox

102         If Len(.Text) > 1000 Then
                'Get rid of first line
104             .SelStart = InStr(1, .Text, vbCrLf) + 1
106             .SelLength = Len(.Text) - .SelStart + 2
108             .TextRTF = .SelRTF

            End If

110         .SelStart = Len(RichTextBox.Text)
112         .SelLength = 0
114         .SelBold = bold
116         .SelItalic = italic

118         If Not red = -1 Then .SelColor = RGB(red, green, blue)
120         .SelText = IIf(bCrLf, Text, Text & vbCrLf)

        End With

        Exit Sub
AddtoRichTextBox_Err:
122     Call RegistrarError(Err.Number, Err.Description, "ModLadder.AddtoRichTextBox", Erl)

124     Resume Next

End Sub
