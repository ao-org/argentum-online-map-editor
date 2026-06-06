Attribute VB_Name = "modBloqPatrones"

Private Const BLOQ_PATTERN_SECTION_PREFIX As String = "GRH"
Private Const BLOQ_PATTERN_DEFAULT_BLOCK As Integer = 15

Public Function BloqPatronesPath() As String

100     BloqPatronesPath = App.Path & "\BloqPatrones.ini"

End Function

Public Function BloqPatternBlocks(ByVal grhIndex As Long) As String

        Dim returnedString As String

100     returnedString = Space$(4096)
102     GetPrivateProfileString BLOQ_PATTERN_SECTION_PREFIX & CStr(grhIndex), "Blocks", "", returnedString, Len(returnedString), BloqPatronesPath()
104     BloqPatternBlocks = Left$(returnedString, InStr(returnedString, vbNullChar) - 1)

End Function

Public Function BloqPatternBlockValue(ByVal grhIndex As Long) As Integer

        Dim valueText As String

100     valueText = ReadBloqPatternValue(grhIndex, "BlockValue", CStr(BLOQ_PATTERN_DEFAULT_BLOCK))
102     If IsNumeric(valueText) Then
104         BloqPatternBlockValue = CInt(valueText)
        Else
106         BloqPatternBlockValue = BLOQ_PATTERN_DEFAULT_BLOCK
        End If

End Function

Public Function BloqPatternRequireMode(ByVal grhIndex As Long) As String

100     BloqPatternRequireMode = UCase$(Trim$(ReadBloqPatternValue(grhIndex, "Require", "Block15")))

End Function

Public Function BloqPatternExists(ByVal grhIndex As Long) As Boolean

100     BloqPatternExists = (LenB(BloqPatternBlocks(grhIndex)) > 0)

End Function

Public Sub SaveBloqPattern(ByVal grhIndex As Long, _
                           ByVal blocks As String, _
                           Optional ByVal blockValue As Integer = BLOQ_PATTERN_DEFAULT_BLOCK, _
                           Optional ByVal requireMode As String = "Block15", _
                           Optional ByVal patternName As String = "")

        Dim sectionName As String

100     sectionName = BLOQ_PATTERN_SECTION_PREFIX & CStr(grhIndex)
102     WritePrivateProfileString sectionName, "Blocks", blocks, BloqPatronesPath()
104     WritePrivateProfileString sectionName, "BlockValue", CStr(blockValue), BloqPatronesPath()
106     WritePrivateProfileString sectionName, "Require", requireMode, BloqPatronesPath()
108     WritePrivateProfileString sectionName, "Layer", "3", BloqPatronesPath()
110     If LenB(patternName) > 0 Then WritePrivateProfileString sectionName, "Name", patternName, BloqPatronesPath()

End Sub

Public Function AplicarPatronBloqueo(ByVal X As Long, _
                                     ByVal Y As Long, _
                                     ByVal grhIndex As Long, _
                                     ByVal handle As Integer, _
                                     ByVal reparar As Boolean) As Boolean

        Dim blocks       As String
        Dim blockValue   As Integer
        Dim targetValue  As Integer
        Dim requireMode  As String
        Dim offsets()    As String
        Dim parts()      As String
        Dim i            As Long
        Dim offX         As Long
        Dim offY         As Long
        Dim targetX      As Long
        Dim targetY      As Long
        Dim currentValue As Integer
        Dim newValue     As Integer
        Dim missingMask  As Integer
        Dim needsBlock   As Boolean

100     blocks = BloqPatternBlocks(grhIndex)
102     If LenB(blocks) = 0 Then Exit Function

104     AplicarPatronBloqueo = True
106     blockValue = BloqPatternBlockValue(grhIndex)
108     requireMode = BloqPatternRequireMode(grhIndex)
110     offsets = Split(blocks, ";")

112     For i = 0 To UBound(offsets)
114         If LenB(Trim$(offsets(i))) > 0 Then
116             parts = Split(Trim$(offsets(i)), ",")
118             If UBound(parts) >= 1 Then
120                 If IsNumeric(Trim$(parts(0))) And IsNumeric(Trim$(parts(1))) Then
122                     offX = CLng(Trim$(parts(0)))
124                     offY = CLng(Trim$(parts(1)))
126                     targetValue = BloqPatternOffsetBlockValue(parts, blockValue)
128                     targetX = X + offX
130                     targetY = Y + offY

132                     If BloqPatternInMapBounds(targetX, targetY) Then
134                         currentValue = MapData(targetX, targetY).blocked And &HF
136                         missingMask = (targetValue And (Not currentValue)) And &HF

138                         If requireMode = "ANYBLOCK" Then
140                             needsBlock = Not FrmRender.IsBlock(CInt(targetX), CInt(targetY))
                            Else
142                             needsBlock = (missingMask <> 0)
                            End If

144                         If needsBlock Then
146                             If reparar Then
148                                 newValue = (currentValue Or targetValue) And &HF
150                                 If newValue = 0 Then newValue = targetValue And &HF
152                                 MapData(targetX, targetY).blocked = newValue
154                                 MapInfo.Changed = 1
156                                 Print #handle, FrmMain.MapPest(4).Caption & " ::: GRH " & grhIndex & " en " & X & ", " & Y & " :::: Se agrega bloqueo " & targetValue & " de patron en " & targetX & ", " & targetY & " (queda " & newValue & ", offset " & offX & "," & offY & ")"
                                Else
158                                 Print #handle, FrmMain.MapPest(4).Caption & " ::: GRH " & grhIndex & " en " & X & ", " & Y & " :::: Falta bloqueo " & targetValue & " de patron en " & targetX & ", " & targetY & " (actual " & currentValue & ", offset " & offX & "," & offY & ")"
                                End If
                            End If
                        End If
                    End If
                End If
            End If
154     Next i

End Function

Private Function BloqPatternOffsetBlockValue(ByRef parts() As String, ByVal defaultValue As Integer) As Integer

100     BloqPatternOffsetBlockValue = defaultValue And &HF

102     If UBound(parts) >= 2 Then
104         If IsNumeric(Trim$(parts(2))) Then BloqPatternOffsetBlockValue = CInt(Val(Trim$(parts(2)))) And &HF
        End If

106     If BloqPatternOffsetBlockValue = 0 Then BloqPatternOffsetBlockValue = defaultValue And &HF

End Function

Private Function ReadBloqPatternValue(ByVal grhIndex As Long, ByVal keyName As String, ByVal defaultValue As String) As String

        Dim returnedString As String

100     returnedString = Space$(255)
102     GetPrivateProfileString BLOQ_PATTERN_SECTION_PREFIX & CStr(grhIndex), keyName, defaultValue, returnedString, Len(returnedString), BloqPatronesPath()
104     ReadBloqPatternValue = Left$(returnedString, InStr(returnedString, vbNullChar) - 1)

End Function

Private Function BloqPatternInMapBounds(ByVal X As Long, ByVal Y As Long) As Boolean

100     BloqPatternInMapBounds = (X >= XMinMapSize And X <= XMaxMapSize And Y >= YMinMapSize And Y <= YMaxMapSize)

End Function
