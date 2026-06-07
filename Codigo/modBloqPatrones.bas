Attribute VB_Name = "modBloqPatrones"

Private Const BLOQ_PATTERN_SECTION_PREFIX As String = "GRH"
Private Const BLOQ_PATTERN_DEFAULT_BLOCK As Integer = 15
Private Const BLOQ_PATTERN_MAX_INTEGER As Long = 32767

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

Public Function BloqPatternTrigger(ByVal grhIndex As Long) As Integer

        Dim valueText As String

100     valueText = ReadBloqPatternValue(grhIndex, "Trigger", "0")
102     BloqPatternTrigger = BloqPatternParseTrigger(valueText)

End Function

Public Function BloqPatternParseTrigger(ByVal valueText As String) As Integer

        Dim triggerNumber As Double

100     valueText = Trim$(valueText)
102     If LenB(valueText) = 0 Then Exit Function
104     If IsNumeric(valueText) = False Then Exit Function

106     triggerNumber = Val(valueText)
108     If triggerNumber < 0 Then Exit Function
110     If triggerNumber > BLOQ_PATTERN_MAX_INTEGER Then Exit Function

112     BloqPatternParseTrigger = CInt(triggerNumber)

End Function

Public Function BloqPatternExists(ByVal grhIndex As Long) As Boolean

100     BloqPatternExists = (LenB(BloqPatternBlocks(grhIndex)) > 0 Or BloqPatternTrigger(grhIndex) > 0)

End Function

Public Sub SaveBloqPattern(ByVal grhIndex As Long, _
                           ByVal blocks As String, _
                           Optional ByVal blockValue As Integer = BLOQ_PATTERN_DEFAULT_BLOCK, _
                           Optional ByVal requireMode As String = "Block15", _
                           Optional ByVal patternName As String = "", _
                           Optional ByVal triggerValue As Integer = 0)

        Dim sectionName As String

100     sectionName = BLOQ_PATTERN_SECTION_PREFIX & CStr(grhIndex)
102     WritePrivateProfileString sectionName, "Blocks", blocks, BloqPatronesPath()
104     WritePrivateProfileString sectionName, "BlockValue", CStr(blockValue), BloqPatronesPath()
106     WritePrivateProfileString sectionName, "Require", requireMode, BloqPatronesPath()
108     WritePrivateProfileString sectionName, "Layer", "3", BloqPatronesPath()
110     WritePrivateProfileString sectionName, "Trigger", CStr(triggerValue), BloqPatronesPath()
112     If LenB(patternName) > 0 Then WritePrivateProfileString sectionName, "Name", patternName, BloqPatronesPath()

End Sub

Public Function AplicarPatronBloqueoEnMapaActual(ByVal grhIndex As Long) As Long

        Dim mapX       As Long
        Dim mapY       As Long
        Dim layerIndex As Integer

100     If BloqPatternExists(grhIndex) = False Then Exit Function

102     For mapY = YMinMapSize To YMaxMapSize
104         For mapX = XMinMapSize To XMaxMapSize
106             For layerIndex = 1 To 4
108                 If MapData(mapX, mapY).Graphic(layerIndex).grhindex = grhIndex Then
110                     If AplicarPatronBloqueo(mapX, mapY, grhIndex, 0, True) Then AplicarPatronBloqueoEnMapaActual = AplicarPatronBloqueoEnMapaActual + 1
112                     If layerIndex = 3 Then Exit For
                    End If
114             Next layerIndex
116         Next mapX
118     Next mapY

End Function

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
        Dim currentValue   As Integer
        Dim newValue       As Integer
        Dim missingMask    As Integer
        Dim needsBlock     As Boolean
        Dim triggerValue   As Integer
        Dim currentTrigger As Integer

        blocks = BloqPatternBlocks(grhIndex)
        triggerValue = BloqPatternTrigger(grhIndex)
        If LenB(blocks) = 0 And triggerValue = 0 Then Exit Function

        AplicarPatronBloqueo = True

        If triggerValue > 0 Then
            currentTrigger = MapData(X, Y).Trigger
            If currentTrigger <> triggerValue Then
                If reparar Then
                    MapData(X, Y).Trigger = triggerValue
                    MapInfo.Changed = 1
                    Call BloqPatternLog(handle, FrmMain.MapPest(4).Caption & " ::: GRH " & grhIndex & " en " & X & ", " & Y & " :::: Se agrega trigger " & triggerValue & " de patron (anterior " & currentTrigger & ")")
                Else
                    Call BloqPatternLog(handle, FrmMain.MapPest(4).Caption & " ::: GRH " & grhIndex & " en " & X & ", " & Y & " :::: Falta trigger " & triggerValue & " de patron (actual " & currentTrigger & ")")
                End If
            End If
        End If

        If LenB(blocks) = 0 Then Exit Function

        blockValue = BloqPatternBlockValue(grhIndex)
        requireMode = BloqPatternRequireMode(grhIndex)
        offsets = Split(blocks, ";")

        For i = 0 To UBound(offsets)
            If LenB(Trim$(offsets(i))) > 0 Then
                parts = Split(Trim$(offsets(i)), ",")
                If UBound(parts) >= 1 Then
                    If IsNumeric(Trim$(parts(0))) And IsNumeric(Trim$(parts(1))) Then
                        offX = CLng(Trim$(parts(0)))
                        offY = CLng(Trim$(parts(1)))
                        targetValue = BloqPatternOffsetBlockValue(parts, blockValue)
                        targetX = X + offX
                        targetY = Y + offY

                        If BloqPatternInMapBounds(targetX, targetY) Then
                            currentValue = MapData(targetX, targetY).blocked And &HF
                            missingMask = (targetValue And (Not currentValue)) And &HF

                            If requireMode = "ANYBLOCK" Then
                                needsBlock = Not FrmRender.IsBlock(CInt(targetX), CInt(targetY))
                            Else
                                needsBlock = (missingMask <> 0)
                            End If

                            If needsBlock Then
                                If reparar Then
                                    newValue = (currentValue Or targetValue) And &HF
                                    If newValue = 0 Then newValue = targetValue And &HF
                                    MapData(targetX, targetY).blocked = newValue
                                    MapInfo.Changed = 1
                                    Call BloqPatternLog(handle, FrmMain.MapPest(4).Caption & " ::: GRH " & grhIndex & " en " & X & ", " & Y & " :::: Se agrega bloqueo " & targetValue & " de patron en " & targetX & ", " & targetY & " (queda " & newValue & ", offset " & offX & "," & offY & ")")
                                Else
                                    Call BloqPatternLog(handle, FrmMain.MapPest(4).Caption & " ::: GRH " & grhIndex & " en " & X & ", " & Y & " :::: Falta bloqueo " & targetValue & " de patron en " & targetX & ", " & targetY & " (actual " & currentValue & ", offset " & offX & "," & offY & ")")
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Next i

End Function

Private Function BloqPatternOffsetBlockValue(ByRef parts() As String, ByVal defaultValue As Integer) As Integer

100     BloqPatternOffsetBlockValue = defaultValue And &HF

102     If UBound(parts) >= 2 Then
104         If IsNumeric(Trim$(parts(2))) Then BloqPatternOffsetBlockValue = CInt(Val(Trim$(parts(2)))) And &HF
        End If

106     If BloqPatternOffsetBlockValue = 0 Then BloqPatternOffsetBlockValue = defaultValue And &HF

End Function

Private Sub BloqPatternLog(ByVal handle As Integer, ByVal message As String)

100     If handle > 0 Then Print #handle, message

End Sub

Private Function ReadBloqPatternValue(ByVal grhIndex As Long, ByVal keyName As String, ByVal defaultValue As String) As String

        Dim returnedString As String

100     returnedString = Space$(255)
102     GetPrivateProfileString BLOQ_PATTERN_SECTION_PREFIX & CStr(grhIndex), keyName, defaultValue, returnedString, Len(returnedString), BloqPatronesPath()
104     ReadBloqPatternValue = Left$(returnedString, InStr(returnedString, vbNullChar) - 1)

End Function

Private Function BloqPatternInMapBounds(ByVal X As Long, ByVal Y As Long) As Boolean

100     BloqPatternInMapBounds = (X >= XMinMapSize And X <= XMaxMapSize And Y >= YMinMapSize And Y <= YMaxMapSize)

End Function
