Attribute VB_Name = "modMapChangeLog"
Option Explicit

Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByRef lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long

Private Const CP_UTF8                As Long = 65001
Private Const CHANGE_LOG_FOLDER      As String = "RegistroCambiosGit"
Private Const CHANGE_LOG_EXTENSION   As String = ".md"
Private Const GENERAL_FIELD_COUNT    As Long = 17
Private Const ARROW_CHAR_CODE        As Long = &H2192

Private Const CATEGORY_BLOCKS        As Long = MAP_LAYER_COUNT + 1
Private Const CATEGORY_TRIGGERS      As Long = MAP_LAYER_COUNT + 2
Private Const CATEGORY_NPCS          As Long = MAP_LAYER_COUNT + 3
Private Const CATEGORY_OBJECTS       As Long = MAP_LAYER_COUNT + 4
Private Const CATEGORY_PARTICLES     As Long = MAP_LAYER_COUNT + 5
Private Const CATEGORY_LIGHTS        As Long = MAP_LAYER_COUNT + 6
Private Const CATEGORY_EXITS         As Long = MAP_LAYER_COUNT + 7
Private Const CATEGORY_COUNT         As Long = MAP_LAYER_COUNT + 7

Private Const CHANGE_ADDED           As Long = 1
Private Const CHANGE_REMOVED         As Long = 2
Private Const CHANGE_MODIFIED        As Long = 3

Private Type tTileSnapshot
    LayerGrh(1 To MAP_LAYER_COUNT) As Long
    Blocked                        As Long
    Trigger                        As Long
    NpcIndex                       As Long
    ObjIndex                       As Long
    ObjAmount                      As Long
    ParticleIndex                  As Long
    LightRange                     As Long
    LightColor                     As Long
    ExitMap                        As Long
    ExitX                          As Long
    ExitY                          As Long
End Type

Private snapshotTiles()  As tTileSnapshot
Private snapshotGeneral() As String
Private snapshotRoute    As String
Private hasSnapshot      As Boolean
Private minimapOutdated  As Boolean

Public Sub TakeMapSnapshot(ByVal mapRoute As String)

        On Error GoTo TakeMapSnapshot_Err

        Dim tileX As Long
        Dim tileY As Long

100     ReDim snapshotTiles(XMinMapSize To XMaxMapSize, YMinMapSize To YMaxMapSize) As tTileSnapshot

102     For tileY = YMinMapSize To YMaxMapSize
104         For tileX = XMinMapSize To XMaxMapSize
106             snapshotTiles(tileX, tileY) = CaptureTile(tileX, tileY)
108         Next tileX
110     Next tileY

112     snapshotGeneral = BuildGeneralValues()
114     snapshotRoute = NormalizeRoute(mapRoute)
116     hasSnapshot = True

        Exit Sub
TakeMapSnapshot_Err:
118     hasSnapshot = False
120     Call RegistrarError(Err.Number, Err.Description, "modMapChangeLog.TakeMapSnapshot", Erl)

End Sub

Public Sub WriteMapChangeLog(ByVal mapRoute As String)

        On Error GoTo WriteMapChangeLog_Err

        Dim changeCounts(1 To CATEGORY_COUNT, 1 To CHANGE_MODIFIED) As Long
        Dim emptyTile        As tTileSnapshot
        Dim currentTile      As tTileSnapshot
        Dim compareWithEmpty As Boolean
        Dim generalChanged   As Boolean
        Dim changedTiles     As Long
        Dim tileX            As Long
        Dim tileY            As Long
        Dim entryText        As String
        Dim categoryIndex    As Long
        Dim categoryLine     As String
        Dim generalLines     As String

        minimapOutdated = False
100     compareWithEmpty = (Not hasSnapshot) Or (NormalizeRoute(mapRoute) <> snapshotRoute)

102     For tileY = YMinMapSize To YMaxMapSize
104         For tileX = XMinMapSize To XMaxMapSize
106             currentTile = CaptureTile(tileX, tileY)

108             If compareWithEmpty Then
110                 If CompareTile(emptyTile, currentTile, changeCounts) Then changedTiles = changedTiles + 1
                Else
112                 If CompareTile(snapshotTiles(tileX, tileY), currentTile, changeCounts) Then changedTiles = changedTiles + 1
                End If
114         Next tileX
116     Next tileY

117     minimapOutdated = HasVisualChanges(changeCounts)
118     generalLines = BuildGeneralChangeLines(compareWithEmpty)
119     generalChanged = compareWithEmpty Or (LenB(generalLines) > 0)

        ' Sin cambios: no se escribe nada
120     If changedTiles = 0 And Not generalChanged Then
122         Call TakeMapSnapshot(mapRoute)
            Exit Sub
        End If

124     entryText = vbCrLf & "## " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbCrLf & vbCrLf
126     entryText = entryText & "**Mapa:** `" & GetFileName(mapRoute) & "`  " & vbCrLf
128     entryText = entryText & "**Nombre:** " & MapDat.map_name & "  " & vbCrLf
130     If changedTiles > 0 Then entryText = entryText & "**Tiles modificados:** " & changedTiles & vbCrLf

132     If compareWithEmpty Then
134         entryText = entryText & vbCrLf & "_Comparado contra un mapa vacío (mapa nuevo o guardado con otro nombre)._" & vbCrLf
        End If

136     entryText = entryText & vbCrLf

138     For categoryIndex = 1 To CATEGORY_COUNT
140         categoryLine = FormatCategoryLine(categoryIndex, changeCounts(categoryIndex, CHANGE_ADDED), changeCounts(categoryIndex, CHANGE_REMOVED), changeCounts(categoryIndex, CHANGE_MODIFIED))
142         If LenB(categoryLine) > 0 Then entryText = entryText & categoryLine & vbCrLf
144     Next categoryIndex

146     entryText = entryText & generalLines

148     Call AppendEntry(mapRoute, entryText)
150     Call TakeMapSnapshot(mapRoute)

        Exit Sub
WriteMapChangeLog_Err:
152     Call RegistrarError(Err.Number, Err.Description, "modMapChangeLog.WriteMapChangeLog", Erl)

End Sub

Public Function IsMinimapOutdated() As Boolean

100     IsMinimapOutdated = minimapOutdated

End Function

Private Function HasVisualChanges(ByRef changeCounts() As Long) As Boolean

        Dim layerIndex As Long
        Dim changeType As Long

100     For changeType = CHANGE_ADDED To CHANGE_MODIFIED
102         If changeCounts(CATEGORY_OBJECTS, changeType) > 0 Or changeCounts(CATEGORY_PARTICLES, changeType) > 0 Then
104             HasVisualChanges = True
                Exit Function
            End If

106         For layerIndex = 1 To MAP_LAYER_COUNT
108             If changeCounts(layerIndex, changeType) > 0 Then
110                 HasVisualChanges = True
                    Exit Function
                End If
112         Next layerIndex
114     Next changeType

End Function

Private Function CaptureTile(ByVal tileX As Long, ByVal tileY As Long) As tTileSnapshot

        Dim layerIndex As Long

100     With MapData(tileX, tileY)
102         For layerIndex = 1 To MAP_LAYER_COUNT
104             CaptureTile.LayerGrh(layerIndex) = .Graphic(layerIndex).grhindex
106         Next layerIndex

108         CaptureTile.Blocked = .Blocked
110         CaptureTile.Trigger = .Trigger
112         CaptureTile.NpcIndex = .NpcIndex
114         CaptureTile.ObjIndex = .objInfo.ObjIndex
116         CaptureTile.ObjAmount = .objInfo.amount
118         CaptureTile.ParticleIndex = .particle_Index
120         CaptureTile.LightRange = .luz.Rango
122         CaptureTile.LightColor = .luz.color
124         CaptureTile.ExitMap = .TileExit.Map
126         CaptureTile.ExitX = .TileExit.X
128         CaptureTile.ExitY = .TileExit.y
        End With

End Function

Private Function CompareTile(ByRef previousTile As tTileSnapshot, ByRef currentTile As tTileSnapshot, ByRef changeCounts() As Long) As Boolean

        Dim layerIndex  As Long
        Dim tileChanged As Boolean

100     For layerIndex = 1 To MAP_LAYER_COUNT
102         Call RegisterChange(changeCounts, layerIndex, previousTile.LayerGrh(layerIndex), currentTile.LayerGrh(layerIndex), False, tileChanged)
104     Next layerIndex

106     Call RegisterChange(changeCounts, CATEGORY_BLOCKS, previousTile.Blocked, currentTile.Blocked, False, tileChanged)
108     Call RegisterChange(changeCounts, CATEGORY_TRIGGERS, previousTile.Trigger, currentTile.Trigger, False, tileChanged)
110     Call RegisterChange(changeCounts, CATEGORY_NPCS, previousTile.NpcIndex, currentTile.NpcIndex, False, tileChanged)
112     Call RegisterChange(changeCounts, CATEGORY_OBJECTS, previousTile.ObjIndex, currentTile.ObjIndex, previousTile.ObjAmount <> currentTile.ObjAmount, tileChanged)
114     Call RegisterChange(changeCounts, CATEGORY_PARTICLES, previousTile.ParticleIndex, currentTile.ParticleIndex, False, tileChanged)
116     Call RegisterChange(changeCounts, CATEGORY_LIGHTS, previousTile.LightRange, currentTile.LightRange, previousTile.LightColor <> currentTile.LightColor, tileChanged)
118     Call RegisterChange(changeCounts, CATEGORY_EXITS, previousTile.ExitMap, currentTile.ExitMap, (previousTile.ExitX <> currentTile.ExitX) Or (previousTile.ExitY <> currentTile.ExitY), tileChanged)

120     CompareTile = tileChanged

End Function

Private Sub RegisterChange(ByRef changeCounts() As Long, ByVal categoryIndex As Long, ByVal previousValue As Long, ByVal currentValue As Long, ByVal extraChanged As Boolean, ByRef tileChanged As Boolean)

100     If previousValue = 0 And currentValue <> 0 Then
102         changeCounts(categoryIndex, CHANGE_ADDED) = changeCounts(categoryIndex, CHANGE_ADDED) + 1
104     ElseIf previousValue <> 0 And currentValue = 0 Then
106         changeCounts(categoryIndex, CHANGE_REMOVED) = changeCounts(categoryIndex, CHANGE_REMOVED) + 1
108     ElseIf previousValue <> 0 And (previousValue <> currentValue Or extraChanged) Then
110         changeCounts(categoryIndex, CHANGE_MODIFIED) = changeCounts(categoryIndex, CHANGE_MODIFIED) + 1
        Else
            Exit Sub
        End If

112     tileChanged = True

End Sub

Private Function FormatCategoryLine(ByVal categoryIndex As Long, ByVal addedCount As Long, ByVal removedCount As Long, ByVal modifiedCount As Long) As String

        Dim detailText As String

100     If addedCount = 0 And removedCount = 0 And modifiedCount = 0 Then Exit Function

102     If addedCount > 0 Then detailText = "+" & addedCount
104     If removedCount > 0 Then detailText = AppendDetail(detailText, "-" & removedCount)
106     If modifiedCount > 0 Then detailText = AppendDetail(detailText, "modificados " & modifiedCount)

108     FormatCategoryLine = "- " & GetCategoryLabel(categoryIndex) & ": " & detailText

End Function

Private Function AppendDetail(ByVal currentText As String, ByVal newPart As String) As String

100     If LenB(currentText) = 0 Then
102         AppendDetail = newPart
        Else
104         AppendDetail = currentText & ", " & newPart
        End If

End Function

Private Function GetCategoryLabel(ByVal categoryIndex As Long) As String

100     Select Case categoryIndex
            Case CATEGORY_BLOCKS
102             GetCategoryLabel = "Bloqueos"
            Case CATEGORY_TRIGGERS
104             GetCategoryLabel = "Triggers"
            Case CATEGORY_NPCS
106             GetCategoryLabel = "NPCs"
            Case CATEGORY_OBJECTS
108             GetCategoryLabel = "Objetos"
            Case CATEGORY_PARTICLES
110             GetCategoryLabel = "Partículas"
            Case CATEGORY_LIGHTS
112             GetCategoryLabel = "Luces"
            Case CATEGORY_EXITS
114             GetCategoryLabel = "Traslados"
            Case Else
116             GetCategoryLabel = "Capa " & categoryIndex
        End Select

End Function

Private Function BuildGeneralValues() As String()

        Dim generalValues() As String

100     ReDim generalValues(1 To GENERAL_FIELD_COUNT) As String

102     With MapDat
104         generalValues(1) = .map_name
106         generalValues(2) = .InviCata_mode
108         generalValues(3) = .restrict_mode
110         generalValues(4) = .music_numberHi
112         generalValues(5) = .music_numberLow
114         generalValues(6) = .Seguro
116         generalValues(7) = .zone
118         generalValues(8) = .terrain
120         generalValues(9) = .ambient
122         generalValues(10) = .base_light
124         generalValues(11) = .letter_grh
126         generalValues(12) = .level
128         generalValues(13) = .extra2
130         generalValues(14) = .salida
132         generalValues(15) = .lluvia
134         generalValues(16) = .nieve
136         generalValues(17) = .niebla
        End With

138     BuildGeneralValues = generalValues

End Function

Private Function BuildGeneralChangeLines(ByVal compareWithEmpty As Boolean) As String

        On Error GoTo BuildGeneralChangeLines_Err

        Dim currentValues() As String
        Dim fieldIndex      As Long

100     If compareWithEmpty Then Exit Function

102     currentValues = BuildGeneralValues()

104     For fieldIndex = 1 To GENERAL_FIELD_COUNT
106         If currentValues(fieldIndex) <> snapshotGeneral(fieldIndex) Then
108             BuildGeneralChangeLines = BuildGeneralChangeLines & "- " & GetGeneralFieldLabel(fieldIndex) & ": " & _
                                          FormatGeneralValue(snapshotGeneral(fieldIndex)) & " " & ChrW$(ARROW_CHAR_CODE) & " " & _
                                          FormatGeneralValue(currentValues(fieldIndex)) & vbCrLf
            End If
110     Next fieldIndex

        Exit Function
BuildGeneralChangeLines_Err:
112     Call RegistrarError(Err.Number, Err.Description, "modMapChangeLog.BuildGeneralChangeLines", Erl)

End Function

Private Function GetGeneralFieldLabel(ByVal fieldIndex As Long) As String

100     Select Case fieldIndex
            Case 1
102             GetGeneralFieldLabel = "Nombre"
            Case 2
104             GetGeneralFieldLabel = "InviCata"
            Case 3
106             GetGeneralFieldLabel = "Restricción"
            Case 4
108             GetGeneralFieldLabel = "Música MP3"
            Case 5
110             GetGeneralFieldLabel = "Música OGG"
            Case 6
112             GetGeneralFieldLabel = "Seguro"
            Case 7
114             GetGeneralFieldLabel = "Zona"
            Case 8
116             GetGeneralFieldLabel = "Terreno"
            Case 9
118             GetGeneralFieldLabel = "Sonido ambiente"
            Case 10
120             GetGeneralFieldLabel = "Luz base"
            Case 11
122             GetGeneralFieldLabel = "Gráfico de cartel"
            Case 12
124             GetGeneralFieldLabel = "Nivel"
            Case 13
126             GetGeneralFieldLabel = "Extra2"
            Case 14
128             GetGeneralFieldLabel = "Salida"
            Case 15
130             GetGeneralFieldLabel = "Lluvia"
            Case 16
132             GetGeneralFieldLabel = "Nieve"
            Case 17
134             GetGeneralFieldLabel = "Niebla"
        End Select

End Function

Private Function FormatGeneralValue(ByVal fieldValue As String) As String

100     If LenB(fieldValue) = 0 Then
102         FormatGeneralValue = "(vacío)"
        Else
104         FormatGeneralValue = fieldValue
        End If

End Function

Private Sub AppendEntry(ByVal mapRoute As String, ByVal entryText As String)

        On Error GoTo AppendEntry_Err

        Dim folderPath As String
        Dim logPath    As String
        Dim fileName   As String

100     folderPath = GetParentFolder(mapRoute) & CHANGE_LOG_FOLDER
102     If LenB(Dir$(folderPath, vbDirectory)) = 0 Then Call MkDir(folderPath)

104     fileName = GetFileName(mapRoute)
106     If InStrRev(fileName, ".") > 0 Then fileName = Left$(fileName, InStrRev(fileName, ".") - 1)
108     logPath = folderPath & "\" & fileName & CHANGE_LOG_EXTENSION

110     If LenB(Dir$(logPath)) = 0 Then entryText = "# Registro de cambios - " & fileName & vbCrLf & entryText

112     Call AppendUtf8Text(logPath, entryText)

        Exit Sub
AppendEntry_Err:
114     Call RegistrarError(Err.Number, Err.Description, "modMapChangeLog.AppendEntry", Erl)

End Sub

Private Sub AppendUtf8Text(ByVal filePath As String, ByVal textValue As String)

        On Error GoTo AppendUtf8Text_Err

        Dim byteCount  As Long
        Dim textBytes() As Byte
        Dim fileNumber As Integer

100     If LenB(textValue) = 0 Then Exit Sub

102     byteCount = WideCharToMultiByte(CP_UTF8, 0, StrPtr(textValue), Len(textValue), ByVal 0&, 0, 0, 0)
104     If byteCount <= 0 Then Exit Sub

106     ReDim textBytes(0 To byteCount - 1) As Byte
108     Call WideCharToMultiByte(CP_UTF8, 0, StrPtr(textValue), Len(textValue), textBytes(0), byteCount, 0, 0)

110     fileNumber = FreeFile
112     Open filePath For Binary Access Write As #fileNumber
114     Put #fileNumber, LOF(fileNumber) + 1, textBytes
116     Close #fileNumber

        Exit Sub
AppendUtf8Text_Err:
118     If fileNumber <> 0 Then Close #fileNumber
120     Call RegistrarError(Err.Number, Err.Description, "modMapChangeLog.AppendUtf8Text", Erl)

End Sub

Private Function GetParentFolder(ByVal filePath As String) As String

100     GetParentFolder = Left$(filePath, InStrRev(filePath, "\"))

End Function

Private Function GetFileName(ByVal filePath As String) As String

100     GetFileName = mid$(filePath, InStrRev(filePath, "\") + 1)

End Function

Private Function NormalizeRoute(ByVal mapRoute As String) As String
        Dim dotPosition   As Long
        Dim slashPosition As Long

100     dotPosition = InStrRev(mapRoute, ".")
102     slashPosition = InStrRev(mapRoute, "\")

104     If dotPosition > slashPosition Then mapRoute = Left$(mapRoute, dotPosition - 1)

106     NormalizeRoute = LCase$(mapRoute)
End Function

