Attribute VB_Name = "modTerrain"
' ======= modTerrain.bas =======
Option Explicit

' Si querés, reemplazá esto por carga desde INI/CSV.
' Claves en minúscula.
Private Function TerrainNameTable(ByVal key As String) As Long
    key = LCase$(Trim$(key))
    Select Case key
        Case "", "desconocido": TerrainNameTable = 0
        Case "bosque":          TerrainNameTable = 1
        Case "desierto":        TerrainNameTable = 2
        Case "nieve":           TerrainNameTable = 3
        Case "ciudad":          TerrainNameTable = 4
        Case "pantano":         TerrainNameTable = 5
        ' >>> agrega aquí los nombres reales que uses <<<
        Case Else:              TerrainNameTable = 0
    End Select
End Function

Public Function ParseTerrainToId(ByVal raw As String) As Long
    Dim s As String
    s = Trim$(raw)
    If LenB(s) = 0 Then
        ParseTerrainToId = 0
    ElseIf IsNumeric(s) Then
        ParseTerrainToId = CLng(s)
    Else
        ParseTerrainToId = TerrainNameTable(s)
    End If
End Function

Public Function TerrainIdToName(ByVal id As Long) As String
    ' Sólo si aún necesitás mostrar el nombre en UI
    Select Case id
        Case 0: TerrainIdToName = "Desconocido"
        Case 1: TerrainIdToName = "Bosque"
        Case 2: TerrainIdToName = "Desierto"
        Case 3: TerrainIdToName = "Nieve"
        Case 4: TerrainIdToName = "Ciudad"
        Case 5: TerrainIdToName = "Pantano"
        ' >>> espejá los IDs de arriba <<<
        Case Else: TerrainIdToName = "Desconocido"
    End Select
End Function

