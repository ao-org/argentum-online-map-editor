Attribute VB_Name = "modMapSQLiteIndex"
Option Explicit

Private Type tMapIndexStats
    Maps As Long
    NPCs As Long
    Objects As Long
    Exits As Long
    Blocks As Long
    Triggers As Long
    Graphics As Long
    Errors As Long
End Type

Private mSqlFile As Integer
Private mStats As tMapIndexStats
Private mOriginalFormatoIAO As Boolean
Private mOriginalMapFile As String

Public Sub ExportarIndiceSQLite(Optional ByVal MapsPath As String = vbNullString, Optional ByVal SQLitePath As String = vbNullString, Optional ByVal Silent As Boolean = False)

        On Error GoTo ExportarIndiceSQLite_Err

        Dim scriptPath As String
        Dim batchPath  As String
        Dim message    As String
        Dim sqliteOk   As Boolean

If LenB(MapsPath) = 0 Then MapsPath = PATH_Save
If LenB(MapsPath) = 0 Then MapsPath = App.Path & "\..\Mapas\"
MapsPath = EnsureTrailingBackslash(MapsPath)

If LenB(SQLitePath) = 0 Then SQLitePath = DefaultSQLitePath()
scriptPath = Left$(SQLitePath, Len(SQLitePath) - Len(GetFileExtension(SQLitePath))) & "sql"
batchPath = Left$(SQLitePath, Len(SQLitePath) - Len(GetFileExtension(SQLitePath))) & "bat"

mOriginalFormatoIAO = FormatoIAO
mOriginalMapFile = CurrentMapFileName()
If Not GuardCurrentMapForIndex(Silent) Then Exit Sub
ResetStats

mSqlFile = FreeFile
Open scriptPath For Output As #mSqlFile
WriteSQLiteSchema True

IndexMapsByExtension MapsPath, "csm"
IndexMapsByExtension MapsPath, "map"

WriteSQLiteFooter
Close #mSqlFile
mSqlFile = 0

sqliteOk = RebuildSQLiteDatabaseAtomically(SQLitePath, scriptPath, batchPath)

RestoreOriginalMap
FormatoIAO = mOriginalFormatoIAO

message = "Indice de mapas finalizado." & vbCrLf & vbCrLf & _
                "Mapas procesados: " & mStats.Maps & vbCrLf & _
                "NPCs encontrados: " & mStats.NPCs & vbCrLf & _
                "Objetos encontrados: " & mStats.Objects & vbCrLf & _
                "Salidas encontradas: " & mStats.Exits & vbCrLf & _
                "Bloqueos encontrados: " & mStats.Blocks & vbCrLf & _
                "Triggers encontrados: " & mStats.Triggers & vbCrLf & _
                "GRHs usados por mapa: " & mStats.Graphics & vbCrLf & _
                "Errores: " & mStats.Errors & vbCrLf & vbCrLf & _
                "SQL generado: " & scriptPath

If sqliteOk Then
    message = message & vbCrLf & "SQLite generado: " & SQLitePath
        Else
    message = message & vbCrLf & vbCrLf & _
                    "No se pudo ejecutar sqlite3.exe automaticamente." & vbCrLf & _
                    "Coloque sqlite3.exe junto al WorldEditor o en el PATH y vuelva a ejecutar."
        End If

If Not Silent Then MsgBox message, vbInformation, "Indice SQLite de mapas"
        Exit Sub

ExportarIndiceSQLite_Err:
If mSqlFile <> 0 Then Close #mSqlFile
FormatoIAO = mOriginalFormatoIAO
Call RegistrarError(Err.Number, Err.Description, "modMapSQLiteIndex.ExportarIndiceSQLite", Erl)
If Not Silent Then MsgBox "Error al generar el indice SQLite: " & Err.Description, vbExclamation, "Indice SQLite de mapas"

End Sub

Public Sub ActualizarMapaActualEnSQLite(ByVal SavedMapPath As String, Optional ByVal Silent As Boolean = True)

        On Error GoTo ActualizarMapaActualEnSQLite_Err

        Dim mapPath    As String
        Dim sqlitePath As String
        Dim scriptPath As String
        Dim batchPath  As String
        Dim sqliteOk   As Boolean

If Not MapaCargado Then Exit Sub

mapPath = NormalizeSavedMapPath(SavedMapPath)
sqlitePath = DefaultSQLitePath()
scriptPath = Left$(sqlitePath, Len(sqlitePath) - Len(GetFileExtension(sqlitePath))) & "update.sql"
batchPath = Left$(sqlitePath, Len(sqlitePath) - Len(GetFileExtension(sqlitePath))) & "update.bat"

ResetStats
mSqlFile = FreeFile
Open scriptPath For Output As #mSqlFile
WriteSQLiteSchema False
Print #mSqlFile, "BEGIN TRANSACTION;"
WriteDeleteMapRows MapIdFromFileName(mapPath), GetFileNameOnly(mapPath)
WriteLoadedMap mapPath, MapIdFromFileName(mapPath)
WriteSQLiteFooter
Close #mSqlFile
mSqlFile = 0

sqliteOk = UpdateSQLiteDatabaseAtomically(sqlitePath, scriptPath, batchPath)

If Not sqliteOk Then
    Call RegistrarError(vbObjectError + 514, "No se pudo actualizar " & sqlitePath & " con " & scriptPath, "modMapSQLiteIndex.ActualizarMapaActualEnSQLite", Erl)
End If

If Not Silent Then
    If sqliteOk Then
        MsgBox "Indice SQLite actualizado para " & GetFileNameOnly(mapPath) & ".", vbInformation, "Indice SQLite de mapas"
    Else
        MsgBox "No se pudo actualizar map_content.sqlite. Verifique que sqlite3.exe este disponible.", vbExclamation, "Indice SQLite de mapas"
    End If
End If

Exit Sub

ActualizarMapaActualEnSQLite_Err:
If mSqlFile <> 0 Then Close #mSqlFile
Call RegistrarError(Err.Number, Err.Description, "modMapSQLiteIndex.ActualizarMapaActualEnSQLite", Erl)
If Not Silent Then MsgBox "Error al actualizar el indice SQLite: " & Err.Description, vbExclamation, "Indice SQLite de mapas"

End Sub

Private Sub IndexMapsByExtension(ByVal MapsPath As String, ByVal Extension As String)

        On Error GoTo IndexMapsByExtension_Err

        Dim fso        As Object
        Dim folder     As Object
        Dim fileObj    As Object
        Dim fileName   As String

Set fso = CreateObject("Scripting.FileSystemObject")
If Not fso.FolderExists(MapsPath) Then
    mStats.Errors = mStats.Errors + 1
    WriteIndexError MapsPath, "La carpeta de mapas no existe"
            Exit Sub
        End If

Set folder = fso.GetFolder(MapsPath)
For Each fileObj In folder.Files
    fileName = fileObj.Name
    If ShouldIndexMap(fileName, Extension) Then IndexSingleMap CStr(fileObj.Path), Extension
Next
        Exit Sub

IndexMapsByExtension_Err:
mStats.Errors = mStats.Errors + 1
WriteIndexError MapsPath & "*." & Extension, Err.Description
Err.Clear

End Sub

Private Function ShouldIndexMap(ByVal fileName As String, ByVal Extension As String) As Boolean

If LCase$(GetFileExtension(fileName)) <> LCase$(Extension) Then Exit Function
If LCase$(fileName) = "map_content.sqlite" Then Exit Function
ShouldIndexMap = True

End Function

Private Sub IndexSingleMap(ByVal fullPath As String, ByVal Extension As String)

        On Error GoTo IndexSingleMap_Err

        Dim mapId As Long

FormatoIAO = (LCase$(Extension) = "csm")
If FormatoIAO Then
    ResetMapInfoForFastIndex
    If Not Load_Map_Data_CSM_Fast(fullPath, False, True) Then Err.Raise vbObjectError + 513, "modMapSQLiteIndex.IndexSingleMap", "No se pudo cargar el mapa CSM"
Else
    Call modMapIO.NuevoMapa
    DoEvents
    Call modMapIO.AbrirMapa(fullPath)
End If
mapId = MapIdFromFileName(fullPath)
WriteLoadedMap fullPath, mapId
mStats.Maps = mStats.Maps + 1
        Exit Sub

IndexSingleMap_Err:
mStats.Errors = mStats.Errors + 1
WriteIndexError fullPath, Err.Description
Err.Clear

End Sub

Private Sub ResetMapInfoForFastIndex()

MapInfo.MapVersion = 0
MapInfo.name = "Nuevo Mapa"
MapInfo.Music = 0
MapInfo.PK = 0
MapInfo.MagiaSinEfecto = 0
MapInfo.InviSinEfecto = 0
MapInfo.ResuSinEfecto = 0
MapInfo.Terreno = "BOSQUE"
MapInfo.Zona = "CAMPO"
MapInfo.Restringir = "No"
MapInfo.NoEncriptarMP = 0
MapInfo.invicata = 0
MapInfo.Light = vbNullString
MapInfo.Changed = 0

End Sub

Private Sub WriteSQLiteSchema(ByVal DropExistingTables As Boolean)

Print #mSqlFile, "PRAGMA foreign_keys = OFF;"
Print #mSqlFile, "PRAGMA journal_mode = MEMORY;"
Print #mSqlFile, "PRAGMA synchronous = OFF;"

If DropExistingTables Then
    Print #mSqlFile, "BEGIN TRANSACTION;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_index_errors;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_graphics;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_triggers;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_blocks;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_object_details;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_npc_details;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_flags;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_exits;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_objects;"
    Print #mSqlFile, "DROP TABLE IF EXISTS map_npcs;"
    Print #mSqlFile, "DROP TABLE IF EXISTS maps;"
End If

Print #mSqlFile, "CREATE TABLE IF NOT EXISTS maps (map_id INTEGER, file_name TEXT NOT NULL, file_path TEXT NOT NULL, map_name TEXT, terrain TEXT, zone TEXT, music TEXT, pk INTEGER, restrict_mode TEXT, format TEXT, PRIMARY KEY (map_id, file_name));"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_npcs (id INTEGER PRIMARY KEY AUTOINCREMENT, map_id INTEGER NOT NULL, file_name TEXT NOT NULL, x INTEGER NOT NULL, y INTEGER NOT NULL, npc_id INTEGER NOT NULL, npc_name TEXT, npc_desc TEXT, give_exp INTEGER, give_gold INTEGER, min_hp INTEGER, max_hp INTEGER);"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_objects (id INTEGER PRIMARY KEY AUTOINCREMENT, map_id INTEGER NOT NULL, file_name TEXT NOT NULL, x INTEGER NOT NULL, y INTEGER NOT NULL, obj_id INTEGER NOT NULL, obj_name TEXT, amount INTEGER, obj_type INTEGER, info TEXT, subtype INTEGER);"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_exits (id INTEGER PRIMARY KEY AUTOINCREMENT, map_id INTEGER NOT NULL, file_name TEXT NOT NULL, x INTEGER NOT NULL, y INTEGER NOT NULL, to_map INTEGER NOT NULL, to_x INTEGER NOT NULL, to_y INTEGER NOT NULL);"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_index_errors (id INTEGER PRIMARY KEY AUTOINCREMENT, file_path TEXT NOT NULL, error_message TEXT NOT NULL);"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_flags (map_id INTEGER, file_name TEXT NOT NULL, map_version INTEGER, magia_sin_efecto INTEGER, invi_sin_efecto INTEGER, resu_sin_efecto INTEGER, no_encriptar_mp INTEGER, invicata INTEGER, light TEXT, PRIMARY KEY (map_id, file_name));"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_npc_details (id INTEGER PRIMARY KEY AUTOINCREMENT, map_id INTEGER NOT NULL, file_name TEXT NOT NULL, x INTEGER NOT NULL, y INTEGER NOT NULL, npc_id INTEGER NOT NULL, body INTEGER, body_idle INTEGER, head INTEGER, heading INTEGER, max_hit INTEGER, min_hit INTEGER, attack_power INTEGER, evasion_power INTEGER);"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_object_details (id INTEGER PRIMARY KEY AUTOINCREMENT, map_id INTEGER NOT NULL, file_name TEXT NOT NULL, x INTEGER NOT NULL, y INTEGER NOT NULL, obj_id INTEGER NOT NULL, obj_grh_index INTEGER, obj_grh_secondary INTEGER, obj_text TEXT, obj_closed INTEGER, obj_key INTEGER, ropaje INTEGER, weapon_anim INTEGER, shield_anim INTEGER, tile_obj_grh INTEGER);"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_blocks (id INTEGER PRIMARY KEY AUTOINCREMENT, map_id INTEGER NOT NULL, file_name TEXT NOT NULL, x INTEGER NOT NULL, y INTEGER NOT NULL, blocked INTEGER NOT NULL);"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_triggers (id INTEGER PRIMARY KEY AUTOINCREMENT, map_id INTEGER NOT NULL, file_name TEXT NOT NULL, x INTEGER NOT NULL, y INTEGER NOT NULL, trigger INTEGER NOT NULL);"
Print #mSqlFile, "CREATE TABLE IF NOT EXISTS map_graphics (id INTEGER PRIMARY KEY AUTOINCREMENT, map_id INTEGER NOT NULL, file_name TEXT NOT NULL, grh_index INTEGER NOT NULL, usage_count INTEGER NOT NULL);"

End Sub

Private Sub WriteDeleteMapRows(ByVal mapId As Long, ByVal fileName As String)

        Dim whereClause As String

If mapId > 0 Then
    whereClause = "map_id = " & mapId
Else
    whereClause = "file_name = " & SqlText(fileName)
End If

Print #mSqlFile, "DELETE FROM map_flags WHERE " & whereClause & ";"
Print #mSqlFile, "DELETE FROM map_npc_details WHERE " & whereClause & ";"
Print #mSqlFile, "DELETE FROM map_object_details WHERE " & whereClause & ";"
Print #mSqlFile, "DELETE FROM map_blocks WHERE " & whereClause & ";"
Print #mSqlFile, "DELETE FROM map_triggers WHERE " & whereClause & ";"
Print #mSqlFile, "DELETE FROM map_graphics WHERE " & whereClause & ";"
Print #mSqlFile, "DELETE FROM map_npcs WHERE " & whereClause & ";"
Print #mSqlFile, "DELETE FROM map_objects WHERE " & whereClause & ";"
Print #mSqlFile, "DELETE FROM map_exits WHERE " & whereClause & ";"
Print #mSqlFile, "DELETE FROM maps WHERE " & whereClause & ";"

End Sub

Private Sub WriteSQLiteFooter()

Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_maps_map_id ON maps(map_id);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_npcs_npc_id ON map_npcs(npc_id);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_npcs_map_id ON map_npcs(map_id);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_objects_obj_id ON map_objects(obj_id);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_objects_map_id ON map_objects(map_id);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_exits_map_id ON map_exits(map_id);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_exits_to_map ON map_exits(to_map);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_graphics_grh_index ON map_graphics(grh_index);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_graphics_map_id ON map_graphics(map_id);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_blocks_map_id ON map_blocks(map_id);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_triggers_trigger ON map_triggers(trigger);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_object_details_grh ON map_object_details(obj_grh_index);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_object_details_grh_sec ON map_object_details(obj_grh_secondary);"
Print #mSqlFile, "CREATE INDEX IF NOT EXISTS idx_map_object_details_tile_grh ON map_object_details(tile_obj_grh);"
Print #mSqlFile, "COMMIT;"

End Sub

Private Sub WriteLoadedMap(ByVal fullPath As String, ByVal mapId As Long)

        On Error GoTo WriteLoadedMap_Err

        Dim X        As Integer
        Dim Y        As Integer
        Dim fileName As String
        Dim fmt      As String
        Dim layer    As Byte
        Dim grhUsage As Object

fileName = GetFileNameOnly(fullPath)
fmt = UCase$(GetFileExtension(fullPath))
Set grhUsage = CreateObject("Scripting.Dictionary")

Print #mSqlFile, "INSERT INTO maps (map_id, file_name, file_path, map_name, terrain, zone, music, pk, restrict_mode, format) VALUES (" & _
                        mapId & ", " & SqlText(fileName) & ", " & SqlText(fullPath) & ", " & SqlText(MapInfo.name) & ", " & _
                        SqlText(MapInfo.Terreno) & ", " & SqlText(MapInfo.Zona) & ", " & SqlText(MapInfo.Music) & ", " & _
                        CLng(MapInfo.PK) & ", " & SqlText(MapInfo.Restringir) & ", " & SqlText(fmt) & ");"

WriteMapFlags mapId, fileName

For Y = YMinMapSize To YMaxMapSize
    For X = XMinMapSize To XMaxMapSize
        With MapData(X, Y)
            If .npcIndex > 0 Then WriteNpcRow mapId, fileName, X, Y, .npcIndex
            If .OBJInfo.objindex > 0 Then WriteObjectRow mapId, fileName, X, Y, .OBJInfo.objindex, .OBJInfo.Amount
            If .TileExit.Map <> 0 Then WriteExitRow mapId, fileName, X, Y, .TileExit.Map, .TileExit.X, .TileExit.Y
            If .Blocked <> 0 Then WriteBlockRow mapId, fileName, X, Y, .Blocked
            If .Trigger <> 0 Then WriteTriggerRow mapId, fileName, X, Y, .Trigger
            For layer = 1 To 8
                If .Graphic(layer).grhindex > 0 Then AddGraphicUsage grhUsage, .Graphic(layer).grhindex
            Next layer
            If .ObjGrh.grhindex > 0 Then AddGraphicUsage grhUsage, .ObjGrh.grhindex
            If .OBJInfo.objindex > 0 Then AddObjectGraphicUsage grhUsage, .OBJInfo.objindex
                End With
    Next X
Next Y

WriteGraphicUsageRows mapId, fileName, grhUsage
        Exit Sub

WriteLoadedMap_Err:
mStats.Errors = mStats.Errors + 1
WriteIndexError fullPath, Err.Description
Err.Clear

End Sub

Private Sub WriteNpcRow(ByVal mapId As Long, ByVal fileName As String, ByVal X As Integer, ByVal Y As Integer, ByVal npcId As Integer)

        Dim npcName As String
        Dim npcDesc As String
        Dim giveExp As Long
        Dim giveGold As Long
        Dim minHp   As Long
        Dim maxHp   As Long

If npcId > 0 And npcId <= NumNPCs Then
    npcName = NpcData(npcId).name
    npcDesc = NpcData(npcId).Desc
    giveExp = NpcData(npcId).GiveExp
    giveGold = NpcData(npcId).GiveGld
    minHp = NpcData(npcId).MinHP
    maxHp = NpcData(npcId).MaxHP
        End If

Print #mSqlFile, "INSERT INTO map_npcs (map_id, file_name, x, y, npc_id, npc_name, npc_desc, give_exp, give_gold, min_hp, max_hp) VALUES (" & _
                        mapId & ", " & SqlText(fileName) & ", " & X & ", " & Y & ", " & npcId & ", " & _
                        SqlText(npcName) & ", " & SqlText(npcDesc) & ", " & giveExp & ", " & giveGold & ", " & minHp & ", " & maxHp & ");"
mStats.NPCs = mStats.NPCs + 1
WriteNpcDetailRow mapId, fileName, X, Y, npcId

End Sub

Private Sub WriteObjectRow(ByVal mapId As Long, ByVal fileName As String, ByVal X As Integer, ByVal Y As Integer, ByVal objId As Integer, ByVal amount As Integer)

        Dim objName As String
        Dim objType As Integer
        Dim objInfo As String
        Dim subtype As Byte

If objId > 0 And objId <= NumOBJs Then
    objName = ObjData(objId).name
    objType = ObjData(objId).ObjType
    objInfo = ObjData(objId).info
    subtype = ObjData(objId).Subtipo
        End If

Print #mSqlFile, "INSERT INTO map_objects (map_id, file_name, x, y, obj_id, obj_name, amount, obj_type, info, subtype) VALUES (" & _
                        mapId & ", " & SqlText(fileName) & ", " & X & ", " & Y & ", " & objId & ", " & _
                        SqlText(objName) & ", " & amount & ", " & objType & ", " & SqlText(objInfo) & ", " & subtype & ");"
mStats.Objects = mStats.Objects + 1
WriteObjectDetailRow mapId, fileName, X, Y, objId, MapData(X, Y).ObjGrh.grhindex

End Sub

Private Sub WriteExitRow(ByVal mapId As Long, ByVal fileName As String, ByVal X As Integer, ByVal Y As Integer, ByVal toMap As Integer, ByVal toX As Integer, ByVal toY As Integer)

Print #mSqlFile, "INSERT INTO map_exits (map_id, file_name, x, y, to_map, to_x, to_y) VALUES (" & _
                        mapId & ", " & SqlText(fileName) & ", " & X & ", " & Y & ", " & toMap & ", " & toX & ", " & toY & ");"
mStats.Exits = mStats.Exits + 1

End Sub


Private Sub WriteMapFlags(ByVal mapId As Long, ByVal fileName As String)

Print #mSqlFile, "INSERT INTO map_flags (map_id, file_name, map_version, magia_sin_efecto, invi_sin_efecto, resu_sin_efecto, no_encriptar_mp, invicata, light) VALUES (" & _
                        mapId & ", " & SqlText(fileName) & ", " & MapInfo.MapVersion & ", " & _
                        MapInfo.MagiaSinEfecto & ", " & MapInfo.InviSinEfecto & ", " & MapInfo.ResuSinEfecto & ", " & _
                        MapInfo.NoEncriptarMP & ", " & MapInfo.invicata & ", " & SqlText(MapInfo.Light) & ");"

End Sub

Private Sub WriteNpcDetailRow(ByVal mapId As Long, ByVal fileName As String, ByVal X As Integer, ByVal Y As Integer, ByVal npcId As Integer)

        Dim body         As Integer
        Dim bodyIdle     As Integer
        Dim head         As Integer
        Dim heading      As Byte
        Dim maxHit       As Long
        Dim minHit       As Long
        Dim attackPower  As Integer
        Dim evasionPower As Integer

If npcId > 0 And npcId <= NumNPCs Then
    body = NpcData(npcId).Body
    bodyIdle = NpcData(npcId).BodyIdle
    head = NpcData(npcId).Head
    heading = NpcData(npcId).Heading
    maxHit = NpcData(npcId).MaxHIT
    minHit = NpcData(npcId).MinHIT
    attackPower = NpcData(npcId).PoderAtaque
    evasionPower = NpcData(npcId).PoderEvasion
        End If

Print #mSqlFile, "INSERT INTO map_npc_details (map_id, file_name, x, y, npc_id, body, body_idle, head, heading, max_hit, min_hit, attack_power, evasion_power) VALUES (" & _
                        mapId & ", " & SqlText(fileName) & ", " & X & ", " & Y & ", " & npcId & ", " & _
                        body & ", " & bodyIdle & ", " & head & ", " & heading & ", " & maxHit & ", " & minHit & ", " & _
                        attackPower & ", " & evasionPower & ");"

End Sub

Private Sub WriteObjectDetailRow(ByVal mapId As Long, ByVal fileName As String, ByVal X As Integer, ByVal Y As Integer, ByVal objId As Integer, ByVal tileObjGrh As Long)

        Dim objGrh       As Long
        Dim objGrhSec    As Integer
        Dim objText      As String
        Dim objClosed    As Byte
        Dim objKey       As Integer
        Dim ropaje       As Integer
        Dim weaponAnim   As Integer
        Dim shieldAnim   As Integer

If objId > 0 And objId <= NumOBJs Then
    objGrh = ObjData(objId).grhindex
    objGrhSec = ObjData(objId).GrhSecundario
    objText = ObjData(objId).texto
    objClosed = ObjData(objId).Cerrada
    objKey = ObjData(objId).clave
    ropaje = ObjData(objId).Ropaje
    weaponAnim = ObjData(objId).WeaponAnim
    shieldAnim = ObjData(objId).ShieldAnim
        End If

Print #mSqlFile, "INSERT INTO map_object_details (map_id, file_name, x, y, obj_id, obj_grh_index, obj_grh_secondary, obj_text, obj_closed, obj_key, ropaje, weapon_anim, shield_anim, tile_obj_grh) VALUES (" & _
                        mapId & ", " & SqlText(fileName) & ", " & X & ", " & Y & ", " & objId & ", " & _
                        objGrh & ", " & objGrhSec & ", " & SqlText(objText) & ", " & objClosed & ", " & objKey & ", " & _
                        ropaje & ", " & weaponAnim & ", " & shieldAnim & ", " & tileObjGrh & ");"

End Sub

Private Sub WriteBlockRow(ByVal mapId As Long, ByVal fileName As String, ByVal X As Integer, ByVal Y As Integer, ByVal blocked As Byte)

Print #mSqlFile, "INSERT INTO map_blocks (map_id, file_name, x, y, blocked) VALUES (" & _
                        mapId & ", " & SqlText(fileName) & ", " & X & ", " & Y & ", " & blocked & ");"
mStats.Blocks = mStats.Blocks + 1

End Sub

Private Sub WriteTriggerRow(ByVal mapId As Long, ByVal fileName As String, ByVal X As Integer, ByVal Y As Integer, ByVal trigger As Integer)

Print #mSqlFile, "INSERT INTO map_triggers (map_id, file_name, x, y, trigger) VALUES (" & _
                        mapId & ", " & SqlText(fileName) & ", " & X & ", " & Y & ", " & trigger & ");"
mStats.Triggers = mStats.Triggers + 1

End Sub

Private Sub AddGraphicUsage(ByVal grhUsage As Object, ByVal grhIndex As Long)

        Dim key As String

key = CStr(grhIndex)
If grhUsage.Exists(key) Then
    grhUsage(key) = CLng(grhUsage(key)) + 1
Else
    grhUsage.Add key, 1
End If

End Sub


Private Sub AddObjectGraphicUsage(ByVal grhUsage As Object, ByVal objId As Integer)

        Dim objGrh    As Long
        Dim objGrhSec As Integer

If objId <= 0 Or objId > NumOBJs Then Exit Sub

objGrh = ObjData(objId).grhindex
objGrhSec = ObjData(objId).GrhSecundario

If objGrh > 0 Then AddGraphicUsage grhUsage, objGrh
If objGrhSec > 0 Then AddGraphicUsage grhUsage, objGrhSec

End Sub

Private Sub WriteGraphicUsageRows(ByVal mapId As Long, ByVal fileName As String, ByVal grhUsage As Object)

        Dim key As Variant

For Each key In grhUsage.Keys
    Print #mSqlFile, "INSERT INTO map_graphics (map_id, file_name, grh_index, usage_count) VALUES (" & _
                            mapId & ", " & SqlText(fileName) & ", " & CLng(key) & ", " & CLng(grhUsage(key)) & ");"
    mStats.Graphics = mStats.Graphics + 1
Next key

End Sub

Private Sub WriteIndexError(ByVal fullPath As String, ByVal errorMessage As String)

If mSqlFile = 0 Then Exit Sub
Print #mSqlFile, "INSERT INTO map_index_errors (file_path, error_message) VALUES (" & SqlText(fullPath) & ", " & SqlText(errorMessage) & ");"

End Sub


Private Function GuardCurrentMapForIndex(ByVal Silent As Boolean) As Boolean

        Dim response  As VbMsgBoxResult
        Dim savePath  As String
        Dim savedPath As String

GuardCurrentMapForIndex = True
If Not MapaCargado Then Exit Function
If MapInfo.Changed <> 1 Then Exit Function

savePath = mOriginalMapFile

If Silent Then
    GuardCurrentMapForIndex = False
    Exit Function
End If

response = MsgBox("El mapa actual tiene cambios sin guardar." & vbCrLf & _
                        "El indice SQLite debe abrir otros mapas y se perderan esos cambios si continua sin guardarlos." & vbCrLf & vbCrLf & _
                        "Si: guardar el mapa y continuar." & vbCrLf & _
                        "No: continuar sin guardar los cambios." & vbCrLf & _
                        "Cancelar: no generar el indice.", _
                        vbExclamation + vbYesNoCancel, "Indice SQLite de mapas")

Select Case response
    Case vbYes
        If LenB(savePath) > 0 Then
            savedPath = modMapIO.GuardarMapa(savePath)
        Else
            savedPath = modMapIO.GuardarMapa
        End If
        GuardCurrentMapForIndex = (MapInfo.Changed <> 1)
        If GuardCurrentMapForIndex Then
            mOriginalMapFile = savedPath
            If LenB(mOriginalMapFile) = 0 Then mOriginalMapFile = CurrentMapFileName()
            If LenB(mOriginalMapFile) = 0 Then mOriginalMapFile = savePath
        Else
            MsgBox "No se pudo guardar el mapa actual. No se generara el indice SQLite.", vbExclamation, "Indice SQLite de mapas"
        End If
    Case vbNo
        GuardCurrentMapForIndex = True
    Case Else
        GuardCurrentMapForIndex = False
End Select

End Function


Private Function UpdateSQLiteDatabaseAtomically(ByVal SQLitePath As String, ByVal scriptPath As String, ByVal batchPath As String) As Boolean

        On Error GoTo UpdateSQLiteDatabaseAtomically_Err

        Dim tempPath As String

If LenB(SQLitePath) = 0 Then Exit Function
If Not FileExist(SQLitePath, vbNormal Or vbArchive) Then
    UpdateSQLiteDatabaseAtomically = BuildSQLiteDatabase(SQLitePath, scriptPath, batchPath)
            Exit Function
        End If

tempPath = SQLitePath & ".update.tmp"
If FileExist(tempPath, vbNormal Or vbArchive) Then Kill tempPath
FileCopy SQLitePath, tempPath

If BuildSQLiteDatabase(tempPath, scriptPath, batchPath) Then
    UpdateSQLiteDatabaseAtomically = ReplaceSQLiteDatabase(SQLitePath, tempPath)
End If

If Not UpdateSQLiteDatabaseAtomically Then
    On Error Resume Next
    If FileExist(tempPath, vbNormal Or vbArchive) Then Kill tempPath
    On Error GoTo 0
End If
        Exit Function

UpdateSQLiteDatabaseAtomically_Err:
On Error Resume Next
If LenB(tempPath) > 0 Then
    If FileExist(tempPath, vbNormal Or vbArchive) Then Kill tempPath
End If
UpdateSQLiteDatabaseAtomically = False
Err.Clear

End Function

Private Function RebuildSQLiteDatabaseAtomically(ByVal SQLitePath As String, ByVal scriptPath As String, ByVal batchPath As String) As Boolean

        Dim tempPath As String

If LenB(SQLitePath) = 0 Then Exit Function

tempPath = SQLitePath & ".tmp"
If FileExist(tempPath, vbNormal Or vbArchive) Then Kill tempPath

If BuildSQLiteDatabase(tempPath, scriptPath, batchPath) Then
    RebuildSQLiteDatabaseAtomically = ReplaceSQLiteDatabase(SQLitePath, tempPath)
End If

If Not RebuildSQLiteDatabaseAtomically Then
    On Error Resume Next
    If FileExist(tempPath, vbNormal Or vbArchive) Then Kill tempPath
    On Error GoTo 0
End If

End Function

Private Function ReplaceSQLiteDatabase(ByVal SQLitePath As String, ByVal tempPath As String) As Boolean

        On Error GoTo ReplaceSQLiteDatabase_Err

        Dim backupPath As String
        Dim oldMoved   As Boolean

backupPath = SQLitePath & ".bak"
If FileExist(backupPath, vbNormal Or vbArchive) Then Kill backupPath
If FileExist(SQLitePath, vbNormal Or vbArchive) Then
    Name SQLitePath As backupPath
    oldMoved = True
End If
Name tempPath As SQLitePath
If FileExist(backupPath, vbNormal Or vbArchive) Then Kill backupPath
ReplaceSQLiteDatabase = True
        Exit Function

ReplaceSQLiteDatabase_Err:
On Error Resume Next
If oldMoved Then
    If FileExist(SQLitePath, vbNormal Or vbArchive) Then Kill SQLitePath
    If FileExist(backupPath, vbNormal Or vbArchive) Then Name backupPath As SQLitePath
End If
If FileExist(tempPath, vbNormal Or vbArchive) Then Kill tempPath
ReplaceSQLiteDatabase = False
Err.Clear

End Function

Private Function BuildSQLiteDatabase(ByVal SQLitePath As String, ByVal scriptPath As String, ByVal batchPath As String) As Boolean

        On Error GoTo BuildSQLiteDatabase_Err

        Dim sqliteExe As String
        Dim batchFile As Integer
        Dim shellObj  As Object
        Dim result    As Long

sqliteExe = FindSQLiteExe()
batchFile = FreeFile
Open batchPath For Output As #batchFile
Print #batchFile, "@echo off"
Print #batchFile, sqliteExe & " " & QuoteArg(SQLitePath) & " < " & QuoteArg(scriptPath)
Close #batchFile

Set shellObj = CreateObject("WScript.Shell")
result = shellObj.Run(QuoteArg(batchPath), 0, True)
BuildSQLiteDatabase = (result = 0 And FileExist(SQLitePath, vbNormal Or vbArchive))
        Exit Function

BuildSQLiteDatabase_Err:
BuildSQLiteDatabase = False
Err.Clear

End Function

Private Function FindSQLiteExe() As String

        Dim candidate As String

candidate = App.Path & "\sqlite3.exe"
If FileExist(candidate, vbNormal Or vbArchive) Then
    FindSQLiteExe = QuoteArg(candidate)
            Exit Function
        End If

candidate = App.Path & "\..\sqlite3.exe"
If FileExist(candidate, vbNormal Or vbArchive) Then
    FindSQLiteExe = QuoteArg(candidate)
            Exit Function
        End If

FindSQLiteExe = "sqlite3"

End Function

Private Sub RestoreOriginalMap()

        On Error Resume Next

If LenB(mOriginalMapFile) = 0 Then Exit Sub
If FileExist(mOriginalMapFile, vbNormal Or vbArchive) Then
    FormatoIAO = (LCase$(GetFileExtension(mOriginalMapFile)) = "csm")
    Call modMapIO.NuevoMapa
    DoEvents
    Call modMapIO.AbrirMapa(mOriginalMapFile)
        End If

End Sub

Private Function CurrentMapFileName() As String

        On Error Resume Next

If MapaCargado Then
    If LenB(PATH_Save) > 0 And LenB(FrmMain.MapPest(4).Caption) > 0 Then
        If FormatoIAO Then
            CurrentMapFileName = PATH_Save & FrmMain.MapPest(4).Caption & ".csm"
                Else
            CurrentMapFileName = PATH_Save & FrmMain.MapPest(4).Caption & ".map"
                End If
            End If
        End If

End Function


Private Function NormalizeSavedMapPath(ByVal savedPath As String) As String

If LenB(GetFileExtension(savedPath)) = 0 Then
    If FormatoIAO Then
        NormalizeSavedMapPath = savedPath & ".csm"
    Else
        NormalizeSavedMapPath = savedPath & ".map"
    End If
ElseIf FormatoIAO Then
    NormalizeSavedMapPath = Left$(savedPath, Len(savedPath) - Len(GetFileExtension(savedPath))) & "csm"
Else
    NormalizeSavedMapPath = savedPath
End If

End Function

Private Function GetFolderPath(ByVal fullPath As String) As String

        Dim i As Long

For i = Len(fullPath) To 1 Step -1
    If Mid$(fullPath, i, 1) = "\" Or Mid$(fullPath, i, 1) = "/" Then
        GetFolderPath = Left$(fullPath, i)
        Exit Function
    End If
Next i

GetFolderPath = App.Path & "\"

End Function


Private Function DefaultSQLitePath() As String

        Dim resourcesPath As String

resourcesPath = EnsureTrailingBackslash(App.Path & "\..\Recursos")
Call EnsureFolderExists(resourcesPath)
DefaultSQLitePath = resourcesPath & "map_content.sqlite"

End Function

Private Sub EnsureFolderExists(ByVal folderPath As String)

        On Error Resume Next

If LenB(folderPath) = 0 Then Exit Sub
If Dir(folderPath, vbDirectory) = vbNullString Then MkDir folderPath

End Sub

Private Sub ResetStats()

mStats.Maps = 0
mStats.NPCs = 0
mStats.Objects = 0
mStats.Exits = 0
mStats.Blocks = 0
mStats.Triggers = 0
mStats.Graphics = 0
mStats.Errors = 0

End Sub

Private Function SqlText(ByVal value As String) As String

value = Replace(value, "'", "''")
value = Replace(value, vbCrLf, "\n")
value = Replace(value, vbCr, "\n")
value = Replace(value, vbLf, "\n")
SqlText = "'" & value & "'"

End Function

Private Function QuoteArg(ByVal value As String) As String

QuoteArg = """" & Replace(value, """", """""") & """"

End Function

Private Function EnsureTrailingBackslash(ByVal value As String) As String

If LenB(value) = 0 Then
    EnsureTrailingBackslash = value
ElseIf Right$(value, 1) = "\" Or Right$(value, 1) = "/" Then
    EnsureTrailingBackslash = value
        Else
    EnsureTrailingBackslash = value & "\"
        End If

End Function

Private Function GetFileNameOnly(ByVal fullPath As String) As String

        Dim i As Long

For i = Len(fullPath) To 1 Step -1
    If Mid$(fullPath, i, 1) = "\" Or Mid$(fullPath, i, 1) = "/" Then
        GetFileNameOnly = Mid$(fullPath, i + 1)
                Exit Function
            End If
        Next i
GetFileNameOnly = fullPath

End Function

Private Function GetFileExtension(ByVal fullPath As String) As String

        Dim fileName As String
        Dim i        As Long

fileName = GetFileNameOnly(fullPath)
For i = Len(fileName) To 1 Step -1
    If Mid$(fileName, i, 1) = "." Then
        GetFileExtension = Mid$(fileName, i + 1)
                Exit Function
            End If
        Next i
GetFileExtension = vbNullString

End Function

Private Function MapIdFromFileName(ByVal fullPath As String) As Long

        Dim baseName As String
        Dim i        As Long
        Dim digits   As String

baseName = GetFileNameOnly(fullPath)
If InStrRev(baseName, ".") > 0 Then baseName = Left$(baseName, InStrRev(baseName, ".") - 1)

For i = Len(baseName) To 1 Step -1
    If IsNumeric(Mid$(baseName, i, 1)) Then
        digits = Mid$(baseName, i, 1) & digits
            Else
        Exit For
            End If
        Next i

If LenB(digits) > 0 Then MapIdFromFileName = CLng(digits)

End Function
