Attribute VB_Name = "modZoneManagement"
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
'Zone Management Module - Implicit BitArray and Enum Handling
'
' @remarks Manejo implicito de zonas en formato String, BitArray (Long) y Enum
' @author WorldEditor Team
' @version 0.1.0
' @date 2026-04-25

Option Explicit

' EnumeraciÛn de Zonas - Mapeados como bits para BitArray
Public Enum E_Zone
    ZONE_NONE = 0
    ZONE_CAMPO = 1
    ZONE_BOSQUE = 2
    ZONE_MONTA√ëA = 4
    ZONE_DESIERTO = 8
    ZONE_CAVERNA = 16
    ZONE_CIUDAD = 32
    ZONE_CALABOZO = 64
    ZONE_TEMPLO = 128
    ZONE_ISLA = 256
    ZONE_VOLC√ÅN = 512
    ZONE_TUNDRA = 1024
    ZONE_PANTANO = 2048
    ZONE_ABISMO = 4096
End Enum

' CachÈ privada para evitar conversiones repetidas
Private m_ZoneCache As New Collection
Private m_ZoneCacheLoaded As Boolean

''
' Inicializa la cachÈ de zonas (llamar una sola vez en startup)
'
Public Sub InitializeZoneCache()
    
    On Error Resume Next
    
    Set m_ZoneCache = New Collection
    
    ' Mapear nombres de zonas a sus valores enum
    m_ZoneCache.Add ZONE_CAMPO, "CAMPO"
    m_ZoneCache.Add ZONE_BOSQUE, "BOSQUE"
    m_ZoneCache.Add ZONE_MONTA√ëA, "MONTA√ëA"
    m_ZoneCache.Add ZONE_DESIERTO, "DESIERTO"
    m_ZoneCache.Add ZONE_CAVERNA, "CAVERNA"
    m_ZoneCache.Add ZONE_CIUDAD, "CIUDAD"
    m_ZoneCache.Add ZONE_CALABOZO, "CALABOZO"
    m_ZoneCache.Add ZONE_TEMPLO, "TEMPLO"
    m_ZoneCache.Add ZONE_ISLA, "ISLA"
    m_ZoneCache.Add ZONE_VOLC√ÅN, "VOLC√ÅN"
    m_ZoneCache.Add ZONE_TUNDRA, "TUNDRA"
    m_ZoneCache.Add ZONE_PANTANO, "PANTANO"
    m_ZoneCache.Add ZONE_ABISMO, "ABISMO"
    
    m_ZoneCacheLoaded = True

End Sub

''
' Convierte String de zona a BitArray (Long)
' Entrada: "CAMPO" -> Salida: 1 (ZONE_CAMPO)
' Entrada: "BOSQUE" -> Salida: 2 (ZONE_BOSQUE)
' Soporta m˙ltiples zonas: "CAMPO|BOSQUE" -> Salida: 3 (bitwise OR)
'
' @param zoneString Nombre de zona(s) en formato String
' @return BitArray comprimido en Long (flags binarios)
'
Public Function StringToZoneBitArray(ByVal zoneString As String) As Long
    
    Dim result As Long
    Dim zones() As String
    Dim i As Integer
    Dim zoneUpper As String
    
    On Error GoTo ErrorHandler
    
    If LenB(zoneString) = 0 Then
        StringToZoneBitArray = 0
        Exit Function
    End If
    
    ' Limpiar espacios y convertir a may˙sculas
    zoneString = Trim(UCase(zoneString))
    
    ' Soportar m˙ltiples zonas separadas por | o ,
    zones = Split(zoneString, "|")
    
    If UBound(zones) = 0 Then
        zones = Split(zoneString, ",")
    End If
    
    result = 0
    
    ' Iterar sobre cada zona y aplicar OR binario
    For i = LBound(zones) To UBound(zones)
        zoneUpper = Trim(zones(i))
        result = result Or ZoneNameToEnum(zoneUpper)
    Next i
    
    StringToZoneBitArray = result
    Exit Function
    
ErrorHandler:
    StringToZoneBitArray = 0
    
End Function

''
' Convierte BitArray (Long) a String de zona legible
' Entrada: 1 -> Salida: "CAMPO"
' Entrada: 3 -> Salida: "CAMPO|BOSQUE" (m˙ltiples banderas)
'
' @param bitArray BitArray comprimido en Long
' @return Nombre de zona(s) en formato String
'
Public Function ZoneBitArrayToString(ByVal bitArray As Long) As String
    
    Dim result As String
    Dim i As Integer
    Dim zones(15) As String
    Dim zoneCount As Integer
    Dim zoneName As String
    
    On Error Resume Next
    
    result = ""
    zoneCount = 0
    
    ' Verificar cada bit posible
    If bitArray And ZONE_CAMPO Then
        zones(zoneCount) = "CAMPO"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_BOSQUE Then
        zones(zoneCount) = "BOSQUE"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_MONTA√ëA Then
        zones(zoneCount) = "MONTA√ëA"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_DESIERTO Then
        zones(zoneCount) = "DESIERTO"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_CAVERNA Then
        zones(zoneCount) = "CAVERNA"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_CIUDAD Then
        zones(zoneCount) = "CIUDAD"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_CALABOZO Then
        zones(zoneCount) = "CALABOZO"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_TEMPLO Then
        zones(zoneCount) = "TEMPLO"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_ISLA Then
        zones(zoneCount) = "ISLA"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_VOLC√ÅN Then
        zones(zoneCount) = "VOLC√ÅN"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_TUNDRA Then
        zones(zoneCount) = "TUNDRA"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_PANTANO Then
        zones(zoneCount) = "PANTANO"
        zoneCount = zoneCount + 1
    End If
    
    If bitArray And ZONE_ABISMO Then
        zones(zoneCount) = "ABISMO"
        zoneCount = zoneCount + 1
    End If
    
    ' Construir resultado con separador |
    If zoneCount > 0 Then
        result = zones(0)
        For i = 1 To zoneCount - 1
            result = result & "|" & zones(i)
        Next i
    End If
    
    ZoneBitArrayToString = result
    
End Function

''
' Convierte nombre de zona (String) a su valor Enum
'
' @param zoneName Nombre de la zona (e.g., "CAMPO", "BOSQUE")
' @return Valor del enum E_Zone correspondiente
'
Public Function ZoneNameToEnum(ByVal zoneName As String) As E_Zone
    
    Dim zoneUpper As String
    
    On Error Resume Next
    
    zoneUpper = Trim(UCase(zoneName))
    
    Select Case zoneUpper
        Case "CAMPO"
            ZoneNameToEnum = ZONE_CAMPO
        Case "BOSQUE"
            ZoneNameToEnum = ZONE_BOSQUE
        Case "MONTA√ëA"
            ZoneNameToEnum = ZONE_MONTA√ëA
        Case "DESIERTO"
            ZoneNameToEnum = ZONE_DESIERTO
        Case "CAVERNA"
            ZoneNameToEnum = ZONE_CAVERNA
        Case "CIUDAD"
            ZoneNameToEnum = ZONE_CIUDAD
        Case "CALABOZO"
            ZoneNameToEnum = ZONE_CALABOZO
        Case "TEMPLO"
            ZoneNameToEnum = ZONE_TEMPLO
        Case "ISLA"
            ZoneNameToEnum = ZONE_ISLA
        Case "VOLC√ÅN"
            ZoneNameToEnum = ZONE_VOLC√ÅN
        Case "TUNDRA"
            ZoneNameToEnum = ZONE_TUNDRA
        Case "PANTANO"
            ZoneNameToEnum = ZONE_PANTANO
        Case "ABISMO"
            ZoneNameToEnum = ZONE_ABISMO
        Case Else
            ZoneNameToEnum = ZONE_NONE
    End Select
    
End Function

''
' Convierte valor Enum de zona a su nombre en String
'
' @param zoneEnum Valor del enum E_Zone
' @return Nombre de la zona en formato String
'
Public Function ZoneEnumToName(ByVal zoneEnum As E_Zone) As String
    
    On Error Resume Next
    
    Select Case zoneEnum
        Case ZONE_CAMPO
            ZoneEnumToName = "CAMPO"
        Case ZONE_BOSQUE
            ZoneEnumToName = "BOSQUE"
        Case ZONE_MONTA√ëA
            ZoneEnumToName = "MONTA√ëA"
        Case ZONE_DESIERTO
            ZoneEnumToName = "DESIERTO"
        Case ZONE_CAVERNA
            ZoneEnumToName = "CAVERNA"
        Case ZONE_CIUDAD
            ZoneEnumToName = "CIUDAD"
        Case ZONE_CALABOZO
            ZoneEnumToName = "CALABOZO"
        Case ZONE_TEMPLO
            ZoneEnumToName = "TEMPLO"
        Case ZONE_ISLA
            ZoneEnumToName = "ISLA"
        Case ZONE_VOLC√ÅN
            ZoneEnumToName = "VOLC√ÅN"
        Case ZONE_TUNDRA
            ZoneEnumToName = "TUNDRA"
        Case ZONE_PANTANO
            ZoneEnumToName = "PANTANO"
        Case ZONE_ABISMO
            ZoneEnumToName = "ABISMO"
        Case Else
            ZoneEnumToName = "NONE"
    End Select
    
End Function

''
' Verifica si una zona especÌfica est· activa en el BitArray
'
' @param bitArray BitArray de zonas
' @param zoneEnum Zona a verificar
' @return True si la zona est· activa en el BitArray
'
Public Function IsZoneActive(ByVal bitArray As Long, ByVal zoneEnum As E_Zone) As Boolean
    
    IsZoneActive = CBool(bitArray And zoneEnum)
    
End Function

''
' Agrega una zona al BitArray existente
'
' @param bitArray BitArray actual
' @param zoneEnum Zona a agregar
' @return Nuevo BitArray con la zona agregada
'
Public Function AddZone(ByVal bitArray As Long, ByVal zoneEnum As E_Zone) As Long
    
    AddZone = bitArray Or zoneEnum
    
End Function

''
' Remueve una zona del BitArray existente
'
' @param bitArray BitArray actual
' @param zoneEnum Zona a remover
' @return Nuevo BitArray sin la zona removida
'
Public Function RemoveZone(ByVal bitArray As Long, ByVal zoneEnum As E_Zone) As Long
    
    RemoveZone = bitArray And Not zoneEnum
    
End Function

''
' Obtiene la cantidad de zonas activas en el BitArray
'
' @param bitArray BitArray de zonas
' @return Cantidad de zonas activas
'
Public Function CountActivZones(ByVal bitArray As Long) As Integer
    
    Dim count As Integer
    Dim i As Integer
    
    count = 0
    
    ' Contar bits activos (zonas)
    If bitArray And ZONE_CAMPO Then count = count + 1
    If bitArray And ZONE_BOSQUE Then count = count + 1
    If bitArray And ZONE_MONTA√ëA Then count = count + 1
    If bitArray And ZONE_DESIERTO Then count = count + 1
    If bitArray And ZONE_CAVERNA Then count = count + 1
    If bitArray And ZONE_CIUDAD Then count = count + 1
    If bitArray And ZONE_CALABOZO Then count = count + 1
    If bitArray And ZONE_TEMPLO Then count = count + 1
    If bitArray And ZONE_ISLA Then count = count + 1
    If bitArray And ZONE_VOLC√ÅN Then count = count + 1
    If bitArray And ZONE_TUNDRA Then count = count + 1
    If bitArray And ZONE_PANTANO Then count = count + 1
    If bitArray And ZONE_ABISMO Then count = count + 1
    
    CountActivZones = count
    
End Function

''
' Valida que una zona exista en el cat·logo
'
' @param zoneName Nombre de zona a validar
' @return True si la zona es v·lida
'
Public Function IsValidZone(ByVal zoneName As String) As Boolean
    
    IsValidZone = (ZoneNameToEnum(zoneName) <> ZONE_NONE)
    
End Function
