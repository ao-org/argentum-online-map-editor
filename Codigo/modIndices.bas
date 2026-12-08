Attribute VB_Name = "modIndices"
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
'MOTOR DX8 POR LADDER
''
' modIndices
'
' @remarks Funciones Especificas al Trabajo con Indices
' @author gshaxor@gmail.com
' @version 0.1.05
' @date 20060530
Option Explicit

Private Const DAT_FOLDER As String = "Dat"
Private Const TRIGGERS_FILE_NAME As String = "triggers.ini"
Private Const HOUSES_FILE_NAME As String = "casas.ini"

Private Type tMoldeCuerpo

    X As Long
    Y As Long
    Width As Long
    Height As Long
    DirCount(1 To 4) As Byte
    TotalGrhs As Long

End Type

Private MoldesBodies()        As tMoldeCuerpo

Private BodiesHeading(1 To 4) As E_Heading

Public Sub CargarIndicesDeGraficos()

        On Error GoTo hErr

        Dim FileHandle     As Integer

        Dim Grh            As Long

        Dim Frame          As Long

        Dim SeparadorClave As String

        Dim SeparadorGrh   As String

        Dim CurrentLine    As String

        Dim Fields()       As String

        ' Guardo el separador en una variable asi no lo busco en cada bucle.
100     SeparadorClave = "="
102     SeparadorGrh = "-"
        ' Abrimos el archivo. No uso FileManager porque obliga a cargar todo el archivo en memoria
        ' y es demasiado grande. En cambio leo linea por linea y procesamos de a una.
104     FileHandle = FreeFile()
        #If Compresion = 1 Then

106         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT\", "Graficos.ini", Windows_Temp_Dir, ResourcesPassword, False) Then
108             Err.Description = "¡No se puede cargar el archivo de recurso!"
110             GoTo ErrorHandler

            End If

112         Open Windows_Temp_Dir & "Graficos.ini" For Input As #FileHandle
        #Else
114         Open App.Path & "\..\Recursos\init\Graficos.ini" For Input As #FileHandle
        #End If

        ' Leemos el total de Grhs
116     Do While Not EOF(FileHandle)
            ' Leemos la linea actual
118         Line Input #FileHandle, CurrentLine
120         Fields = Split(CurrentLine, SeparadorClave)

            ' Buscamos la clave "NumGrh"
122         If Fields(0) = "NumGrh" Then
                ' Asignamos el tamano al array de Grhs
124             MaxGrhs = Val(Fields(1))
126             ReDim GrhData(1 To MaxGrhs) As GrhData
                Exit Do

            End If

        Loop

        ' Chequeamos si pudimos leer la cantidad de Grhs
128     If UBound(GrhData) <= 0 Then GoTo hErr

        ' Buscamos la posicion del primer Grh
130     Do While Not EOF(FileHandle)
            ' Leemos la linea actual
132         Line Input #FileHandle, CurrentLine

            ' Buscamos el nodo "[Graphics]"
134         If UCase$(CurrentLine) = "[GRAPHICS]" Then
                ' Ya lo tenemos, salimos
                Exit Do

            End If

        Loop

        ' Recorremos todos los Grhs
136     Do While Not EOF(FileHandle)
            ' Leemos la linea actual
138         Line Input #FileHandle, CurrentLine

            ' Ignoramos lineas vacias
140         If CurrentLine <> vbNullString Then
                ' Divimos por el "="
142             Fields = Split(CurrentLine, SeparadorClave)
                ' Leemos el numero de Grh (el numero a la derecha de la palabra "Grh")
144             Grh = Right(Fields(0), Len(Fields(0)) - 3)
                ' Leemos los campos de datos del Grh
146             Fields = Split(Fields(1), SeparadorGrh)

148             With GrhData(Grh)
                    ' Primer lugar: cantidad de frames.
150                 .NumFrames = Val(Fields(0))
152                 ReDim .Frames(1 To .NumFrames)

                    ' Tiene mas de un frame entonces es una animacion
154                 If .NumFrames > 1 Then

                        ' Segundo lugar: Leemos los numeros de grh de la animacion
156                     For Frame = 1 To .NumFrames
158                         .Frames(Frame) = Val(Fields(Frame))
                            'If .Frames(Frame) <= LBound(GrhData) Or .Frames(Frame) > UBound(GrhData) Then GoTo hErr
                        Next
                        ' Tercer lugar: leemos la velocidad de la animacion
160                     .speed = Val(Fields(Frame))

162                     If .speed <= 0 Then GoTo hErr
                        ' Por ultimo, copiamos las dimensiones del primer frame
164                     .pixelHeight = GrhData(.Frames(1)).pixelHeight
166                     .pixelWidth = GrhData(.Frames(1)).pixelWidth
168                     .TileWidth = GrhData(.Frames(1)).TileWidth
170                     .TileHeight = GrhData(.Frames(1)).TileHeight
172                 ElseIf .NumFrames = 1 Then
                        ' Si es un solo frame lo asignamos a si mismo
174                     .Frames(1) = Grh
                        ' Segundo lugar: NumeroDelGrafico.bmp, pero sin el ".bmp"
176                     .fileNum = Val(Fields(1))

178                     If .fileNum <= 0 Then GoTo hErr
                        ' Tercer Lugar: La coordenada X del grafico
180                     .sX = Val(Fields(2))

182                     If .sX < 0 Then GoTo hErr
                        ' Cuarto Lugar: La coordenada Y del grafico
184                     .sY = Val(Fields(3))

186                     If .sY < 0 Then GoTo hErr
                        ' Quinto lugar: El ancho del grafico
188                     .pixelWidth = Val(Fields(4))

190                     If .pixelWidth <= 0 Then GoTo hErr
                        ' Sexto lugar: La altura del grafico
192                     .pixelHeight = Val(Fields(5))

194                     If .pixelHeight <= 0 Then GoTo hErr
                        ' Calculamos el ancho y alto en tiles
196                     .TileWidth = .pixelWidth / TilePixelHeight
198                     .TileHeight = .pixelHeight / TilePixelWidth
                    Else

                        ' 0 frames o negativo? Error
                        'GoTo hErr
                    End If

                End With

            End If

        Loop
hErr:
200     Close FileHandle

202     If Err.Number <> 0 Then
204         If Err.Number = 53 Then
206             Call MsgBox("El archivo Graficos.ini no existe. Por favor, reinstale el juego.", , "Argentum 20")
208         ElseIf Grh > 0 Then
210             Call MsgBox("Hay un error en Graficos.ini con el Grh" & Grh & ".", , "Argentum 20")
            Else
212             Call MsgBox("Hay un error en Graficos.ini. Por favor, reinstale el juego.", , "Argentum 20")

            End If

214         End

        End If

        #If Compresion = 1 Then
216         Delete_File Windows_Temp_Dir & "graficos.ini"
        #End If
        #If Compresion = 1 Then

218         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT", "minimap.bin", Windows_Temp_Dir, False) Then
220             Err.Description = "¡No se puede cargar el archivo de recursos (minimap.bin)!"
222             GoTo ErrorHandler

            End If

224         Open Windows_Temp_Dir & "minimap.bin" For Binary Access Read As #FileHandle
        #Else
226         Open App.Path & "\..\Recursos\init\minimap.bin" For Binary Access Read As #FileHandle
        #End If

        Dim Count As Long

228     For Count = 1 To MaxGrhs

230         If GrhData(Count).active Then
232             Get #FileHandle, , GrhData(Count).MiniMap_color

            End If

234     Next Count

236     Close #FileHandle
        #If Compresion = 1 Then
238         Delete_File Windows_Temp_Dir & "minimap.bin"
        #End If
        Exit Sub

End Sub

''
' Carga los indices de Graficos
'
Public Sub CargarIndicesDeGraficosIND()

        On Error GoTo ErrorHandler

        Dim Grh         As Long

        Dim Frame       As Long

        Dim grhCount    As Long

        Dim handle      As Integer

        Dim fileVersion As Long

        'Open files
100     handle = FreeFile()
        #If Compresion = 1 Then

102         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT\", "graficos.ind", Windows_Temp_Dir, False) Then
104             Err.Description = "¡No se puede cargar el archivo de recurso!"
106             GoTo ErrorHandler

            End If

108         Open Windows_Temp_Dir & "graficos.ind" For Binary Access Read As #handle
        #Else
110         Open App.Path & "\..\Recursos\init\graficos.ind" For Binary Access Read As #handle
        #End If
        'Get file version
112     Get #handle, , fileVersion
        'Get number of grhs
114     Get #handle, , grhCount
        'Resize arrays
116     ReDim GrhData(1 To grhCount) As GrhData
118     MaxGrhs = grhCount

        Dim fin As Boolean

120     fin = False

122     While Not EOF(handle) And fin = False

124         Get #handle, , Grh

126         With GrhData(Grh)
128             GrhData(Grh).active = True
                'Get number of frames
130             Get #handle, , .NumFrames

132             If .NumFrames <= 0 Then GoTo ErrorHandler
134             ReDim .Frames(1 To GrhData(Grh).NumFrames)

136             If .NumFrames > 1 Then

                    'Read a animation GRH set
138                 For Frame = 1 To .NumFrames
140                     Get #handle, , .Frames(Frame)

142                     If .Frames(Frame) <= 0 Or .Frames(Frame) > grhCount Then
144                         GoTo ErrorHandler

                        End If

146                 Next Frame

148                 Get #handle, , GrhData(Grh).speed

150                 If .speed <= 0 Then GoTo ErrorHandler
                    'Compute width and height
152                 .pixelWidth = GrhData(.Frames(1)).pixelWidth

154                 If .pixelWidth <= 0 Then GoTo ErrorHandler
156                 .pixelHeight = GrhData(.Frames(1)).pixelHeight

158                 If .pixelHeight <= 0 Then GoTo ErrorHandler
160                 .TileWidth = GrhData(.Frames(1)).TileWidth

162                 If .TileWidth <= 0 Then GoTo ErrorHandler
164                 .TileHeight = GrhData(.Frames(1)).TileHeight

166                 If .TileHeight <= 0 Then GoTo ErrorHandler
                Else
                    'Read in normal GRH data
168                 Get #handle, , .fileNum

170                 If .fileNum <= 0 Then GoTo ErrorHandler
172                 Get #handle, , GrhData(Grh).sX

174                 If .sX < 0 Then GoTo ErrorHandler
176                 Get #handle, , GrhData(Grh).sY

178                 If .sY < 0 Then GoTo ErrorHandler
180                 Get #handle, , GrhData(Grh).pixelWidth

182                 If .pixelWidth <= 0 Then GoTo ErrorHandler
184                 Get #handle, , GrhData(Grh).pixelHeight

186                 If .pixelHeight <= 0 Then GoTo ErrorHandler
                    'Compute width and height
188                 .TileWidth = .pixelWidth / TilePixelHeight
190                 .TileHeight = .pixelHeight / TilePixelWidth
192                 .Frames(1) = Grh

                End If

            End With

194         If Grh = MaxGrhs Then fin = True
        Wend
196     Close #handle
        #If Compresion = 1 Then
198         Delete_File Windows_Temp_Dir & "graficos.ind"
        #End If
        #If Compresion = 1 Then

200         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT", "minimap.bin", Windows_Temp_Dir, False) Then
202             Err.Description = "¡No se puede cargar el archivo de recursos (minimap.bin)!"
204             GoTo ErrorHandler

            End If

206         Open Windows_Temp_Dir & "minimap.bin" For Binary Access Read As #handle
        #Else
208         Open App.Path & "\..\Recursos\init\minimap.bin" For Binary Access Read As #handle
        #End If

        Dim Count As Long

210     For Count = 1 To MaxGrhs

212         If GrhData(Count).active Then
214             Get #handle, , GrhData(Count).MiniMap_color

            End If

216     Next Count

218     Close #handle
        #If Compresion = 1 Then
220         Delete_File Windows_Temp_Dir & "minimap.bin"
        #End If
        Exit Sub
ErrorHandler:
222     MsgBox "Error " & Err.Description & " durante la carga de Grh.dat! La carga se ha detenido en GRH: " & Grh

End Sub

Sub CargarMoldes()

100     BodiesHeading(1) = E_Heading.SOUTH
102     BodiesHeading(2) = E_Heading.NORTH
104     BodiesHeading(3) = E_Heading.WEST
106     BodiesHeading(4) = E_Heading.EAST

        Dim Loader As clsIniManager

108     Set Loader = New clsIniManager
        #If Compresion = 1 Then

110         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT\", "moldes.ini", Windows_Temp_Dir, False) Then
112             Err.Description = "¡No se puede cargar el archivo de moldes.ini!"
114             MsgBox Err.Description

            End If

116         Call Loader.Initialize(Windows_Temp_Dir & "moldes.ini")
        #Else
118         Call Loader.Initialize(App.Path & "\..\Recursos\init\moldes.ini")
        #End If

        Dim NumMoldes As Integer

120     NumMoldes = Val(Loader.GetValue("INIT", "Moldes"))
122     ReDim MoldesBodies(1 To NumMoldes)

        Dim i As Integer, MoldeKey As String

124     For i = 1 To NumMoldes
126         MoldeKey = "Molde" & i

128         With MoldesBodies(i)
130             .X = Val(Loader.GetValue(MoldeKey, "X"))
132             .Y = Val(Loader.GetValue(MoldeKey, "Y"))
134             .Width = Val(Loader.GetValue(MoldeKey, "Width"))
136             .Height = Val(Loader.GetValue(MoldeKey, "Height"))
138             .DirCount(1) = Val(Loader.GetValue(MoldeKey, "Dir1"))
140             .DirCount(2) = Val(Loader.GetValue(MoldeKey, "Dir2"))
142             .DirCount(3) = Val(Loader.GetValue(MoldeKey, "Dir3"))
144             .DirCount(4) = Val(Loader.GetValue(MoldeKey, "Dir4"))
146             .TotalGrhs = .DirCount(1) + .DirCount(2) + .DirCount(3) + .DirCount(4) + 4

            End With

        Next
148     Set Loader = Nothing
        #If Compresion = 1 Then
150         Delete_File Windows_Temp_Dir & "moldes.ini"
        #End If

End Sub

''
' Carga los indices de Superficie
'
Public Sub CargarIndicesSuperficie()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 29/05/06
        '*************************************************
        On Error GoTo ErrorHandler

        Dim FileDir As String

        #If Compresion = 1 Then

100         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT", "indices.ini", Windows_Temp_Dir, False) Then
102             Err.Description = "¡No se puede cargar el archivo de superficies (indices.ini)!"
104             GoTo ErrorHandler

            End If

106         FileDir = Windows_Temp_Dir & "indices.ini"
        #Else
108         FileDir = App.Path & "\..\Recursos\init\indices.ini"
        #End If

        Dim Leer As New clsIniReader

        Dim i    As Long

110     Leer.Initialize FileDir
112     MaxSup = Leer.GetValue("INIT", "Referencias")
114     ReDim SupData(MaxSup) As SupData
116     FrmMain.lListado(0).Clear

118     For i = 0 To MaxSup
120         SupData(i).name = Leer.GetValue("REFERENCIA" & i, "Nombre")

122         If LenB(SupData(i).name) > 0 Then
124             SupData(i).Grh = Val(Leer.GetValue("REFERENCIA" & i, "GrhIndice"))
126             SupData(i).Width = Val(Leer.GetValue("REFERENCIA" & i, "Ancho"))
128             SupData(i).Height = Val(Leer.GetValue("REFERENCIA" & i, "Alto"))
130             SupData(i).Block = IIf(Val(Leer.GetValue("REFERENCIA" & i, "Bloquear")) = 1, True, False)
132             SupData(i).Capa = Val(Leer.GetValue("REFERENCIA" & i, "Capa"))
134             FrmMain.lListado(0).AddItem SupData(i).name & " - #" & i

            End If

        Next
        #If Compresion = 1 Then
136         Delete_File FileDir
        #End If
138     DoEvents
        Exit Sub
ErrorHandler:
140     MsgBox "Error al intentar cargar el indice " & i & " de GrhIndex\indices.ini" & vbCrLf & "Err: " & Err.Number & " - " & Err.Description, vbCritical + vbOKOnly

End Sub

''
' Carga los indices de Objetos
'
Public Sub CargarIndicesOBJ()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo Fallo

100     If FileExist(App.Path & "\..\Recursos\dat\OBJ.dat", vbArchive) = False Then
102         MsgBox "Falta el archivo 'OBJ.dat' en " & DirDats, vbCritical
104         End

        End If

        Dim Obj  As Integer

        Dim Leer As New clsIniReader

106     Call Leer.Initialize(App.Path & "\..\Recursos\dat\OBJ.dat")
108     FrmMain.lListado(3).Clear
110     NumOBJs = Val(Leer.GetValue("INIT", "NumOBJs"))
112     ReDim ObjData(1 To NumOBJs) As ObjData

114     For Obj = 1 To NumOBJs
116         frmCargando.X.Caption = "Cargando Datos de Objetos..." & Obj & "/" & NumOBJs
118         DoEvents
120         ObjData(Obj).name = Leer.GetValue("OBJ" & Obj, "Name")

122         If LenB(ObjData(Obj).name) > 0 Then
124             ObjData(Obj).grhindex = Val(Leer.GetValue("OBJ" & Obj, "GrhIndex"))
126             ObjData(Obj).ObjType = Val(Leer.GetValue("OBJ" & Obj, "ObjType"))
128             ObjData(Obj).Ropaje = Val(Leer.GetValue("OBJ" & Obj, "NumRopaje"))
130             ObjData(Obj).info = Leer.GetValue("OBJ" & Obj, "Info")
132             ObjData(Obj).WeaponAnim = Val(Leer.GetValue("OBJ" & Obj, "Anim"))
134             ObjData(Obj).texto = Leer.GetValue("OBJ" & Obj, "Texto")
136             ObjData(Obj).GrhSecundario = Val(Leer.GetValue("OBJ" & Obj, "GrhSec"))
138             ObjData(Obj).Cerrada = Val(Leer.GetValue("OBJ" & Obj, "Cerrada"))
140             ObjData(Obj).Subtipo = Val(Leer.GetValue("OBJ" & Obj, "Subtipo"))
142             ObjData(Obj).clave = Val(Leer.GetValue("OBJ" & Obj, "Clave"))
143             ObjData(Obj).CreaLuz = Leer.GetValue("OBJ" & Obj, "CreaLuz")
144             FrmMain.lListado(3).AddItem ObjData(Obj).name & " - #" & Obj

            End If

146     Next Obj

        Exit Sub
Fallo:
148     MsgBox "Error al intentar cargar el Objteto " & Obj & " de OBJ.dat en " & DirDats & vbCrLf & "Err: " & Err.Number & " - " & Err.Description, vbCritical + vbOKOnly

End Sub

''
' Carga los indices de Triggers
'
Public Sub CargarIndicesTriggers()
        On Error GoTo Fallo

        Dim FileDir As String

        #If Compresion = 1 Then

100         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT", "triggers.ini", Windows_Temp_Dir, False) Then
102             Err.Description = "¡No se puede cargar el archivo de triggers (triggers.ini)!"
104             GoTo Fallo

            End If

106         FileDir = Windows_Temp_Dir & "triggers.ini"
        #Else
108         FileDir = App.Path & "\" & DAT_FOLDER & "\" & TRIGGERS_FILE_NAME
        #End If

        Dim NumT As Integer

        Dim T    As Integer

        Dim Leer As New clsIniReader

110     Call Leer.Initialize(FileDir)
112     FrmMain.lListado(4).Clear
114     NumT = Val(Leer.GetValue("INIT", "NumTriggers"))

116     For T = 1 To NumT
118         FrmMain.lListado(4).AddItem Leer.GetValue("Trig" & T, "Name") & " - #" & (T - 1)
120     Next T

        #If Compresion = 1 Then
122         Delete_File FileDir
        #End If
        Exit Sub
Fallo:
124     MsgBox "Error al intentar cargar el Trigger " & T & " de " & FileDir & vbCrLf & "Err: " & Err.Number & " - " & Err.Description, vbCritical + vbOKOnly

End Sub

Public Sub LoadHouseTemplates()

        On Error GoTo LoadHouseTemplates_Err

        Dim filePath   As String
        Dim houseIndex As Integer
        Dim reader     As clsIniReader
        Dim section    As String

100     FrmMain.lstHouses.Clear
102     HouseTemplateCount = 0
104     filePath = App.Path & "\" & DAT_FOLDER & "\" & HOUSES_FILE_NAME

106     If LenB(Dir$(filePath)) = 0 Then Exit Sub

108     Set reader = New clsIniReader
110     Call reader.Initialize(filePath)
112     HouseTemplateCount = Val(reader.GetValue("INIT", "NumHouses"))

114     If HouseTemplateCount <= 0 Then
116         HouseTemplateCount = 0
            Exit Sub
        End If

118     ReDim HouseTemplates(1 To HouseTemplateCount) As tHouseTemplate

120     For houseIndex = 1 To HouseTemplateCount
122         section = "House" & houseIndex
124         HouseTemplates(houseIndex).Name = reader.GetValue(section, "Name")
126         HouseTemplates(houseIndex).MapNumber = Val(reader.GetValue(section, "Map"))
128         HouseTemplates(houseIndex).X1 = Val(reader.GetValue(section, "X1"))
130         HouseTemplates(houseIndex).Y1 = Val(reader.GetValue(section, "Y1"))
132         HouseTemplates(houseIndex).X2 = Val(reader.GetValue(section, "X2"))
134         HouseTemplates(houseIndex).Y2 = Val(reader.GetValue(section, "Y2"))
136         FrmMain.lstHouses.AddItem HouseTemplates(houseIndex).Name
138     Next houseIndex

        Exit Sub
LoadHouseTemplates_Err:
140     Call RegistrarError(Err.Number, Err.Description, "modIndices.LoadHouseTemplates", Erl)

142     Resume Next

End Sub

''
' Carga los indices de Cuerpos
'
Public Sub CargarIndicesDeCuerpos()

        On Error GoTo CargarIndicesDeCuerpos_Err

        Dim Loader     As clsIniManager

        Dim i          As Long

        Dim j          As Byte

        Dim k          As Integer

        Dim Heading    As Byte

        Dim BodyKey    As String

        Dim Std        As Integer

        Dim NumCuerpos As Integer

        Dim LastGrh    As Long

        Dim AnimStart  As Long

        Dim X          As Long

        Dim Y          As Long

        Dim fileNum    As Long
        
        Dim BodySpeed  As Double

100     Set Loader = New clsIniManager
        #If Compresion = 1 Then

102         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT\", "cuerpos.dat", Windows_Temp_Dir, False) Then
104             Err.Description = "¡No se puede cargar el archivo de cuerpos.dat!"
106             MsgBox Err.Description

            End If

108         Call Loader.Initialize(Windows_Temp_Dir & "cuerpos.dat")
        #Else
110         Call Loader.Initialize(App.Path & "\..\Recursos\init\cuerpos.dat")
        #End If
112     NumCuerpos = Val(Loader.GetValue("INIT", "NumBodies"))
        'Resize array
114     ReDim Preserve BodyData(0 To NumCuerpos)

116     For i = 1 To NumCuerpos
118         BodyKey = "BODY" & i
120         Std = Val(Loader.GetValue(BodyKey, "Std"))
            BodySpeed = Val(Loader.GetValue(BodyKey, "Speed"))
            If BodySpeed <= 0 Then BodySpeed = 1
            BodyData(i).BodyOffset.X = Val(Loader.GetValue(BodyKey, "BodyOffsetX"))
            BodyData(i).BodyOffset.Y = Val(Loader.GetValue(BodyKey, "BodyOffsetY"))
122         BodyData(i).HeadOffset.X = Val(Loader.GetValue(BodyKey, "HeadOffsetX"))
124         BodyData(i).HeadOffset.Y = Val(Loader.GetValue(BodyKey, "HeadOffsetY"))

126         If Std = 0 Then
128             InitGrh BodyData(i).Walk(1), Val(Loader.GetValue(BodyKey, "Walk1")), 0
130             InitGrh BodyData(i).Walk(2), Val(Loader.GetValue(BodyKey, "Walk2")), 0
132             InitGrh BodyData(i).Walk(3), Val(Loader.GetValue(BodyKey, "Walk3")), 0
134             InitGrh BodyData(i).Walk(4), Val(Loader.GetValue(BodyKey, "Walk4")), 0
                If BodyData(i).Walk(1).grhindex > 0 Then BodyData(i).Walk(1).speed = BodyData(i).Walk(1).speed / BodySpeed
                If BodyData(i).Walk(2).grhindex > 0 Then BodyData(i).Walk(2).speed = BodyData(i).Walk(2).speed / BodySpeed
                If BodyData(i).Walk(3).grhindex > 0 Then BodyData(i).Walk(3).speed = BodyData(i).Walk(3).speed / BodySpeed
                If BodyData(i).Walk(4).grhindex > 0 Then BodyData(i).Walk(4).speed = BodyData(i).Walk(4).speed / BodySpeed
            Else
136             fileNum = Val(Loader.GetValue(BodyKey, "FileNum"))
138             LastGrh = UBound(GrhData)
                ' Agrego espacio para meter el body en GrhData
140             ReDim Preserve GrhData(1 To LastGrh + MoldesBodies(Std).TotalGrhs)
142             MaxGrhs = UBound(GrhData)
144             LastGrh = LastGrh + 1
146             X = MoldesBodies(Std).X
148             Y = MoldesBodies(Std).Y

150             For j = 1 To 4
152                 AnimStart = LastGrh

154                 For k = 1 To MoldesBodies(Std).DirCount(j)

156                     With GrhData(LastGrh)
158                         .fileNum = fileNum
160                         .NumFrames = 1
162                         .sX = X
164                         .sY = Y
166                         .pixelWidth = MoldesBodies(Std).Width
168                         .pixelHeight = MoldesBodies(Std).Height
170                         .TileWidth = .pixelWidth / TilePixelHeight
172                         .TileHeight = .pixelHeight / TilePixelWidth
174                         ReDim .Frames(1)
176                         .Frames(1) = LastGrh

                        End With

178                     LastGrh = LastGrh + 1
180                     X = X + MoldesBodies(Std).Width
                    Next
182                 X = MoldesBodies(Std).X
184                 Y = Y + MoldesBodies(Std).Height
186                 Heading = BodiesHeading(j)

188                 With GrhData(LastGrh)
190                     .NumFrames = MoldesBodies(Std).DirCount(j)
192                     .speed = .NumFrames / 0.018
194                     ReDim .Frames(1 To MoldesBodies(Std).DirCount(j))

196                     For k = 1 To MoldesBodies(Std).DirCount(j)
198                         .Frames(k) = AnimStart + k - 1
                        Next
200                     .pixelWidth = GrhData(.Frames(1)).pixelWidth
202                     .pixelHeight = GrhData(.Frames(1)).pixelHeight
204                     .TileWidth = GrhData(.Frames(1)).TileWidth
206                     .TileHeight = GrhData(.Frames(1)).TileHeight

                    End With

208                 InitGrh BodyData(i).Walk(Heading), LastGrh, 0
                    If BodyData(i).Walk(Heading).grhindex > 0 Then BodyData(i).Walk(Heading).speed = BodyData(i).Walk(Heading).speed / BodySpeed
210                 LastGrh = LastGrh + 1
                Next

            End If

212     Next i

        #If Compresion = 1 Then
214         Delete_File Windows_Temp_Dir & "cuerpos.dat"
        #End If
216     Set Loader = Nothing
        Exit Sub
CargarIndicesDeCuerpos_Err:
218     Call RegistrarError(Err.Number, Err.Description, "modIndices.CargarIndicesDeCuerpos", Erl)

220     Resume Next

End Sub

''
' Carga los indices de Cabezas
'
Public Sub CargarIndicesDeCabezas()

        On Error GoTo CargarIndicesDeCabezas_Err

        Dim n            As Integer

        Dim i            As Long

        Dim Numheads     As Integer

        Dim Miscabezas() As tIndiceCabeza

100     n = FreeFile()
        #If Compresion = 1 Then

102         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT\", "cabezas.ind", Windows_Temp_Dir, False) Then
104             Err.Description = "¡No se puede cargar el archivo de Cabezas.ind!"
106             MsgBox Err.Description

            End If

108         Open Windows_Temp_Dir & "cabezas.ind" For Binary Access Read As #n
        #Else
110         Open App.Path & "\..\Recursos\init\cabezas.ind" For Binary Access Read As #n
        #End If
        'cabecera
112     Get #n, , MiCabecera
        'num de cabezas
114     Get #n, , Numheads
        'Resize array
116     ReDim HeadData(0 To Numheads) As HeadData
118     ReDim Miscabezas(0 To Numheads) As tIndiceCabeza

120     For i = 1 To Numheads
122         Get #n, , Miscabezas(i)

124         If Miscabezas(i).Head(1) Then
126             Call InitGrh(HeadData(i).Head(1), Miscabezas(i).Head(1), 0)
128             Call InitGrh(HeadData(i).Head(2), Miscabezas(i).Head(2), 0)
130             Call InitGrh(HeadData(i).Head(3), Miscabezas(i).Head(3), 0)
132             Call InitGrh(HeadData(i).Head(4), Miscabezas(i).Head(4), 0)

            End If

134     Next i

136     Close #n
        #If Compresion = 1 Then
138         Delete_File Windows_Temp_Dir & "cabezas.ind"
        #End If
        Exit Sub
CargarIndicesDeCabezas_Err:
140     Call RegistrarError(Err.Number, Err.Description, "modIndices.CargarIndicesDeCabezas", Erl)

142     Resume Next

End Sub

''
' Carga los indices de NPCs
'
Public Sub CargarIndicesNPC()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 26/05/06
        '*************************************************
        On Error Resume Next

        'On Error GoTo Fallo
100     If FileExist(App.Path & "\..\Recursos\dat\" & "\NPCs.dat", vbArchive) = False Then
102         MsgBox "Falta el archivo 'NPCs.dat' en " & App.Path & "\..\Recursos\dat\", vbCritical
104         End

        End If

        'If FileExist(DirDats & "\NPCs-HOSTILES.dat", vbArchive) = False Then
        '    MsgBox "Falta el archivo 'NPCs-HOSTILES.dat' en " & DirDats, vbCritical
        '    End
        'End If
        Dim Trabajando As String

        Dim NPC        As Integer

        Dim Leer       As New clsIniReader

106     FrmMain.lListado(1).Clear
108     FrmMain.lListado(2).Clear
110     Call Leer.Initialize(App.Path & "\..\Recursos\dat\" & "\NPCs.dat")
112     NumNPCs = Val(Leer.GetValue("INIT", "NumNPCs"))
114     ReDim NpcData(NumNPCs) As NpcData
116     Trabajando = "Dats\NPCs.dat"

118     For NPC = 1 To NumNPCs
120         NpcData(NPC).name = Leer.GetValue("NPC" & NPC, "Name")
            NpcData(NPC).Desc = Leer.GetValue("NPC" & NPC, "Desc")
122         NpcData(NPC).Body = Val(Leer.GetValue("NPC" & NPC, "Body"))
            NpcData(NPC).BodyIdle = Val(Leer.GetValue("NPC" & NPC, "BodyIdle"))
124         NpcData(NPC).Head = Val(Leer.GetValue("NPC" & NPC, "Head"))
126         NpcData(NPC).Heading = Val(Leer.GetValue("NPC" & NPC, "Heading"))
128         NpcData(NPC).GiveExp = Val(Leer.GetValue("NPC" & NPC, "GiveExp"))
130         NpcData(NPC).GiveGld = Val(Leer.GetValue("NPC" & NPC, "GiveGld"))
132         NpcData(NPC).MinHP = Val(Leer.GetValue("NPC" & NPC, "MinHP"))
134         NpcData(NPC).MaxHP = Val(Leer.GetValue("NPC" & NPC, "MaxHP"))
136         NpcData(NPC).MaxHIT = Val(Leer.GetValue("NPC" & NPC, "MaxHIT"))
138         NpcData(NPC).MinHIT = Val(Leer.GetValue("NPC" & NPC, "MinHIT"))
140         NpcData(NPC).PoderAtaque = Val(Leer.GetValue("NPC" & NPC, "PoderAtaque"))
142         NpcData(NPC).PoderEvasion = Val(Leer.GetValue("NPC" & NPC, "PoderEvasion"))

144         If LenB(NpcData(NPC).name) <> 0 Then FrmMain.lListado(1).AddItem NpcData(NPC).name & " - #" & NPC
        Next
        Exit Sub
Fallo:
146     MsgBox "Error al intentar cargar el NPC " & NPC & " de " & Trabajando & " en " & DirDats & vbCrLf & "Err: " & Err.Number & " - " & Err.Description, vbCritical + vbOKOnly

End Sub
