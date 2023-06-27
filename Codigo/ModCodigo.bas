Attribute VB_Name = "ModCodigo"

Public MapFile           As String

Public Translando        As Boolean

Public TempMapa          As Integer

Public TempIndice        As Integer

Public MouseBoton        As Long

Public MouseShift        As Long

Public HuboCambios       As Boolean

Public TotalWorlds       As Byte

Public MundoSeleccionado As Byte

Public Type WorldMap

    MapIndice() As Integer
    Ancho As Integer
    Alto As Integer

End Type

Public Mundo() As WorldMap

Public Sub CargarWorldData()

        On Error GoTo Cargarmapsworlddata_Err
      
        Dim i As Integer

        Dim j As Byte

100     MapFile = App.Path & "\..\Recursos\init\mapsworlddata.dat"

        Dim Leer As New clsIniManager

102     Call Leer.Initialize(MapFile)
    
104     TotalWorlds = Val(Leer.GetValue("INIT", "TotalWorlds"))
       
106     ReDim Mundo(1 To TotalWorlds) As WorldMap
   
108     For j = 1 To TotalWorlds
110         FrmMundo.Combo1.AddItem (j)
112         Mundo(j).Alto = Val(Leer.GetValue("WORLDMAP" & j, "Alto"))
114         Mundo(j).Ancho = Val(Leer.GetValue("WORLDMAP" & j, "Ancho"))

116         ReDim Mundo(j).MapIndice(1 To Mundo(j).Alto * Mundo(j).Ancho) As Integer
         
118         For i = 1 To Mundo(j).Alto * Mundo(j).Ancho
120             Mundo(j).MapIndice(i) = Val(Leer.GetValue("WORLDMAP" & j, i))
122         Next i
         
124     Next j
     
126     MundoSeleccionado = 1
128     FrmMundo.Combo1.ListIndex = 0
130     FrmMundo.txtancho = Mundo(MundoSeleccionado).Ancho
132     FrmMundo.txtalto = Mundo(MundoSeleccionado).Alto
     
134     FrmMundo.cmdCommand1_Click
        Exit Sub

Cargarmapsworlddata_Err:

        ' Call RegistrarError(Err.Number, Err.Description, "Recursos.Cargarmapsworlddata", Erl)
136     Resume Next
    
End Sub
