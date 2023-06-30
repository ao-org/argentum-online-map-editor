Attribute VB_Name = "ModAmbientaciones"
Option Explicit

Public AmbientacionesTotal As Integer

Public Type Ambientacion

    Nombre As String
    tipo As Byte
    grhindex As Long

End Type

Public Ambientaciones(1 To 2000) As Ambientacion

Sub LeerAmbientaciones()
    
        On Error GoTo LeerAmbientaciones_Err
    
        Dim filePath As String
    
        #If Compresion = 1 Then

100         If Not Extract_File(Scripts, App.Path & "\..\Recursos\OUTPUT", "ambientacion.ini", Windows_Temp_Dir, False) Then
102             MsgBox "Se projudo un error al intentar cargar ambientaciones.ini"
                Exit Sub
            Else
104             filePath = Windows_Temp_Dir & "ambientacion.ini"

            End If

        #Else
106         filePath = App.Path & "\..\Recursos\init\ambientacion.ini"
        #End If
    
108     AmbientacionesTotal = Val(GetVar(filePath, "INIT", "AmbientacionTotales"))

        Dim i As Integer

110     For i = 1 To AmbientacionesTotal
112         Ambientaciones(i).Nombre = GetVar(filePath, Val(i), "Nombre")
114         Ambientaciones(i).tipo = GetVar(filePath, Val(i), "Tipo")
116         Ambientaciones(i).grhindex = GetVar(filePath, Val(i), "GrhIndex")
118     Next i
    
        #If Compresion = 1 Then
120         Kill filePath
        #End If
    
        Exit Sub

LeerAmbientaciones_Err:
122     Call RegistrarError(Err.Number, Err.Description, "ModAmbientaciones.LeerAmbientaciones", Erl)

124     Resume Next
    
End Sub

