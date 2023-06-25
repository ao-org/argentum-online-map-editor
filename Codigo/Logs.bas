Attribute VB_Name = "Logs"
Option Explicit

Private Type UltimoError

    Componente As String
    Contador As Byte
    ErrorCode As Long

End Type

Private HistorialError As UltimoError

Public Sub RegistrarError(ByVal Numero As Long, _
                          ByVal Descripcion As String, _
                          ByVal Componente As String, _
                          Optional ByVal Linea As Integer)

        '**********************************************************
        'Author: Jopi
        'Guarda una descripcion detallada del error en Errores.log
        '**********************************************************
        On Error GoTo EH:

        'Si lo del parametro Componente es ES IGUAL, al Componente del anterior error...
100     If Componente = HistorialError.Componente And Numero = HistorialError.ErrorCode Then
        
            'Agregamos el error al historial.
102         HistorialError.Contador = HistorialError.Contador + 1
        
            'Si ya recibimos error en el mismo componente 10 veces, es bastante probable que estemos en un bucle
            'x lo que no hace falta registrar el error.
104         If HistorialError.Contador = 10 Then Exit Sub
        
        Else 'Si NO es igual, reestablecemos el contador.

106         HistorialError.Contador = 0
108         HistorialError.ErrorCode = Numero
110         HistorialError.Componente = Componente
            
        End If
    
        'Registramos el error en Errores.log
112     Dim File As Integer: File = FreeFile
        
114     Open App.Path & "\logs\Errores.log" For Append As #File
    
116     Print #File, "Error: " & Numero
118     Print #File, "Descripcion: " & Descripcion
        
120     If LenB(Linea) <> 0 Then
122         Print #File, "Linea: " & Linea

        End If
        
124     Print #File, "Componente: " & Componente
126     Print #File, "Fecha y Hora: " & Date$ & "-" & Time$
        
128     Print #File, vbNullString
        
130     Close #File
    
132     Debug.Print "Error: " & Numero & vbNewLine & "Descripcion: " & Descripcion & vbNewLine & "Componente: " & Componente & vbNewLine & "Fecha y Hora: " & Date$ & "-" & Time$ & vbNewLine
    
        Exit Sub
    
EH:
    
134     Close #File
    
136     Debug.Print "Error: " & Numero & vbNewLine & "Descripcion: " & Descripcion & vbNewLine & "Componente: " & Componente & vbNewLine & "Fecha y Hora: " & Date$ & "-" & Time$ & vbNewLine
    
End Sub

