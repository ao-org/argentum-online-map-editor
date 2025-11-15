Attribute VB_Name = "Logs"
Option Explicit

Private Type UltimoError

    Componente As String
    Contador As Byte
    ErrorCode As Long

End Type

Private HistorialError As UltimoError

Public Sub RegistrarError(ByVal Numero As Long, ByVal Descripcion As String, ByVal Componente As String, Optional ByVal Linea As Integer)

    '**********************************************************
    'Author: Jopi
    'Guarda una descripcion detallada del error en Errores.log
    '**********************************************************
    On Error GoTo EH:

    'Si lo del parametro Componente es ES IGUAL, al Componente del anterior error...
    If Componente = HistorialError.Componente And Numero = HistorialError.ErrorCode Then
        'Agregamos el error al historial.
        HistorialError.Contador = HistorialError.Contador + 1

        'Si ya recibimos error en el mismo componente 10 veces, es bastante probable que estemos en un bucle
        'x lo que no hace falta registrar el error.
        If HistorialError.Contador = 10 Then Exit Sub
    Else 'Si NO es igual, reestablecemos el contador.
        HistorialError.Contador = 0
        HistorialError.ErrorCode = Numero
        HistorialError.Componente = Componente

    End If

    'Registramos el error en Errores.log
    Dim File As Integer: File = FreeFile

    Call EnsureFileIsUtf8(App.Path & "\logs\Errores.log")
    Open App.Path & "\logs\Errores.log" For Binary As #File
    Call WriteUtf8Bom(File)
    Call PrintUtf8(File, "Error: " & Numero)
    Call PrintUtf8(File, "Descripcion: " & Descripcion)

    If LenB(Linea) <> 0 Then
        Call PrintUtf8(File, "Linea: " & Linea)

    End If

    Call PrintUtf8(File, "Componente: " & Componente)
    Call PrintUtf8(File, "Fecha y Hora: " & Date$ & "-" & Time$)
    Call PrintUtf8(File, vbNullString)
    Close #File
    '132     Debug.Print "Error: " & Numero & vbNewLine & "Descripcion: " & Descripcion & vbNewLine & "Componente: " & Componente & vbNewLine & "Fecha y Hora: " & Date$ & "-" & Time$ & vbNewLine
    Exit Sub
EH:
    Close #File

    '136     Debug.Print "Error: " & Numero & vbNewLine & "Descripcion: " & Descripcion & vbNewLine & "Componente: " & Componente & vbNewLine & "Fecha y Hora: " & Date$ & "-" & Time$ & vbNewLine
End Sub
