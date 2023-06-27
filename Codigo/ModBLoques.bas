Attribute VB_Name = "ModBLoques"

Public NTIPOS      As Byte

Public RepetirSup  As Boolean

Public tipo()      As String

Public NRO()       As Byte

Public TILESX()    As Byte

Public TILESY()    As Byte

Public LAYER()     As Byte

Public Nombre()    As String

Public Grh()       As Long

Public TIPOOK()    As Byte

Public DesdeBloq   As Boolean

Public RenderX     As Byte

Public RenderY     As Byte

Public RenderGrh   As Long

Public RenderLayer As Byte

Public Sub InsertarBloque()
    
        On Error GoTo InsertarBloque_Err

100     If FrmBloques.List1.ListIndex + 1 > 0 Then
102         DesdeBloq = True
104         RenderGrh = Grh(FrmBloques.List1.ListIndex + 1)
106         RenderX = Val(TILESX(TIPOOK(FrmBloques.List1.ListIndex + 1)))
108         RenderY = Val(TILESY(TIPOOK(FrmBloques.List1.ListIndex + 1)))
110         RenderLayer = Val(LAYER(TIPOOK(FrmBloques.List1.ListIndex + 1)))

        End If
    
        Exit Sub

InsertarBloque_Err:
112     Call RegistrarError(Err.Number, Err.Description, "ModBLoques.InsertarBloque", Erl)

114     Resume Next
    
End Sub

Public Sub PonerGrh()
    
        On Error GoTo PonerGrh_Err

        Dim j    As Integer, i As Integer, grafico As Integer, GrhX As Integer, GrhY As Integer, SumaX As Integer
            
        Dim Cont As Integer
        
        Dim grha As Long

100     grha = RenderGrh
102     Sobre = RenderGrh
       
104     GrhY = GrhData(grha).pixelHeight / 32
106     Suma = GrhY - 2
        
108     GrhX = GrhData(grha).pixelWidth / 32
        
110     If RenderLayer = 1 Then
112         Suma = 0
        Else

114         Select Case GrhX
        
                Case 1
116                 SumaX = GrhX - 2

118             Case 2
120                 SumaX = GrhX - 2

122             Case 3
124                 SumaX = GrhX - 3

126             Case 4
128                 SumaX = GrhX - 4

130             Case 5
132                 SumaX = GrhX - 4

134             Case 6
136                 SumaX = GrhX - 6

138             Case 7
140                 SumaX = GrhX - 5

142             Case 8
144                 SumaX = GrhX - 8
        
            End Select

        End If

146     For i = UltimoClickY To UltimoClickY + RenderY - 1
148         For j = UltimoClickX To UltimoClickX + RenderX - 1
150             MapData(j, i).Marcado = False
152             MapData(j + SumaX, i + Suma).Graphic(RenderLayer).grhindex = grha
154             InitGrh MapData(j + SumaX, i + Suma).Graphic(RenderLayer), grha
156             MapData(j, i).Graphic(RenderLayer + 4).grhindex = 1
158             InitGrh MapData(j, i).Graphic(RenderLayer + 4), 1

160             If Cont < RenderY * RenderX Then
162                 Cont = Cont + 1
164                 grha = grha + 1

                End If

            Next
        Next
    
        Exit Sub

PonerGrh_Err:
166     Call RegistrarError(Err.Number, Err.Description, "ModBLoques.PonerGrh", Erl)

168     Resume Next
    
End Sub
 
Public Sub CargarBloq()
    
        On Error GoTo CargarBloq_Err
   
100     FrmBloques.List1.Clear
102     FrmBloques.Combo1.Clear
    
        ' frmbloques.combo1.AddItem A

104     NTIPOS = Val(GetVar(App.Path & "\bloq_database.txt", "CABECERA", "NTIPOS"))

        Dim i As Integer

106     ReDim tipo(NTIPOS) As String
108     ReDim NRO(NTIPOS) As Byte
110     ReDim TILESX(NTIPOS) As Byte
112     ReDim TILESY(NTIPOS) As Byte
114     ReDim LAYER(NTIPOS) As Byte

116     For i = 1 To NTIPOS
118         tipo(i) = GetVar(App.Path & "\bloq_database.txt", "CABECERA", "Tipo" & i)
120         NRO(i) = Val(GetVar(App.Path & "\bloq_database.txt", "CABECERA", "NRO" & i))
122         TILESX(i) = Val(GetVar(App.Path & "\bloq_database.txt", "CABECERA", "TILESX" & i))
124         TILESY(i) = Val(GetVar(App.Path & "\bloq_database.txt", "CABECERA", "TILESY" & i))
126         LAYER(i) = Val(GetVar(App.Path & "\bloq_database.txt", "CABECERA", "LAYER" & i))
128         Debug.Print TILESX(i)
130         FrmBloques.Combo1.AddItem tipo(i)
132     Next i

134     FrmBloques.Show , FrmMain

        Exit Sub
    
        Exit Sub

CargarBloq_Err:
136     Call RegistrarError(Err.Number, Err.Description, "ModBLoques.CargarBloq", Erl)

138     Resume Next
    
End Sub

Public Sub CargarTipo(ByVal Indice As Byte)
    
        On Error GoTo CargarTipo_Err

        Dim NITEMS As Byte
   
100     FrmBloques.List1.Clear

102     NITEMS = Val(GetVar(App.Path & "\bloq_database.txt", tipo(Indice), "NITEMS"))

        Dim i As Integer

104     ReDim Nombre(NITEMS) As String
106     ReDim Grh(NITEMS) As Long
108     ReDim TIPOOK(NITEMS) As Byte

110     For i = 1 To NITEMS
112         Nombre(i) = GetVar(App.Path & "\bloq_database.txt", tipo(Indice), "NOMBRE" & i)
114         Grh(i) = Val(GetVar(App.Path & "\bloq_database.txt", tipo(Indice), "GRH" & i))
116         TIPOOK(i) = Val(GetVar(App.Path & "\bloq_database.txt", tipo(Indice), "TIPO" & i))
118         FrmBloques.List1.AddItem Nombre(i)
120     Next i

        Exit Sub
    
        Exit Sub

CargarTipo_Err:
122     Call RegistrarError(Err.Number, Err.Description, "ModBLoques.CargarTipo", Erl)

124     Resume Next
    
End Sub
