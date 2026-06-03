Attribute VB_Name = "modReporteErrores"
Option Explicit

Public Sub PrintErrorLine(ByVal handle As Integer, ByVal text As String)
100     Print #handle, NormalizeErrorReportText(text)
End Sub

Public Function NormalizeErrorReportText(ByVal text As String) As String
        Dim normalized As String

102     normalized = text

        ' Normalizamos textos con tildes y mojibake antes de escribir errores.txt.
        ' El reporte queda en ASCII para que se vea igual en ANSI, UTF-8 o Windows-1252.
104     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&HA1), "a")
106     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&HA9), "e")
108     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&HAD), "i")
110     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&HB3), "o")
112     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&HBA), "u")
114     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&HB1), "n")
116     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&H81), "A")
118     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&H89), "E")
120     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&H8D), "I")
122     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&H93), "O")
124     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&H9A), "U")
126     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H192) & ChrW$(&HC2) & ChrW$(&H91), "N")

128     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&HA1), "a")
130     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&HA9), "e")
132     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&HAD), "i")
134     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&HB3), "o")
136     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&HAF), "i")
138     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&HA7), "c")
140     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&HBA), "u")
142     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&HB1), "n")
144     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H81), "A")
146     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H89), "E")
148     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H8D), "I")
150     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H93), "O")
152     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H9A), "U")
154     normalized = Replace(normalized, ChrW$(&HC3) & ChrW$(&H91), "N")
156     normalized = Replace(normalized, ChrW$(&HC2) & ChrW$(&HBF), "")
158     normalized = Replace(normalized, ChrW$(&HC2) & ChrW$(&HA1), "")
160     normalized = Replace(normalized, ChrW$(&HFFFD), "")

162     normalized = Replace(normalized, ChrW$(&HE1), "a")
164     normalized = Replace(normalized, ChrW$(&HE9), "e")
166     normalized = Replace(normalized, ChrW$(&HED), "i")
168     normalized = Replace(normalized, ChrW$(&HF3), "o")
170     normalized = Replace(normalized, ChrW$(&HFA), "u")
172     normalized = Replace(normalized, ChrW$(&HF1), "n")
174     normalized = Replace(normalized, ChrW$(&HC1), "A")
176     normalized = Replace(normalized, ChrW$(&HC9), "E")
178     normalized = Replace(normalized, ChrW$(&HCD), "I")
180     normalized = Replace(normalized, ChrW$(&HD3), "O")
182     normalized = Replace(normalized, ChrW$(&HDA), "U")
184     normalized = Replace(normalized, ChrW$(&HD1), "N")

186     NormalizeErrorReportText = normalized
End Function
