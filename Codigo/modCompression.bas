Attribute VB_Name = "modCompression"
'*****************************************************************
'modCompression.bas - v1.0.0
'
'All methods to handle resource files
'
'*****************************************************************
'Respective portions copyrighted by contributors listed below.
'
'This library is free software; you can redistribute it and/or
'modify it under the terms of the GNU Lesser General Public
'License as published by the Free Software Foundation version 2.1 of
'the License
'
'This library is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the GNU
'Lesser General Public License for more details.
'
'You should have received a copy of the GNU Lesser General Public
'License along with this library; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'*****************************************************************

'*****************************************************************
'Contributors History
'   When releasing modifications to this source file please add your
'   date of release, name, email, and any info to the top of this list.
'   Follow this template:
'    XX/XX/200X - Your Name Here (Your Email Here)
'       - Your Description Here
'       Sub Release Contributors:
'           XX/XX/2003 - Sub Contributor Name Here (SC Email Here)
'               - SC Description Here
'*****************************************************************
'
'Juan Martín Sotuyo Dodero (juansotuyo@hotmail.com) - 10/13/2004
'   - First Release
'*****************************************************************
Option Explicit

Private Declare Function GetDiskFreeSpace _
                Lib "kernel32" _
                Alias "GetDiskFreeSpaceExA" (ByVal lpRootPathName As String, _
                                             FreeBytesToCaller As Currency, _
                                             BytesTotal As Currency, _
                                             FreeBytesTotal As Currency) As Long

'This structure will describe our binary file's
'size and number of contained files
Public Type FILEHEADER

    lngFileSize As Long                 'How big is this file? (Used to check integrity)
    intNumFiles As Integer              'How many files are inside?

End Type

'This structure will describe each file contained
'in our binary file
Public Type INFOHEADER

    lngFileStart As Long            'Where does the chunk start?
    lngFileSize As Long             'How big is this chunk of stored data?
    strFileName As String * 32      'What's the name of the file this data came from?
    lngFileSizeUncompressed As Long 'How big is the file compressed

End Type

Public Enum resource_file_type

    Graphics
    Midi
    MP3
    Wav
    Scripts
    PATCH
    Interface
    Maps

End Enum

Private Const GRAPHIC_PATH   As String = "\Graficos\"

Private Const MIDI_PATH      As String = "\Midi\"

Private Const MP3_PATH       As String = "\Mp3\"

Private Const WAV_PATH       As String = "\Wav\"

Private Const INTERFACE_PATH As String = "\Interface\"

Private Const SCRIPT_PATH    As String = "\Init\"

Private Const PATCH_PATH     As String = "\Patches\"

Private Const OUTPUT_PATH    As String = "\Output\"

Private Const MAP_PATH       As String = "\Mapas\"

Private Declare Function Compress _
                Lib "zlib.dll" _
                Alias "compress" (dest As Any, _
                                  destLen As Any, _
                                  src As Any, _
                                  ByVal srcLen As Long) As Long

Private Declare Function UnCompress _
                Lib "zlib.dll" _
                Alias "uncompress" (dest As Any, _
                                    destLen As Any, _
                                    src As Any, _
                                    ByVal srcLen As Long) As Long

Private Sub Compress_Data(ByRef data() As Byte)
        '*****************************************************************
        'Author: Juan Martín Dotuyo Dodero
        'Last Modify Date: 10/13/2004
        'Compresses binary data avoiding data loses
        '*****************************************************************
    
        On Error GoTo Compress_Data_Err
    
        Dim Dimensions As Long

        Dim DimBuffer  As Long

        Dim BufTemp()  As Byte

        Dim loopc      As Long
    
100     Dimensions = UBound(data) + 1
    
        ' The worst case scenario, compressed info is 1.06 times the original - see zlib's doc for more info.
102     DimBuffer = Dimensions * 1.06
    
104     ReDim BufTemp(DimBuffer)
    
106     Call Compress(BufTemp(0), DimBuffer, data(0), Dimensions)
    
108     Erase data
    
110     ReDim data(DimBuffer - 1)
112     ReDim Preserve BufTemp(DimBuffer - 1)
    
114     data = BufTemp
    
116     Erase BufTemp
    
        Exit Sub

Compress_Data_Err:
118     Call RegistrarError(Err.Number, Err.Description, "modCompression.Compress_Data", Erl)

120     Resume Next
    
End Sub

Private Sub Decompress_Data(ByRef data() As Byte, ByVal OrigSize As Long)
        '*****************************************************************
        'Author: Juan Martín Dotuyo Dodero
        'Last Modify Date: 10/13/2004
        'Decompresses binary data
        '*****************************************************************
    
        On Error GoTo Decompress_Data_Err
    
        Dim BufTemp() As Byte
    
100     ReDim BufTemp(OrigSize - 1)
    
102     Call UnCompress(BufTemp(0), OrigSize, data(0), UBound(data) + 1)
    
104     ReDim data(OrigSize - 1)
    
106     data = BufTemp
    
108     Erase BufTemp
    
        Exit Sub

Decompress_Data_Err:
110     Call RegistrarError(Err.Number, Err.Description, "modCompression.Decompress_Data", Erl)

112     Resume Next
    
End Sub

Public Function Extract_All_Files(ByVal file_type As resource_file_type, _
                                  ByVal resource_path As String, _
                                  Optional ByVal UseOutputFolder As Boolean = False) As Boolean
        '*****************************************************************
        'Author: Juan Martín Dotuyo Dodero
        'Last Modify Date: 10/13/2004
        'Extracts all files from a resource file
        '*****************************************************************
    
        On Error GoTo Extract_All_Files_Err
    
        Dim loopc          As Long

        Dim SourceFilePath As String

        Dim OutputFilePath As String

        Dim SourceFile     As Integer

        Dim SourceData()   As Byte

        Dim FileHead       As FILEHEADER

        Dim InfoHead()     As INFOHEADER

        Dim handle         As Integer
    
        'Set up the error handler
100     On Local Error GoTo ErrHandler
    
102     Select Case file_type

            Case Graphics

104             If UseOutputFolder Then
106                 SourceFilePath = resource_path & OUTPUT_PATH & "Graficos.rao"
                Else
108                 SourceFilePath = resource_path & "\Graficos.rao"

                End If

110             OutputFilePath = resource_path & GRAPHIC_PATH
            
112         Case Midi

114             If UseOutputFolder Then
116                 SourceFilePath = resource_path & OUTPUT_PATH & "Midi.rao"
                Else
118                 SourceFilePath = resource_path & "\MIDI.rao"

                End If

120             OutputFilePath = resource_path & MIDI_PATH
        
122         Case MP3

124             If UseOutputFolder Then
126                 SourceFilePath = resource_path & OUTPUT_PATH & "MP3.rao"
                Else
128                 SourceFilePath = resource_path & "\MP3.rao"

                End If

130             OutputFilePath = resource_path & MP3_PATH
        
132         Case Wav

134             If UseOutputFolder Then
136                 SourceFilePath = resource_path & OUTPUT_PATH & "Sounds.rao"
                Else
138                 SourceFilePath = resource_path & "\Sounds.rao"

                End If

140             OutputFilePath = resource_path & WAV_PATH
        
142         Case Scripts

144             If UseOutputFolder Then
146                 SourceFilePath = resource_path & OUTPUT_PATH & "init.rao"
                Else
148                 SourceFilePath = resource_path & "\Init.rao"

                End If

150             OutputFilePath = resource_path & SCRIPT_PATH
        
152         Case Interface

154             If UseOutputFolder Then
156                 SourceFilePath = resource_path & OUTPUT_PATH & "Interface.rao"
                Else
158                 SourceFilePath = resource_path & "\Interface.rao"

                End If

160             OutputFilePath = resource_path & INTERFACE_PATH
        
162         Case Maps

164             If UseOutputFolder Then
166                 SourceFilePath = resource_path & OUTPUT_PATH & "mapas.rao"
                Else
168                 SourceFilePath = resource_path & "\mapas.rao"

                End If

170             OutputFilePath = resource_path & MAP_PATH

172         Case Else
                Exit Function

        End Select
    
        'Open the binary file
174     SourceFile = FreeFile
176     Open SourceFilePath For Binary Access Read Lock Write As SourceFile
    
        'Extract the FILEHEADER
178     Get SourceFile, 1, FileHead
        
        'Check the file for validity
180     If LOF(SourceFile) <> FileHead.lngFileSize Then
182         MsgBox "Resource file " & SourceFilePath & " seems to be corrupted.", , "Error"
184         Close SourceFile
186         Erase InfoHead
            Exit Function

        End If
    
        'Size the InfoHead array
188     ReDim InfoHead(FileHead.intNumFiles - 1)
    
        'Extract the INFOHEADER
190     Get SourceFile, , InfoHead
        
        'Extract all of the files from the binary file
192     For loopc = 0 To UBound(InfoHead)
        
            'Check if there is enough memory
194         If InfoHead(loopc).lngFileSizeUncompressed > General_Drive_Get_Free_Bytes(Left(App.Path, 3)) Then
196             MsgBox "There is not enough free memory to continue extracting files."
                Exit Function

            End If
        
            'Resize the byte data array
198         ReDim SourceData(InfoHead(loopc).lngFileSize - 1)
        
            'Get the data
200         Get SourceFile, InfoHead(loopc).lngFileStart, SourceData
        
            'Decompress all data
202         Decompress_Data SourceData, InfoHead(loopc).lngFileSizeUncompressed
        
            'Get a free handler
204         handle = FreeFile
        
            'Create a new file and put in the data
206         Open OutputFilePath & InfoHead(loopc).strFileName For Binary As handle
        
208         Put handle, , SourceData
        
210         Close handle
        
212         Erase SourceData
        
214         DoEvents
216     Next loopc
    
        'Close the binary file
218     Close SourceFile
    
220     Erase InfoHead
    
222     Extract_All_Files = True
        Exit Function

ErrHandler:
224     Close SourceFile
226     Erase SourceData
228     Erase InfoHead

        'Display an error message if it didn't work
        'MsgBox "Unable to decode binary file. Reason: " & Err.Number & " : " & Err.Description, vbOKOnly, "Error"
    
        Exit Function

Extract_All_Files_Err:
230     Call RegistrarError(Err.Number, Err.Description, "modCompression.Extract_All_Files", Erl)

232     Resume Next
    
End Function

Public Function Extract_Patch(ByVal resource_path As String, _
                              ByVal file_name As String) As Boolean
        '*****************************************************************
        'Author: Juan Martín Dotuyo Dodero
        'Last Modify Date: 10/13/2004
        'Comrpesses all files to a resource file
        '*****************************************************************
    
        On Error GoTo Extract_Patch_Err
    
        Dim loopc           As Long

        Dim LoopC2          As Long

        Dim LoopC3          As Long

        Dim OutputFile      As Integer

        Dim UpdatedFile     As Integer

        Dim SourceFilePath  As String

        Dim SourceFile      As Integer

        Dim SourceData()    As Byte

        Dim ResFileHead     As FILEHEADER

        Dim ResInfoHead()   As INFOHEADER

        Dim UpdatedInfoHead As INFOHEADER

        Dim FileHead        As FILEHEADER

        Dim InfoHead()      As INFOHEADER

        Dim RequiredSpace   As Currency

        Dim FileExtension   As String

        Dim DataOffset      As Long

        Dim OutputFilePath  As String
    
        'Done flags
        Dim bmp_done        As Boolean

        Dim wav_done        As Boolean

        Dim mid_done        As Boolean

        Dim mp3_done        As Boolean

        Dim exe_done        As Boolean

        Dim gui_done        As Boolean

        Dim ind_done        As Boolean

        Dim dat_done        As Boolean
    
        '************************************************************************************************
        'This is similar to Extract, but has some small differences to make sure what is being updated
        '************************************************************************************************
        'Set up the error handler
100     On Local Error GoTo ErrHandler
    
        'Open the binary file
102     SourceFile = FreeFile
104     SourceFilePath = file_name
106     Open SourceFilePath For Binary Access Read Lock Write As SourceFile
    
        'Extract the FILEHEADER
108     Get SourceFile, 1, FileHead
        
        'Check the file for validity
110     If LOF(SourceFile) <> FileHead.lngFileSize Then
    
112         MsgBox "Resource file " & SourceFilePath & " seems to be corrupted.", , "Error"
            Exit Function

        End If
    
        'Size the InfoHead array
114     ReDim InfoHead(FileHead.intNumFiles - 1)
    
        'Extract the INFOHEADER
116     Get SourceFile, , InfoHead
    
        'Check if there is enough hard drive space to extract all files
118     For loopc = 0 To UBound(InfoHead)
120         RequiredSpace = RequiredSpace + InfoHead(loopc).lngFileSizeUncompressed
122     Next loopc
    
124     If RequiredSpace >= General_Drive_Get_Free_Bytes(Left(App.Path, 3)) Then
126         Erase InfoHead
128         MsgBox "¡No hay espacio suficiente para extraer el archivo!", , "Error"
            Exit Function

        End If
    
        'Extract all of the files from the binary file
130     For loopc = 0 To UBound(InfoHead())

            'Check the extension of the file
132         Select Case LCase(Right(Trim(InfoHead(loopc).strFileName), 3))

                Case Is = "bmp"

134                 If bmp_done Then GoTo EndMainLoop
136                 FileExtension = "bmp"
138                 OutputFilePath = resource_path & "\Graficos.rao"
140                 bmp_done = True

142             Case Is = "mid"

144                 If mid_done Then GoTo EndMainLoop
146                 FileExtension = "mid"
148                 OutputFilePath = resource_path & "\MIDI.rao"
150                 mid_done = True

152             Case Is = "mp3"

154                 If mp3_done Then GoTo EndMainLoop
156                 FileExtension = "mp3"
158                 OutputFilePath = resource_path & "\MP3.rao"
160                 mp3_done = True

162             Case Is = "wav"

164                 If wav_done Then GoTo EndMainLoop
166                 FileExtension = "wav"
168                 OutputFilePath = resource_path & "\Sounds.rao"
170                 wav_done = True

172             Case Is = "gif"

174                 If gui_done Then GoTo EndMainLoop
176                 FileExtension = "gif"
178                 OutputFilePath = resource_path & "\Interface.rao"
180                 gui_done = True

182             Case Is = "ind"

184                 If ind_done Then GoTo EndMainLoop
186                 FileExtension = "ind"
188                 OutputFilePath = resource_path & "\Init.rao"
190                 ind_done = True

192             Case Is = "dat"

194                 If dat_done Then GoTo EndMainLoop
196                 FileExtension = "dat"
198                 OutputFilePath = resource_path & "\Init.rao"
200                 dat_done = True

            End Select
        
202         OutputFile = FreeFile
204         Open OutputFilePath For Binary Access Read Lock Write As OutputFile
        
            'Get file header
206         Get OutputFile, 1, ResFileHead
                
            'Resize the Info Header array
208         ReDim ResInfoHead(ResFileHead.intNumFiles - 1)
        
            'Load the info header
210         Get OutputFile, , ResInfoHead
                
            'Check how many of the files are new, and how many are replacements
212         For LoopC2 = loopc To UBound(InfoHead())

214             If LCase$(Right$(Trim$(InfoHead(LoopC2).strFileName), 3)) = FileExtension Then

                    'Look for same name in the resource file
216                 For LoopC3 = 0 To UBound(ResInfoHead())

218                     If ResInfoHead(LoopC3).strFileName = InfoHead(LoopC2).strFileName Then
                            Exit For

                        End If

220                 Next LoopC3
                
                    'Update the File Head
222                 If LoopC3 > UBound(ResInfoHead()) Then
                        'Update number of files and size
224                     ResFileHead.intNumFiles = ResFileHead.intNumFiles + 1
226                     ResFileHead.lngFileSize = ResFileHead.lngFileSize + Len(InfoHead(0)) + InfoHead(LoopC2).lngFileSize
                    Else
                        'We substract the size of the old file and add the one of the new one
228                     ResFileHead.lngFileSize = ResFileHead.lngFileSize - ResInfoHead(LoopC3).lngFileSize + InfoHead(LoopC2).lngFileSize

                    End If

                End If

230         Next LoopC2
        
            'Get the offset of the compressed data
232         DataOffset = CLng(ResFileHead.intNumFiles) * Len(ResInfoHead(0)) + Len(FileHead) + 1
                
            'Now we start saving the updated file
234         UpdatedFile = FreeFile
236         Open OutputFilePath & "2" For Binary Access Write Lock Read As UpdatedFile
        
            'Store the filehead
238         Put UpdatedFile, 1, ResFileHead
        
            'Start storing the Info Heads
240         LoopC2 = loopc

242         For LoopC3 = 0 To UBound(ResInfoHead())

244             Do While LoopC2 <= UBound(InfoHead())

246                 If LCase$(ResInfoHead(LoopC3).strFileName) < LCase$(InfoHead(LoopC2).strFileName) Then Exit Do
248                 If LCase$(Right$(Trim$(InfoHead(LoopC2).strFileName), 3)) = FileExtension Then
                        'Copy the info head data
250                     UpdatedInfoHead = InfoHead(LoopC2)
                    
                        'Set the file start pos and update the offset
252                     UpdatedInfoHead.lngFileStart = DataOffset
254                     DataOffset = DataOffset + UpdatedInfoHead.lngFileSize
                                        
256                     Put UpdatedFile, , UpdatedInfoHead
                    
258                     DoEvents
                    
                    End If

260                 LoopC2 = LoopC2 + 1
                Loop
            
                'If the file was replaced in the patch, we skip it
262             If LoopC2 Then
264                 If LCase$(ResInfoHead(LoopC3).strFileName) <= LCase$(InfoHead(LoopC2 - 1).strFileName) Then GoTo EndLoop

                End If
            
                'Copy the info head data
266             UpdatedInfoHead = ResInfoHead(LoopC3)
            
                'Set the file start pos and update the offset
268             UpdatedInfoHead.lngFileStart = DataOffset
270             DataOffset = DataOffset + UpdatedInfoHead.lngFileSize
                        
272             Put UpdatedFile, , UpdatedInfoHead
EndLoop:
274         Next LoopC3
        
            'If there was any file in the patch that would go in the bottom of the list we put it now
276         For LoopC2 = LoopC2 To UBound(InfoHead())

278             If LCase$(Right$(Trim$(InfoHead(LoopC2).strFileName), 3)) = FileExtension Then
                    'Copy the info head data
280                 UpdatedInfoHead = InfoHead(LoopC2)
                
                    'Set the file start pos and update the offset
282                 UpdatedInfoHead.lngFileStart = DataOffset
284                 DataOffset = DataOffset + UpdatedInfoHead.lngFileSize
                                
286                 Put UpdatedFile, , UpdatedInfoHead

                End If

288         Next LoopC2
        
            'Now we start adding the compressed data
290         LoopC2 = loopc

292         For LoopC3 = 0 To UBound(ResInfoHead())

294             Do While LoopC2 <= UBound(InfoHead())

296                 If LCase$(ResInfoHead(LoopC3).strFileName) < LCase$(InfoHead(LoopC2).strFileName) Then Exit Do
298                 If LCase$(Right$(Trim$(InfoHead(LoopC2).strFileName), 3)) = FileExtension Then
                        'Get the compressed data
300                     ReDim SourceData(InfoHead(LoopC2).lngFileSize - 1)
                    
302                     Get SourceFile, InfoHead(LoopC2).lngFileStart, SourceData
                    
304                     Put UpdatedFile, , SourceData

                    End If

306                 LoopC2 = LoopC2 + 1
                Loop
            
                'If the file was replaced in the patch, we skip it
308             If LoopC2 Then
310                 If LCase$(ResInfoHead(LoopC3).strFileName) <= LCase$(InfoHead(LoopC2 - 1).strFileName) Then GoTo EndLoop2

                End If
            
                'Get the compressed data
312             ReDim SourceData(ResInfoHead(LoopC3).lngFileSize - 1)
            
314             Get OutputFile, ResInfoHead(LoopC3).lngFileStart, SourceData
            
316             Put UpdatedFile, , SourceData
EndLoop2:
318         Next LoopC3
        
            'If there was any file in the patch that would go in the bottom of the lsit we put it now
320         For LoopC2 = LoopC2 To UBound(InfoHead())

322             If LCase$(Right$(Trim$(InfoHead(LoopC2).strFileName), 3)) = FileExtension Then
                    'Get the compressed data
324                 ReDim SourceData(InfoHead(LoopC2).lngFileSize - 1)
                
326                 Get SourceFile, InfoHead(LoopC2).lngFileStart, SourceData
                
328                 Put UpdatedFile, , SourceData

                End If

330         Next LoopC2
        
            'We are done updating the file
332         Close UpdatedFile
        
            'Close and delete the old resource file
334         Close OutputFile
336         Kill OutputFilePath
        
            'Rename the new one
338         Name OutputFilePath & "2" As OutputFilePath
        
            'Deallocate the memory used by the data array
340         Erase SourceData
EndMainLoop:
342     Next loopc
    
        'Close the binary file
344     Close SourceFile
    
346     Erase InfoHead
348     Erase ResInfoHead
    
350     Extract_Patch = True
        Exit Function

ErrHandler:
352     Erase SourceData
354     Erase InfoHead
    
        Exit Function

Extract_Patch_Err:
356     Call RegistrarError(Err.Number, Err.Description, "modCompression.Extract_Patch", Erl)

358     Resume Next
    
End Function

Public Function Compress_Files(ByVal file_type As resource_file_type, _
                               ByVal resource_path As String, _
                               ByVal dest_path As String) As Boolean
        '*****************************************************************
        'Author: Juan Martín Dotuyo Dodero
        'Last Modify Date: 10/13/2004
        'Comrpesses all files to a resource file
        '*****************************************************************
    
        On Error GoTo Compress_Files_Err
    
        Dim SourceFilePath      As String

        Dim SourceFileExtension As String

        Dim OutputFilePath      As String

        Dim SourceFile          As Long

        Dim OutputFile          As Long

        Dim SourceFileName      As String

        Dim SourceData()        As Byte

        Dim FileHead            As FILEHEADER

        Dim InfoHead()          As INFOHEADER

        Dim FileNames()         As String

        Dim lngFileStart        As Long

        Dim loopc               As Long
    
        'Set up the error handler
100     On Local Error GoTo ErrHandler
    
102     Select Case file_type

            Case Graphics
104             SourceFilePath = resource_path & GRAPHIC_PATH
106             SourceFileExtension = ".bmp"
108             OutputFilePath = dest_path & "Graficos.rao"
        
110         Case Midi
112             SourceFilePath = resource_path & MIDI_PATH
114             SourceFileExtension = ".mid"
116             OutputFilePath = dest_path & "MIDI.rao"
        
118         Case MP3
120             SourceFilePath = resource_path & MP3_PATH
122             SourceFileExtension = ".mp3"
124             OutputFilePath = dest_path & "MP3.rao"
        
126         Case Wav
128             SourceFilePath = resource_path & WAV_PATH
130             SourceFileExtension = ".wav"
132             OutputFilePath = dest_path & "Sounds.rao"
            
134         Case Scripts
136             SourceFilePath = resource_path & SCRIPT_PATH
138             SourceFileExtension = ".*"
140             OutputFilePath = dest_path & "Init.rao"
        
142         Case PATCH
144             SourceFilePath = resource_path & PATCH_PATH
146             SourceFileExtension = ".*"
148             OutputFilePath = dest_path & "Patch.rao"
    
150         Case Interface
152             SourceFilePath = resource_path & INTERFACE_PATH
154             SourceFileExtension = ".gif"
156             OutputFilePath = dest_path & "Interface.rao"
            
158         Case Maps
160             SourceFilePath = resource_path & MAP_PATH
162             SourceFileExtension = ".csm"
164             OutputFilePath = dest_path & "mapas.rao"
    
        End Select
    
        'Get first file in the directoy
166     SourceFileName = Dir$(SourceFilePath & "*" & SourceFileExtension, vbNormal)
    
168     SourceFile = FreeFile
    
        'Get all other files i nthe directory
170     While SourceFileName <> ""

172         FileHead.intNumFiles = FileHead.intNumFiles + 1
        
174         ReDim Preserve FileNames(FileHead.intNumFiles - 1)
176         FileNames(FileHead.intNumFiles - 1) = LCase(SourceFileName)
        
            'Search new file
178         SourceFileName = Dir$()
        Wend
    
        'If we found none, be can't compress a thing, so we exit
180     If FileHead.intNumFiles = 0 Then
182         MsgBox "There are no files of extension " & SourceFileExtension & " in " & SourceFilePath & ".", , "Error"
            Exit Function

        End If
    
        'Sort file names alphabetically (this will make patching much easier).
184     General_Quick_Sort FileNames(), 0, UBound(FileNames)
    
        'Resize InfoHead array
186     ReDim InfoHead(FileHead.intNumFiles - 1)
        
        'Destroy file if it previuosly existed
188     If Dir(OutputFilePath, vbNormal) <> "" Then
190         Kill OutputFilePath

        End If
    
        'Open a new file
192     OutputFile = FreeFile
194     Open OutputFilePath For Binary Access Read Write As OutputFile
    
196     For loopc = 0 To FileHead.intNumFiles - 1
            'Find a free file number to use and open the file
198         SourceFile = FreeFile
200         Open SourceFilePath & FileNames(loopc) For Binary Access Read Lock Write As SourceFile
        
            'Store file name
202         InfoHead(loopc).strFileName = FileNames(loopc)
        
            'Find out how large the file is and resize the data array appropriately
204         ReDim SourceData(LOF(SourceFile) - 1)
        
            'Store the value so we can decompress it later on
206         InfoHead(loopc).lngFileSizeUncompressed = LOF(SourceFile)
        
            'Get the data from the file
208         Get SourceFile, , SourceData
        
            'Compress it
210         Compress_Data SourceData
        
            'Save it to a temp file
212         Put OutputFile, , SourceData
        
            'Set up the file header
214         FileHead.lngFileSize = FileHead.lngFileSize + UBound(SourceData) + 1
        
            'Set up the info headers
216         InfoHead(loopc).lngFileSize = UBound(SourceData) + 1
        
218         Erase SourceData
        
            'Close temp file
220         Close SourceFile
        
222         DoEvents
224     Next loopc
    
        'Finish setting the FileHeader data
226     FileHead.lngFileSize = FileHead.lngFileSize + CLng(FileHead.intNumFiles) * Len(InfoHead(0)) + Len(FileHead)
    
        'Set InfoHead data
228     lngFileStart = Len(FileHead) + CLng(FileHead.intNumFiles) * Len(InfoHead(0)) + 1

230     For loopc = 0 To FileHead.intNumFiles - 1
232         InfoHead(loopc).lngFileStart = lngFileStart
234         lngFileStart = lngFileStart + InfoHead(loopc).lngFileSize
236     Next loopc
        
        '************ Write Data
    
        'Get all data stored so far
238     ReDim SourceData(LOF(OutputFile) - 1)
240     Seek OutputFile, 1
242     Get OutputFile, , SourceData
    
244     Seek OutputFile, 1
    
        'Store the data in the file
246     Put OutputFile, , FileHead
248     Put OutputFile, , InfoHead
250     Put OutputFile, , SourceData
    
        'Close the file
252     Close OutputFile
    
254     Erase InfoHead
256     Erase SourceData
        Exit Function

ErrHandler:
258     Erase SourceData
260     Erase InfoHead
        'Display an error message if it didn't work
262     MsgBox "Unable to create binary file. Reason: " & Err.Number & " : " & Err.Description, vbOKOnly, "Error"
    
        Exit Function

Compress_Files_Err:
264     Call RegistrarError(Err.Number, Err.Description, "modCompression.Compress_Files", Erl)

266     Resume Next
    
End Function

Public Function Extract_File(ByVal file_type As resource_file_type, _
                             ByVal resource_path As String, _
                             ByVal file_name As String, _
                             ByVal OutputFilePath As String, _
                             Optional ByVal UseOutputFolder As Boolean = False) As Boolean
        '*****************************************************************
        'Author: Juan Martín Dotuyo Dodero
        'Last Modify Date: 10/13/2004
        'Extracts all files from a resource file
        '*****************************************************************
    
        On Error GoTo Extract_File_Err
    
        Dim loopc          As Long

        Dim SourceFilePath As String

        Dim SourceData()   As Byte

        Dim InfoHead       As INFOHEADER

        Dim handle         As Integer
    
        'Set up the error handler
100     On Local Error GoTo ErrHandler
    
102     Select Case file_type

            Case Graphics

104             If UseOutputFolder Then
106                 SourceFilePath = resource_path & OUTPUT_PATH & "Graficos.rao"
                Else
108                 SourceFilePath = resource_path & "\Graficos.rao"

                End If
            
110         Case Midi

112             If UseOutputFolder Then
114                 SourceFilePath = resource_path & OUTPUT_PATH & "MIDI.rao"
                Else
116                 SourceFilePath = resource_path & "\MIDI.rao"

                End If
        
118         Case MP3

120             If UseOutputFolder Then
122                 SourceFilePath = resource_path & OUTPUT_PATH & "MP3.rao"
                Else
124                 SourceFilePath = resource_path & "\MP3.rao"

                End If
        
126         Case Wav

128             If UseOutputFolder Then
130                 SourceFilePath = resource_path & OUTPUT_PATH & "Sounds.rao"
                Else
132                 SourceFilePath = resource_path & "\Sounds.rao"

                End If
        
134         Case Scripts

136             If UseOutputFolder Then
138                 SourceFilePath = resource_path & OUTPUT_PATH & "init.rao"
                Else
140                 SourceFilePath = resource_path & "\init.rao"
                
                End If
        
142         Case Interface

144             If UseOutputFolder Then
146                 SourceFilePath = resource_path & OUTPUT_PATH & "Interface.rao"
                Else
148                 SourceFilePath = resource_path & "\Interface.rao"

                End If
            
150         Case Maps

152             If UseOutputFolder Then
154                 SourceFilePath = resource_path & OUTPUT_PATH & "mapas.rao"
                Else
156                 SourceFilePath = resource_path & "\mapas.rao"

                End If
        
158         Case Else
                Exit Function

        End Select
    
        'Find the Info Head of the desired file
160     InfoHead = File_Find(SourceFilePath, file_name)
    
162     If InfoHead.strFileName = "" Or InfoHead.lngFileSize = 0 Then Exit Function

        'Open the binary file
164     handle = FreeFile
166     Open SourceFilePath For Binary Access Read Lock Write As handle
    
        'Check the file for validity
        'If LOF(handle) <> InfoHead.lngFileSize Then
        '    Close handle
        '    MsgBox "Resource file " & SourceFilePath & " seems to be corrupted.", , "Error"
        '    Exit Function
        'End If
    
        'Make sure there is enough space in the HD
168     If InfoHead.lngFileSizeUncompressed > General_Drive_Get_Free_Bytes(Left$(App.Path, 3)) Then
170         Close handle
172         MsgBox "There is not enough drive space to extract the compressed file.", , "Error"
            Exit Function

        End If
    
        'Extract file from the binary file
    
        'Resize the byte data array
174     ReDim SourceData(InfoHead.lngFileSize - 1)
    
        'Get the data
176     Get handle, InfoHead.lngFileStart, SourceData
    
        'Decompress all data
178     Decompress_Data SourceData, InfoHead.lngFileSizeUncompressed
    
        'Close the binary file
180     Close handle
    
        'Get a free handler
182     handle = FreeFile
    
184     Open OutputFilePath & InfoHead.strFileName For Binary As handle
    
186     Put handle, 1, SourceData
    
188     Close handle
    
190     Erase SourceData
        
192     Extract_File = True
        Exit Function

ErrHandler:
194     Close handle
196     Erase SourceData

        'Display an error message if it didn't work
        ' MsgBox "Unable to decode binary file. Reason: " & Err.Number & " : " & Err.Description, vbOKOnly, "Error"
    
        Exit Function

Extract_File_Err:
198     Call RegistrarError(Err.Number, Err.Description, "modCompression.Extract_File", Erl)

200     Resume Next
    
End Function

Public Sub Delete_File(ByVal file_path As String)

        '*****************************************************************
        'Author: Juan Martín Dotuyo Dodero
        'Last Modify Date: 3/03/2005
        'Deletes a resource files
        '*****************************************************************
        Dim handle As Integer

        Dim data() As Byte
    
        On Error GoTo Error_Handler
    
        'We open the file to delete
100     handle = FreeFile
102     Open file_path For Binary Access Write Lock Read As handle
    
        'We replace all the bytes in it with 0s
104     ReDim data(LOF(handle) - 1)
106     Put handle, 1, data
    
        'We close the file
108     Close handle
    
        'Now we delete it, knowing that if they retrieve it (some antivirus may create backup copies of deleted files), it will be useless
110     Kill file_path
    
        Exit Sub
    
Error_Handler:
112     Kill file_path
        
End Sub

Private Function File_Find(ByVal resource_file_path As String, _
                           ByVal file_name As String) As INFOHEADER

        '**************************************************************
        'Author: Juan Martín Sotuyo Dodero
        'Last Modify Date: 5/04/2005
        'Looks for a compressed file in a resource file. Uses binary search ;)
        '**************************************************************
        On Error GoTo ErrHandler

        Dim max          As Integer  'Max index

        Dim min          As Integer  'Min index

        Dim mid          As Integer  'Middle index

        Dim file_handler As Integer

        Dim file_head    As FILEHEADER

        Dim info_head    As INFOHEADER
    
        'Fill file name with spaces for compatibility
100     If Len(file_name) < Len(info_head.strFileName) Then file_name = file_name & Space$(Len(info_head.strFileName) - Len(file_name))
    
        'Open resource file
102     file_handler = FreeFile
104     Open resource_file_path For Binary Access Read Lock Write As file_handler
    
        'Get file head
106     Get file_handler, 1, file_head
    
108     min = 1
110     max = file_head.intNumFiles
    
112     Do While min <= max
114         mid = (min + max) / 2
        
            'Get the info header of the appropiate compressed file
116         Get file_handler, CLng(Len(file_head) + CLng(Len(info_head)) * CLng((mid - 1)) + 1), info_head
                
118         If file_name < info_head.strFileName Then
120             If max = mid Then
122                 max = max - 1
                Else
124                 max = mid

                End If

126         ElseIf file_name > info_head.strFileName Then

128             If min = mid Then
130                 min = min + 1
                Else
132                 min = mid

                End If

            Else
                'Copy info head
134             File_Find = info_head
            
                'Close file and exit
136             Close file_handler
                Exit Function

            End If

        Loop
    
ErrHandler:
        'Close file
138     Close file_handler
140     File_Find.strFileName = ""
142     File_Find.lngFileSize = 0

End Function

Public Function General_Drive_Get_Free_Bytes(ByVal DriveName As String) As Currency
        '**************************************************************
        'Author: Juan Martín Sotuyo Dodero
        'Last Modify Date: 6/07/2004
        '
        '**************************************************************
    
        On Error GoTo General_Drive_Get_Free_Bytes_Err
    
        Dim retval As Long

        Dim FB     As Currency

        Dim BT     As Currency

        Dim FBT    As Currency
    
100     retval = GetDiskFreeSpace(Left(DriveName, 2), FB, BT, FBT)
    
102     General_Drive_Get_Free_Bytes = FB * 10000 'convert result to actual size in bytes
    
        Exit Function

General_Drive_Get_Free_Bytes_Err:
104     Call RegistrarError(Err.Number, Err.Description, "modCompression.General_Drive_Get_Free_Bytes", Erl)

106     Resume Next
    
End Function

Public Sub General_Quick_Sort(ByRef SortArray As Variant, _
                              ByVal First As Long, _
                              ByVal Last As Long)
        '**************************************************************
        'Author: juan Martín Sotuyo Dodero
        'Last Modify Date: 3/03/2005
        'Good old QuickSort algorithm :)
        '**************************************************************
    
        On Error GoTo General_Quick_Sort_Err
    
        Dim Low            As Long, High As Long

        Dim temp           As Variant

        Dim List_Separator As Variant
    
100     Low = First
102     High = Last
104     List_Separator = SortArray((First + Last) / 2)

106     Do While (Low <= High)
108         Do While SortArray(Low) < List_Separator
110             Low = Low + 1
            Loop

112         Do While SortArray(High) > List_Separator
114             High = High - 1
            Loop

116         If Low <= High Then
118             temp = SortArray(Low)
120             SortArray(Low) = SortArray(High)
122             SortArray(High) = temp
124             Low = Low + 1
126             High = High - 1

            End If

        Loop

128     If First < High Then General_Quick_Sort SortArray, First, High
130     If Low < Last Then General_Quick_Sort SortArray, Low, Last
    
        Exit Sub

General_Quick_Sort_Err:
132     Call RegistrarError(Err.Number, Err.Description, "modCompression.General_Quick_Sort", Erl)

134     Resume Next
    
End Sub

Public Function General_Load_Picture_From_Resource(ByVal picture_file_name As String) As IPicture
        '**************************************************************
        'Author: Augusto José Rando
        'Last Modify Date: 6/11/2005
        'Loads a picture from a resource file and returns it
        '**************************************************************
    
        On Error GoTo General_Load_Picture_From_Resource_Err

        'On Error GoTo ErrorHandler

100     If Extract_File(Interface, App.Path & "\..\Recursos\OUTPUT", picture_file_name, Windows_Temp_Dir, False) Then
102         Set General_Load_Picture_From_Resource = LoadPicture(Windows_Temp_Dir & picture_file_name)
104         Call Delete_File(Windows_Temp_Dir & picture_file_name)
        Else
106         Set General_Load_Picture_From_Resource = Nothing

        End If

        Exit Function

ErrorHandler:

108     If FileExist(Windows_Temp_Dir & picture_file_name, vbNormal) Then
110         Call Delete_File(Windows_Temp_Dir & picture_file_name)

        End If
    
        Exit Function

General_Load_Picture_From_Resource_Err:
112     Call RegistrarError(Err.Number, Err.Description, "modCompression.General_Load_Picture_From_Resource", Erl)

114     Resume Next
    
End Function

