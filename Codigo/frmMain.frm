VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form FrmMain 
   Appearance      =   0  'Flat
   BackColor       =   &H80000000&
   Caption         =   "TxtWav.Text = ""508-509"""
   ClientHeight    =   14595
   ClientLeft      =   1950
   ClientTop       =   1005
   ClientWidth     =   24255
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00000000&
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   973
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1617
   Visible         =   0   'False
   Begin VB.PictureBox pPaneles 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   4395
      Left            =   120
      ScaleHeight     =   4365
      ScaleWidth      =   4365
      TabIndex        =   4
      Top             =   3675
      Width           =   4395
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   0
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   0
         Tag             =   "Superficie"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin WorldEditor.lvButtons_H cSeleccionarSuperficie 
            Height          =   735
            Left            =   2400
            TabIndex        =   64
            Top             =   3480
            Visible         =   0   'False
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   1296
            Caption         =   "&Insertar Grafico"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.ComboBox cFiltro 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Index           =   0
            Left            =   600
            TabIndex        =   60
            Top             =   2760
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.ComboBox cCapas 
            Appearance      =   0  'Flat
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   315
            ItemData        =   "frmMain.frx":628A
            Left            =   1080
            List            =   "frmMain.frx":628C
            TabIndex        =   1
            TabStop         =   0   'False
            Text            =   "1"
            Top             =   3120
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.ComboBox cGrh 
            Appearance      =   0  'Flat
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Left            =   2880
            TabIndex        =   61
            Text            =   "1"
            Top             =   3120
            Visible         =   0   'False
            Width           =   1335
         End
         Begin WorldEditor.lvButtons_H cQuitarEnEstaCapa 
            Height          =   375
            Left            =   120
            TabIndex        =   63
            Top             =   3480
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            Caption         =   "&Quitar en esta Capa"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cQuitarEnTodasLasCapas 
            Height          =   375
            Left            =   120
            TabIndex        =   62
            Top             =   3840
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            Caption         =   "Quitar en &Capas 2 y 3"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.ListBox lListado 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   2580
            Index           =   0
            ItemData        =   "frmMain.frx":628E
            Left            =   120
            List            =   "frmMain.frx":6290
            Sorted          =   -1  'True
            TabIndex        =   59
            Tag             =   "-1"
            Top             =   120
            Visible         =   0   'False
            Width           =   4095
         End
         Begin VB.Label lbFiltrar 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Filtrar:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Index           =   0
            Left            =   120
            TabIndex        =   21
            Top             =   2820
            Visible         =   0   'False
            Width           =   450
         End
         Begin VB.Label lbCapas 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Capa Actual:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Left            =   120
            TabIndex        =   20
            Top             =   3195
            Visible         =   0   'False
            Width           =   930
         End
         Begin VB.Label lbGrh 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Sup Actual:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Left            =   2040
            TabIndex        =   19
            Top             =   3195
            Visible         =   0   'False
            Width           =   840
         End
      End
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   2
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   200
         Tag             =   "Bloqueos"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin WorldEditor.lvButtons_H cQuitarBloqueo 
            Height          =   975
            Left            =   120
            TabIndex        =   53
            Top             =   840
            Visible         =   0   'False
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   1720
            Caption         =   "&Quitar Bloqueos"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cInsertarBloqueo 
            Height          =   615
            Left            =   120
            TabIndex        =   52
            Top             =   2040
            Visible         =   0   'False
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   1085
            Caption         =   "&Insertar Bloqueos"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.CommandButton BloqAll 
            Caption         =   "X"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1905
            TabIndex        =   167
            Top             =   3225
            Visible         =   0   'False
            Width           =   255
         End
         Begin VB.CheckBox chkBloqueo 
            BackColor       =   &H80000000&
            Caption         =   "N"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   1905
            TabIndex        =   166
            Top             =   2865
            Value           =   1  'Checked
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.CheckBox chkBloqueo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000000&
            Caption         =   "O"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   1305
            TabIndex        =   165
            Top             =   3225
            Value           =   1  'Checked
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.CheckBox chkBloqueo 
            BackColor       =   &H80000000&
            Caption         =   "S"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   1905
            TabIndex        =   164
            Top             =   3585
            Value           =   1  'Checked
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.CheckBox chkBloqueo 
            BackColor       =   &H80000000&
            Caption         =   "E"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   2265
            TabIndex        =   163
            Top             =   3225
            Value           =   1  'Checked
            Visible         =   0   'False
            Width           =   495
         End
      End
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   5
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   203
         Tag             =   "Objetos"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin WorldEditor.lvButtons_H cMoverObj 
            Height          =   375
            Left            =   120
            TabIndex        =   209
            Top             =   3500
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            Caption         =   "Mover OBJ's"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cQuitarFunc 
            Height          =   375
            Index           =   2
            Left            =   120
            TabIndex        =   57
            Top             =   3880
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            Caption         =   "&Quitar OBJ's"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cInsertarFunc 
            Height          =   735
            Index           =   2
            Left            =   2400
            TabIndex        =   58
            Top             =   3480
            Visible         =   0   'False
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   1296
            Caption         =   "&Insertar Objetos"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.ComboBox cCantFunc 
            Appearance      =   0  'Flat
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Index           =   2
            ItemData        =   "frmMain.frx":6292
            Left            =   840
            List            =   "frmMain.frx":6294
            TabIndex        =   204
            Text            =   "1"
            Top             =   3120
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.ComboBox cFiltro 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Index           =   3
            Left            =   600
            TabIndex        =   54
            Top             =   2760
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.ComboBox cNumFunc 
            Appearance      =   0  'Flat
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Index           =   2
            ItemData        =   "frmMain.frx":6296
            Left            =   3360
            List            =   "frmMain.frx":6298
            TabIndex        =   56
            Text            =   "1"
            Top             =   3120
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.ListBox lListado 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   2580
            Index           =   3
            ItemData        =   "frmMain.frx":629A
            Left            =   120
            List            =   "frmMain.frx":629C
            Sorted          =   -1  'True
            TabIndex        =   55
            Tag             =   "-1"
            Top             =   120
            Visible         =   0   'False
            Width           =   4095
         End
         Begin VB.Label lNumFunc 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Numero de OBJ:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Index           =   2
            Left            =   2160
            TabIndex        =   15
            Top             =   3195
            Visible         =   0   'False
            Width           =   1170
         End
         Begin VB.Label lCantFunc 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Cantidad:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Index           =   2
            Left            =   120
            TabIndex        =   14
            Top             =   3195
            Visible         =   0   'False
            Width           =   675
         End
         Begin VB.Label lbFiltrar 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Filtrar:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Index           =   3
            Left            =   120
            TabIndex        =   13
            Top             =   2820
            Visible         =   0   'False
            Width           =   450
         End
      End
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   7
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   206
         Tag             =   "Particulas"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin VB.TextBox txtParticleFilter 
            BackColor       =   &H80000007&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   285
            Left            =   120
            TabIndex        =   192
            Top             =   3480
            Visible         =   0   'False
            Width           =   2055
         End
         Begin WorldEditor.lvButtons_H insertarParticula 
            Height          =   375
            Left            =   2280
            TabIndex        =   90
            Top             =   3840
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   661
            Caption         =   "&Insertar Particula"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H quitarparticula 
            Height          =   375
            Left            =   120
            TabIndex        =   89
            Top             =   3840
            Visible         =   0   'False
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   661
            Caption         =   "&Quitar Particula"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.TextBox numerodeparticula 
            BackColor       =   &H00000000&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   2280
            TabIndex        =   85
            Text            =   "0"
            Top             =   3480
            Visible         =   0   'False
            Width           =   1935
         End
         Begin VB.ListBox ListaParticulas 
            Appearance      =   0  'Flat
            BackColor       =   &H80000001&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   3390
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   94
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
      End
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   6
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   205
         Tag             =   "Triggers"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin VB.ListBox lListado 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   3210
            Index           =   4
            ItemData        =   "frmMain.frx":629E
            Left            =   120
            List            =   "frmMain.frx":62A0
            TabIndex        =   46
            Tag             =   "-1"
            Top             =   120
            Visible         =   0   'False
            Width           =   4095
         End
         Begin WorldEditor.lvButtons_H cInsertarTrigger 
            Height          =   375
            Left            =   2400
            TabIndex        =   45
            Top             =   3860
            Visible         =   0   'False
            Width           =   1845
            _ExtentX        =   3254
            _ExtentY        =   661
            Caption         =   "&Insertar Trigger"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cVerTriggers 
            Height          =   375
            Left            =   120
            TabIndex        =   44
            Top             =   3470
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            Caption         =   "&Mostrar Trigger's"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cQuitarTrigger 
            Height          =   375
            Left            =   120
            TabIndex        =   43
            Top             =   3860
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            Caption         =   "&Quitar Trigger's"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H TiggerEspecial 
            Height          =   375
            Left            =   2400
            TabIndex        =   131
            Top             =   3470
            Visible         =   0   'False
            Width           =   1845
            _ExtentX        =   3254
            _ExtentY        =   661
            Caption         =   "&Trigger Especial"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
      End
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   3
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   201
         Tag             =   "NPCs"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin WorldEditor.lvButtons_H cQuitarFunc 
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   50
            Top             =   3840
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            Caption         =   "&Quitar NPC's"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cInsertarFunc 
            Height          =   375
            Index           =   0
            Left            =   2400
            TabIndex        =   51
            Top             =   3840
            Visible         =   0   'False
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   661
            Caption         =   "&Insertar NPC's"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.ComboBox cFiltro 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Index           =   1
            Left            =   600
            TabIndex        =   48
            Top             =   2760
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.ComboBox cNumFunc 
            Appearance      =   0  'Flat
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Index           =   0
            ItemData        =   "frmMain.frx":62A2
            Left            =   1400
            List            =   "frmMain.frx":62A4
            TabIndex        =   49
            Text            =   "1"
            Top             =   3120
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.ListBox lListado 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   2580
            Index           =   1
            ItemData        =   "frmMain.frx":62A6
            Left            =   120
            List            =   "frmMain.frx":62A8
            Sorted          =   -1  'True
            TabIndex        =   47
            Tag             =   "-1"
            Top             =   120
            Visible         =   0   'False
            Width           =   4095
         End
         Begin WorldEditor.lvButtons_H cMoverNpc 
            Height          =   375
            Left            =   2400
            TabIndex        =   193
            Top             =   3440
            Visible         =   0   'False
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   661
            Caption         =   "&Mover NPC's"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.Label lNumFunc 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Numero de NPC:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Index           =   0
            Left            =   120
            TabIndex        =   12
            Top             =   3195
            Visible         =   0   'False
            Width           =   1170
         End
         Begin VB.Label lbFiltrar 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Filtrar:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Index           =   1
            Left            =   120
            TabIndex        =   11
            Top             =   2820
            Visible         =   0   'False
            Width           =   450
         End
      End
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   1
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   199
         Tag             =   "Traslados"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin WorldEditor.lvButtons_H cUnionManual 
            Height          =   375
            Left            =   240
            TabIndex        =   76
            Top             =   2160
            Visible         =   0   'False
            Width           =   3855
            _ExtentX        =   6800
            _ExtentY        =   661
            Caption         =   "&Union con Mapa Adyacente (manual)"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   0
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cInsertarTrans 
            Height          =   375
            Left            =   240
            TabIndex        =   74
            Top             =   1440
            Visible         =   0   'False
            Width           =   3855
            _ExtentX        =   6800
            _ExtentY        =   661
            Caption         =   "&Insertar Translado"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.TextBox tTMapa 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   315
            Left            =   1200
            TabIndex        =   71
            Text            =   "1"
            Top             =   240
            Visible         =   0   'False
            Width           =   2900
         End
         Begin VB.TextBox tTX 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   315
            Left            =   1200
            TabIndex        =   72
            Text            =   "1"
            Top             =   600
            Visible         =   0   'False
            Width           =   2900
         End
         Begin VB.TextBox tTY 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   315
            Left            =   1200
            TabIndex        =   73
            Text            =   "1"
            Top             =   960
            Visible         =   0   'False
            Width           =   2900
         End
         Begin WorldEditor.lvButtons_H cInsertarTransOBJ 
            Height          =   375
            Left            =   240
            TabIndex        =   75
            Top             =   1800
            Visible         =   0   'False
            Width           =   3855
            _ExtentX        =   6800
            _ExtentY        =   661
            Caption         =   "Colocar automaticamente &Objeto"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cUnionAuto 
            Height          =   375
            Left            =   240
            TabIndex        =   77
            Top             =   2520
            Visible         =   0   'False
            Width           =   3855
            _ExtentX        =   6800
            _ExtentY        =   661
            Caption         =   "Union con Mapas &Adyacentes (auto)"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   0
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cQuitarTrans 
            Height          =   375
            Left            =   240
            TabIndex        =   78
            Top             =   2880
            Visible         =   0   'False
            Width           =   3855
            _ExtentX        =   6800
            _ExtentY        =   661
            Caption         =   "&Quitar Translados"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.Label lYver 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Y vertical:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Left            =   240
            TabIndex        =   81
            Top             =   1005
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label lXhor 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "X horizontal:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Left            =   240
            TabIndex        =   80
            Top             =   645
            Visible         =   0   'False
            Width           =   900
         End
         Begin VB.Label lMapN 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Mapa:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Left            =   240
            TabIndex        =   79
            Top             =   285
            Visible         =   0   'False
            Width           =   435
         End
      End
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   4
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   202
         Tag             =   "NPCs Hostiles"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin WorldEditor.lvButtons_H cInsertarFunc 
            Height          =   735
            Index           =   1
            Left            =   240
            TabIndex        =   70
            Top             =   3360
            Visible         =   0   'False
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   1296
            Caption         =   "&Insertar NPC's"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H cQuitarFunc 
            Height          =   375
            Index           =   1
            Left            =   120
            TabIndex        =   69
            Top             =   3840
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            Caption         =   "&Quitar NPC's"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.ComboBox cNumFunc 
            Appearance      =   0  'Flat
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Index           =   1
            ItemData        =   "frmMain.frx":62AA
            Left            =   3360
            List            =   "frmMain.frx":62AC
            TabIndex        =   68
            Text            =   "500"
            Top             =   3120
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.ComboBox cCantFunc 
            Appearance      =   0  'Flat
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Index           =   1
            ItemData        =   "frmMain.frx":62AE
            Left            =   840
            List            =   "frmMain.frx":62B0
            TabIndex        =   65
            Text            =   "1"
            Top             =   3120
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.ListBox lListado 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   2580
            Index           =   2
            ItemData        =   "frmMain.frx":62B2
            Left            =   4440
            List            =   "frmMain.frx":62B4
            Sorted          =   -1  'True
            TabIndex        =   67
            Tag             =   "-1"
            Top             =   120
            Visible         =   0   'False
            Width           =   4095
         End
         Begin VB.ComboBox cFiltro 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   330
            Index           =   2
            Left            =   600
            TabIndex        =   66
            Top             =   2760
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.Label lNumFunc 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Numero de NPC:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Index           =   1
            Left            =   2160
            TabIndex        =   18
            Top             =   3195
            Visible         =   0   'False
            Width           =   1170
         End
         Begin VB.Label lCantFunc 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Cantidad:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Index           =   1
            Left            =   120
            TabIndex        =   17
            Top             =   3195
            Visible         =   0   'False
            Width           =   675
         End
         Begin VB.Label lbFiltrar 
            AutoSize        =   -1  'True
            BackColor       =   &H80000012&
            Caption         =   "Filtrar:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   210
            Index           =   2
            Left            =   120
            TabIndex        =   16
            Top             =   2820
            Visible         =   0   'False
            Width           =   450
         End
      End
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   8
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   207
         Tag             =   "Luces"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin VB.TextBox ColorLuz 
            BackColor       =   &H00000000&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   240
            TabIndex        =   92
            Text            =   "0"
            Top             =   2640
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.PictureBox LuzColor 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   600
            ScaleHeight     =   315
            ScaleWidth      =   315
            TabIndex        =   91
            Top             =   960
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox RangoLuz 
            BackColor       =   &H00000000&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   1200
            TabIndex        =   86
            Text            =   "0"
            Top             =   960
            Visible         =   0   'False
            Width           =   2055
         End
         Begin WorldEditor.lvButtons_H insertarLuz 
            Height          =   375
            Left            =   240
            TabIndex        =   87
            Top             =   1800
            Visible         =   0   'False
            Width           =   3855
            _ExtentX        =   6800
            _ExtentY        =   661
            Caption         =   "&Insertar Luz"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin WorldEditor.lvButtons_H QuitarLuz 
            Height          =   375
            Left            =   240
            TabIndex        =   88
            Top             =   2160
            Visible         =   0   'False
            Width           =   3855
            _ExtentX        =   6800
            _ExtentY        =   661
            Caption         =   "&Quitar Luz"
            CapAlign        =   2
            BackStyle       =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            cGradient       =   0
            Mode            =   1
            Value           =   0   'False
            cBack           =   -2147483633
         End
         Begin VB.Label Label8 
            BackStyle       =   0  'Transparent
            Caption         =   "Si el rango es mayor a 100 la luz se convierte en redonda."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   360
            TabIndex        =   134
            Top             =   3120
            Visible         =   0   'False
            Width           =   3135
         End
      End
      Begin VB.PictureBox picPanel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4365
         Index           =   9
         Left            =   0
         ScaleHeight     =   4365
         ScaleWidth      =   4365
         TabIndex        =   208
         Tag             =   "Casas"
         Top             =   0
         Visible         =   0   'False
         Width           =   4365
         Begin VB.ListBox lstHouses 
            BackColor       =   &H80000012&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000014&
            Height          =   2580
            Left            =   120
            TabIndex        =   197
            Top             =   120
            Visible         =   0   'False
            Width           =   4095
         End
         Begin VB.CommandButton cmdInsertHouse 
            Caption         =   "Insertar Casa"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   120
            TabIndex        =   198
            Top             =   2760
            Visible         =   0   'False
            Width           =   4095
         End
      End
      Begin VB.Timer Timer4 
         Enabled         =   0   'False
         Interval        =   600
         Left            =   1320
         Top             =   120
      End
      Begin VB.Timer Timer2 
         Interval        =   1000
         Left            =   240
         Top             =   3120
      End
      Begin MSComDlg.CommonDialog CommonDialog1 
         Left            =   120
         Top             =   600
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Timer Timer1 
         Enabled         =   0   'False
         Interval        =   1000
         Left            =   240
         Top             =   120
      End
      Begin VB.PictureBox Picture5 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   6
         Top             =   0
         Width           =   0
      End
      Begin VB.PictureBox Picture6 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   7
         Top             =   0
         Width           =   0
      End
      Begin VB.PictureBox Picture7 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   8
         Top             =   0
         Width           =   0
      End
      Begin VB.PictureBox Picture8 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   9
         Top             =   0
         Width           =   0
      End
      Begin VB.PictureBox Picture9 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   10
         Top             =   0
         Width           =   0
      End
      Begin VB.PictureBox Picture11 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   42
         Top             =   0
         Width           =   0
      End
   End
   Begin VB.PictureBox Picture4 
      BackColor       =   &H8000000B&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   22680
      Picture         =   "frmMain.frx":62B6
      ScaleHeight     =   1035
      ScaleWidth      =   1035
      TabIndex        =   186
      TabStop         =   0   'False
      Top             =   3360
      Width           =   1095
   End
   Begin VB.TextBox StatTxt 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   2220
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      TabStop         =   0   'False
      Text            =   "frmMain.frx":92FA
      Top             =   8100
      Width           =   4395
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H80000000&
      BorderStyle     =   0  'None
      FillColor       =   &H80000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   3660
      Left            =   120
      ScaleHeight     =   244
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   293
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   75
      Width           =   4395
      Begin VB.PictureBox PreviewGrh 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         FillColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   3540
         Left            =   0
         ScaleHeight     =   236
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   293
         TabIndex        =   3
         Top             =   0
         Visible         =   0   'False
         Width           =   4395
         Begin VB.Shape Cual 
            BorderColor     =   &H0000FF00&
            BorderStyle     =   3  'Dot
            DrawMode        =   7  'Invert
            FillColor       =   &H0080FF80&
            Height          =   495
            Left            =   0
            Top             =   0
            Visible         =   0   'False
            Width           =   495
         End
      End
   End
   Begin WorldEditor.lvButtons_H LvBMundo 
      Height          =   375
      Index           =   23
      Left            =   22320
      TabIndex        =   184
      Top             =   2520
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
      Caption         =   "Mundo"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      cBack           =   -2147483633
   End
   Begin VB.PictureBox renderer 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   12975
      Left            =   4800
      ScaleHeight     =   865
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1145
      TabIndex        =   181
      Top             =   1560
      Width           =   17175
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000000&
      Caption         =   "Opcin Grh"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   16320
      TabIndex        =   159
      Top             =   0
      Width           =   5655
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   18
         Left            =   120
         TabIndex        =   160
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Grh Normal"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   21
         Left            =   2040
         TabIndex        =   162
         Top             =   600
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         Caption         =   "Reemplazo GRH"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   22
         Left            =   2040
         TabIndex        =   182
         Top             =   240
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   661
         Caption         =   "Limpiar Luz,Particula,Trigger's"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBToolsHaracin 
         Height          =   375
         Index           =   23
         Left            =   3720
         TabIndex        =   185
         Top             =   600
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Tools Haracin"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
   End
   Begin VB.Frame FraOpciones 
      BackColor       =   &H80000000&
      Caption         =   "Opciones"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6375
      Left            =   22080
      TabIndex        =   135
      Top             =   120
      Width           =   3135
      Begin VB.CommandButton cmdDM 
         Caption         =   "O"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   4
         Left            =   600
         Style           =   1  'Graphical
         TabIndex        =   140
         Top             =   480
         Width           =   240
      End
      Begin VB.CommandButton cmdDM 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   3
         Left            =   600
         Picture         =   "frmMain.frx":933A
         Style           =   1  'Graphical
         TabIndex        =   139
         Top             =   720
         Width           =   240
      End
      Begin VB.CommandButton cmdDM 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   2
         Left            =   840
         Picture         =   "frmMain.frx":9621
         Style           =   1  'Graphical
         TabIndex        =   138
         Top             =   480
         Width           =   240
      End
      Begin VB.CommandButton cmdDM 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   360
         Picture         =   "frmMain.frx":9910
         Style           =   1  'Graphical
         TabIndex        =   137
         Top             =   480
         Width           =   240
      End
      Begin VB.CommandButton cmdDM 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   0
         Left            =   600
         Picture         =   "frmMain.frx":9C00
         Style           =   1  'Graphical
         TabIndex        =   136
         Top             =   240
         Width           =   240
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   141
         ToolTipText     =   "Ver/Ocultar bloqueos"
         Top             =   1500
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         Image           =   "frmMain.frx":9EF2
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   1
         Left            =   1200
         TabIndex        =   142
         ToolTipText     =   "Ver/Ocultar traslados"
         Top             =   1500
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         Image           =   "frmMain.frx":AB44
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   2
         Left            =   1680
         TabIndex        =   143
         ToolTipText     =   "Ver/Ocultar objetos"
         Top             =   1500
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         Image           =   "frmMain.frx":B796
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   3
         Left            =   720
         TabIndex        =   144
         ToolTipText     =   "Ver/Ocultar triggers"
         Top             =   1500
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         Image           =   "frmMain.frx":C3E8
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   4
         Left            =   240
         TabIndex        =   145
         ToolTipText     =   "Ver/Ocultar capa 1"
         Top             =   1080
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         Caption         =   "1"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   5
         Left            =   720
         TabIndex        =   146
         ToolTipText     =   "Ver/Ocultar capa 2"
         Top             =   1080
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         Caption         =   "2"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   6
         Left            =   1200
         TabIndex        =   147
         ToolTipText     =   "Ver/Ocultar capa 3"
         Top             =   1080
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         Caption         =   "3"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   7
         Left            =   1680
         TabIndex        =   148
         ToolTipText     =   "Ver/Ocultar capa 4"
         Top             =   1080
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         Caption         =   "4"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   8
         Left            =   240
         TabIndex        =   149
         Top             =   3840
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Magic Mapas"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   9
         Left            =   240
         TabIndex        =   150
         Top             =   2760
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Ins Traslados"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   10
         Left            =   240
         TabIndex        =   151
         Top             =   3480
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Copy  manual"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   11
         Left            =   1200
         TabIndex        =   152
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         Caption         =   "Ir Map"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   12
         Left            =   240
         TabIndex        =   153
         Top             =   1920
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Visor GRHs"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   13
         Left            =   240
         TabIndex        =   154
         Top             =   4440
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Copy Norte"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   855
         Index           =   14
         Left            =   240
         TabIndex        =   155
         Top             =   4920
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   1508
         Caption         =   "Copy Oeste"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   855
         Index           =   15
         Left            =   1200
         TabIndex        =   156
         Top             =   4920
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   1508
         Caption         =   "Copy  Este"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   16
         Left            =   240
         TabIndex        =   157
         Top             =   5880
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Copy  Sur"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   17
         Left            =   1200
         TabIndex        =   158
         Top             =   600
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         Caption         =   "Bloq"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   20
         Left            =   240
         TabIndex        =   161
         Top             =   3120
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Sup x Bloques"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   23
         Left            =   2160
         TabIndex        =   191
         ToolTipText     =   "Ver/Ocultar capa 5"
         Top             =   1080
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         Caption         =   "5"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   24
         Left            =   2160
         TabIndex        =   194
         ToolTipText     =   "Ver/Ocultar marca de luces"
         Top             =   1500
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         Caption         =   "L"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
      Begin WorldEditor.lvButtons_H LvBOpcion 
         Height          =   375
         Index           =   25
         Left            =   2640
         TabIndex        =   195
         ToolTipText     =   "Ver/Ocultar marca de partï¿½culas"
         Top             =   1500
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         Caption         =   "P"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   -2147483633
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   4095
      Left            =   120
      ScaleHeight     =   273
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   289
      TabIndex        =   133
      Top             =   10440
      Width           =   4335
   End
   Begin VB.PictureBox MiniMapas2 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000B&
      Height          =   1200
      Left            =   4920
      ScaleHeight     =   91.954
      ScaleMode       =   0  'User
      ScaleWidth      =   85.556
      TabIndex        =   130
      Top             =   120
      Visible         =   0   'False
      Width           =   1155
   End
   Begin RichTextLib.RichTextBox RichTextBox1 
      Height          =   3735
      Left            =   25320
      TabIndex        =   119
      Top             =   9000
      Width           =   3075
      _ExtentX        =   5424
      _ExtentY        =   6588
      _Version        =   393217
      BackColor       =   0
      BorderStyle     =   0
      Enabled         =   -1  'True
      TextRTF         =   $"frmMain.frx":D03A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000000&
      Caption         =   "Informacion del Mapa"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8055
      Left            =   22080
      TabIndex        =   101
      Top             =   6480
      Width           =   3135
      Begin VB.CommandButton cmdNombreAuto 
         Caption         =   "AutoName"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1150
         TabIndex        =   189
         Top             =   6720
         Width           =   900
      End
      Begin VB.CheckBox MapFlags 
         BackColor       =   &H80000000&
         Caption         =   "Patreon"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   8
         Left            =   1200
         TabIndex        =   188
         Top             =   5400
         Width           =   1215
      End
      Begin VB.CheckBox MapFlags 
         BackColor       =   &H80000000&
         Caption         =   "Solo grupos"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   187
         Top             =   6120
         Width           =   1935
      End
      Begin VB.CheckBox MapFlags 
         BackColor       =   &H80000000&
         Caption         =   "Sin mascotas/invocar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   183
         Top             =   5880
         Width           =   1935
      End
      Begin VB.TextBox OutY 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1080
         TabIndex        =   180
         Text            =   "0"
         Top             =   7200
         Width           =   495
      End
      Begin VB.TextBox OutX 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   600
         TabIndex        =   179
         Text            =   "0"
         Top             =   7200
         Width           =   495
      End
      Begin VB.TextBox OutMap 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         TabIndex        =   178
         Text            =   "0"
         Top             =   7200
         Width           =   495
      End
      Begin VB.TextBox lvlMax 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   600
         TabIndex        =   175
         Text            =   "0"
         Top             =   6700
         Width           =   495
      End
      Begin VB.TextBox lvlMin 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         TabIndex        =   174
         Text            =   "0"
         Top             =   6700
         Width           =   495
      End
      Begin VB.CheckBox MapFlags 
         BackColor       =   &H80000000&
         Caption         =   "Solo clan"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   173
         Top             =   5400
         Width           =   1215
      End
      Begin VB.CheckBox MapFlags 
         BackColor       =   &H80000000&
         Caption         =   "Sin Invi / ocultarse"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   172
         Top             =   5640
         Width           =   1815
      End
      Begin VB.CheckBox MapFlags 
         BackColor       =   &H80000000&
         Caption         =   "NoCiud"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   1200
         TabIndex        =   171
         Top             =   5160
         Width           =   855
      End
      Begin VB.CheckBox MapFlags 
         BackColor       =   &H80000000&
         Caption         =   "NoPKs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   1200
         TabIndex        =   170
         Top             =   4920
         Width           =   825
      End
      Begin VB.CheckBox MapFlags 
         BackColor       =   &H80000000&
         Caption         =   "Newbie"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   169
         Top             =   4920
         Width           =   1095
      End
      Begin VB.CheckBox MapFlags 
         BackColor       =   &H80000000&
         Caption         =   "Sin Magia"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   168
         Top             =   5160
         Width           =   1095
      End
      Begin VB.CheckBox Seguro 
         BackColor       =   &H80000000&
         Caption         =   "Seguro"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   129
         Top             =   4680
         Width           =   975
      End
      Begin VB.CheckBox invicata 
         BackColor       =   &H80000000&
         Caption         =   "InviCata"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1200
         TabIndex        =   128
         Top             =   4680
         Width           =   890
      End
      Begin VB.TextBox txtnamemapa 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         TabIndex        =   127
         Top             =   7680
         Width           =   1935
      End
      Begin VB.ComboBox txtMapZona 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         ItemData        =   "frmMain.frx":D0B1
         Left            =   840
         List            =   "frmMain.frx":D0BE
         TabIndex        =   123
         Top             =   3960
         Width           =   1095
      End
      Begin VB.ComboBox txtMapTerreno 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         ItemData        =   "frmMain.frx":D0DA
         Left            =   840
         List            =   "frmMain.frx":D0E7
         TabIndex        =   122
         Top             =   4320
         Width           =   1095
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H80000000&
         Caption         =   "Luz base"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Index           =   0
         Left            =   120
         TabIndex        =   115
         Top             =   240
         Width           =   2655
         Begin VB.OptionButton optLight 
            BackColor       =   &H80000000&
            Caption         =   "Noche"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   1
            Left            =   1770
            TabIndex        =   211
            Top             =   500
            Width           =   855
         End
         Begin VB.OptionButton optLight 
            BackColor       =   &H80000000&
            Caption         =   "Dia"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   0
            Left            =   1770
            TabIndex        =   210
            Top             =   240
            Width           =   735
         End
         Begin VB.TextBox LuzMapa 
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   600
            TabIndex        =   118
            Top             =   580
            Width           =   1095
         End
         Begin VB.PictureBox Picture3 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            ScaleHeight     =   315
            ScaleWidth      =   315
            TabIndex        =   117
            Top             =   480
            Width           =   375
         End
         Begin VB.CheckBox Check3 
            BackColor       =   &H80000000&
            Caption         =   "Luz climatica"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            MaskColor       =   &H00404040&
            TabIndex        =   116
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H80000000&
         Caption         =   "Audio"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1815
         Left            =   120
         TabIndex        =   105
         Top             =   2040
         Width           =   1935
         Begin VB.CommandButton ProbarMidi 
            Caption         =   "Probar"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   600
            TabIndex        =   114
            Top             =   370
            Width           =   855
         End
         Begin VB.TextBox TxtMidi 
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            TabIndex        =   113
            Text            =   "0"
            Top             =   360
            Width           =   375
         End
         Begin VB.CommandButton ProbarMp3 
            Caption         =   "Probar"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   600
            TabIndex        =   111
            Top             =   960
            Width           =   855
         End
         Begin VB.TextBox TxtMp3 
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            TabIndex        =   110
            Text            =   "0"
            Top             =   940
            Width           =   375
         End
         Begin VB.CommandButton ProbarAmbiental 
            Caption         =   "Elegir"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   960
            TabIndex        =   108
            Top             =   1440
            Width           =   855
         End
         Begin VB.TextBox TxtWav 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            TabIndex        =   107
            Text            =   "0"
            Top             =   1440
            Width           =   735
         End
         Begin VB.Label Label7 
            BackStyle       =   0  'Transparent
            Caption         =   "Musica OGG:"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   112
            Top             =   190
            Width           =   1575
         End
         Begin VB.Label Label6 
            BackStyle       =   0  'Transparent
            Caption         =   "Musica MP3:"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   109
            Top             =   720
            Width           =   1575
         End
         Begin VB.Label Label5 
            BackStyle       =   0  'Transparent
            Caption         =   "Wav Ambiental:"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   120
            TabIndex        =   106
            Top             =   1250
            Width           =   1575
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H80000000&
         Caption         =   "Estado Climatico"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   120
         TabIndex        =   102
         Top             =   1320
         Width           =   1935
         Begin VB.CheckBox niebla 
            BackColor       =   &H80000000&
            Caption         =   "Niebla"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            MaskColor       =   &H00404040&
            TabIndex        =   120
            Top             =   480
            Width           =   855
         End
         Begin VB.CheckBox Check1 
            BackColor       =   &H80000000&
            Caption         =   "Lluvia"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            MaskColor       =   &H00404040&
            TabIndex        =   104
            Top             =   240
            Width           =   855
         End
         Begin VB.CheckBox Check2 
            BackColor       =   &H80000000&
            Caption         =   "Nieve"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1080
            MaskColor       =   &H00404040&
            TabIndex        =   103
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.Label Lbl_fuera_del_mapa 
         BackStyle       =   0  'Transparent
         Caption         =   "Afuera del mapa"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   177
         Top             =   7000
         Width           =   1215
      End
      Begin VB.Label Lbl_maplvl 
         BackStyle       =   0  'Transparent
         Caption         =   "Nivel mapa (min/max)     (0 ignorar)"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   176
         Top             =   6500
         Width           =   1815
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre del mapa"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   126
         Top             =   7500
         Width           =   1575
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000000&
         Caption         =   "Zona:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   125
         Top             =   3960
         Width           =   495
      End
      Begin VB.Label Label10 
         BackColor       =   &H80000000&
         Caption         =   "Terreno:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   124
         Top             =   4320
         Width           =   735
      End
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Complear"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   22200
      TabIndex        =   100
      Top             =   6480
      Width           =   1695
   End
   Begin VB.PictureBox MiniMap 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000B&
      Height          =   1500
      Left            =   26100
      ScaleHeight     =   100
      ScaleMode       =   0  'User
      ScaleWidth      =   101.01
      TabIndex        =   95
      Top             =   6840
      Width           =   1500
      Begin VB.Shape ApuntadorRadar 
         BackColor       =   &H00FFFFFF&
         BorderColor     =   &H00FFFFFF&
         BorderStyle     =   6  'Inside Solid
         DrawMode        =   6  'Mask Pen Not
         FillColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   600
         Top             =   480
         Width           =   375
      End
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   1035
      Index           =   6
      Left            =   11040
      TabIndex        =   39
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "Tri&gger's (F12)"
      CapAlign        =   2
      BackStyle       =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      LockHover       =   1
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      CustomClick     =   1
      ImgAlign        =   5
      Image           =   "frmMain.frx":D104
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   1035
      Index           =   5
      Left            =   10080
      TabIndex        =   38
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "&Objetos (F11)"
      CapAlign        =   2
      BackStyle       =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      LockHover       =   1
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      CustomClick     =   1
      ImgAlign        =   5
      Image           =   "frmMain.frx":D6CA
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   1035
      Index           =   3
      Left            =   9120
      TabIndex        =   37
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "&NPC's (F8)"
      CapAlign        =   2
      BackStyle       =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      LockHover       =   1
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      CustomClick     =   1
      ImgAlign        =   5
      Image           =   "frmMain.frx":DBCB
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   1035
      Index           =   2
      Left            =   8160
      TabIndex        =   36
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "&Bloqueos (F7)"
      CapAlign        =   2
      BackStyle       =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      LockHover       =   1
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      CustomClick     =   1
      ImgAlign        =   5
      Image           =   "frmMain.frx":DF7F
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   1035
      Index           =   1
      Left            =   7200
      TabIndex        =   35
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "&Translados (F6)"
      CapAlign        =   2
      BackStyle       =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      LockHover       =   1
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      ImgAlign        =   5
      Image           =   "frmMain.frx":E300
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   1035
      Index           =   0
      Left            =   6240
      TabIndex        =   34
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "&Superficie (F5)"
      CapAlign        =   2
      BackStyle       =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cFore           =   0
      cFHover         =   0
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      ImgAlign        =   5
      Image           =   "frmMain.frx":11960
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H cmdQuitarFunciones 
      Height          =   375
      Left            =   16500
      TabIndex        =   33
      ToolTipText     =   "Quitar Todas las Funciones Activadas"
      Top             =   1125
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   661
      Caption         =   "&Quitar Funciones (F4)"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      cBack           =   12632319
   End
   Begin VB.Timer TimAutoGuardarMapa 
      Enabled         =   0   'False
      Interval        =   40000
      Left            =   1440
      Top             =   2400
   End
   Begin MSComDlg.CommonDialog Dialog 
      Left            =   2565
      Top             =   2025
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   675
      Index           =   4
      Left            =   10080
      TabIndex        =   82
      Top             =   360
      Visible         =   0   'False
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1191
      Caption         =   "none"
      CapAlign        =   2
      BackStyle       =   3
      Shape           =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      LockHover       =   1
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      CustomClick     =   1
      ImgAlign        =   5
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   1035
      Index           =   7
      Left            =   12000
      TabIndex        =   83
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "Particulas"
      CapAlign        =   2
      BackStyle       =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      LockHover       =   1
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      CustomClick     =   1
      ImgAlign        =   5
      Image           =   "frmMain.frx":14EA6
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   1035
      Index           =   8
      Left            =   12960
      TabIndex        =   84
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "Luces"
      CapAlign        =   2
      BackStyle       =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      LockHover       =   1
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      CustomClick     =   1
      ImgAlign        =   5
      Image           =   "frmMain.frx":15265
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin MSComDlg.CommonDialog CommonDialog2 
      Left            =   480
      Top             =   1800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin WorldEditor.lvButtons_H cmdInformacionDelMapa 
      Height          =   375
      Left            =   18900
      TabIndex        =   121
      Top             =   1125
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   661
      Caption         =   "&Informacion del Mapa"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H SelectPanel 
      Height          =   1035
      Index           =   9
      Left            =   13920
      TabIndex        =   196
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "Casas"
      CapAlign        =   2
      BackStyle       =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      LockHover       =   1
      cGradient       =   8421631
      Mode            =   1
      Value           =   0   'False
      CustomClick     =   1
      ImgAlign        =   5
      Image           =   "frmMain.frx":1554C
      ImgSize         =   24
      cBack           =   -2147483633
   End
   Begin WorldEditor.lvButtons_H LvBOpcion 
      Height          =   1035
      Index           =   19
      Left            =   14880
      TabIndex        =   212
      Top             =   30
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   1826
      Caption         =   "Modo Noche"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      cBack           =   -2147483633
   End
   Begin VB.Label lblHUD 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "memoria"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   25680
      TabIndex        =   190
      Top             =   13560
      Width           =   2145
   End
   Begin VB.Label Label16 
      Alignment       =   2  'Center
      BackColor       =   &H80000000&
      Caption         =   "Mapa"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   25350
      TabIndex        =   132
      Top             =   8550
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   22320
      TabIndex        =   99
      Top             =   6120
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   22320
      TabIndex        =   98
      Top             =   5880
      Width           =   1335
   End
   Begin VB.Label Label2 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   22320
      TabIndex        =   97
      Top             =   5640
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   22320
      TabIndex        =   96
      Top             =   5400
      Width           =   1335
   End
   Begin VB.Label POSX 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   26280
      TabIndex        =   93
      Top             =   8550
      Width           =   2175
   End
   Begin VB.Shape MainViewShp 
      BackColor       =   &H000000FF&
      BorderColor     =   &H00C0C0C0&
      FillColor       =   &H00C0E0FF&
      Height          =   10965
      Left            =   4680
      Top             =   1440
      Width           =   11325
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   12
      Left            =   15420
      TabIndex        =   41
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   11
      Left            =   14655
      TabIndex        =   40
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   7005
      TabIndex        =   32
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   7770
      TabIndex        =   31
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   8535
      TabIndex        =   30
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFC0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   4
      Left            =   9300
      TabIndex        =   29
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   5
      Left            =   10080
      TabIndex        =   28
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   6
      Left            =   10830
      TabIndex        =   27
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   7
      Left            =   11595
      TabIndex        =   26
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   8
      Left            =   12360
      TabIndex        =   25
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   9
      Left            =   13125
      TabIndex        =   24
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   6240
      TabIndex        =   23
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label MapPest 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Mapa1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   10
      Left            =   13890
      TabIndex        =   22
      Top             =   1080
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Menu FileMnu 
      Caption         =   "&Archivo"
      Begin VB.Menu mnuNuevoMapa 
         Caption         =   "&Nuevo Mapa"
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuAbrirMapa 
         Caption         =   "&Abrir Mapa"
         Shortcut        =   ^A
      End
      Begin VB.Menu mnuAbrirMapaLong 
         Caption         =   "&Abrir Mapa Long"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuReAbrirMapa 
         Caption         =   "&Re-Abrir Mapa"
      End
      Begin VB.Menu mnuArchivoLine3 
         Caption         =   "-"
      End
      Begin VB.Menu render_mapa 
         Caption         =   "Haracin Tools"
      End
      Begin VB.Menu mnuGuardarMapa 
         Caption         =   "&Guardar Mapa"
         Shortcut        =   ^G
      End
      Begin VB.Menu mnuGuardarMapaComo 
         Caption         =   "Guardar Mapa &como..."
      End
      Begin VB.Menu mnuSalir 
         Caption         =   "&Salir"
      End
   End
   Begin VB.Menu mnuEdicion 
      Caption         =   "&Edicion"
      Begin VB.Menu mnuCortar 
         Caption         =   "C&ortar Seleccin"
         Shortcut        =   ^X
      End
      Begin VB.Menu mnuCopiar 
         Caption         =   "&Copiar Seleccin"
         Shortcut        =   ^C
      End
      Begin VB.Menu mnuPegar 
         Caption         =   "&Pegar Seleccin"
         Shortcut        =   ^V
      End
      Begin VB.Menu mnuPegarCasa 
         Caption         =   "&Pegar House"
         Shortcut        =   ^H
      End
      Begin VB.Menu mnuBloquearS 
         Caption         =   "&Bloquear Seleccin"
         Shortcut        =   ^B
      End
      Begin VB.Menu mnuRealizarOperacion 
         Caption         =   "&Realizar Operacin en Seleccin"
         Shortcut        =   ^D
      End
      Begin VB.Menu mnuDeshacerPegado 
         Caption         =   "Deshacer P&egado de Seleccin"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuLineEdicion0 
         Caption         =   "-"
      End
      Begin VB.Menu mnuDeshacer 
         Caption         =   "&Deshacer"
         Shortcut        =   ^Z
      End
      Begin VB.Menu mnuUtilizarDeshacer 
         Caption         =   "&Utilizar Deshacer"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuInfoMap 
         Caption         =   "&Informacin del Mapa"
      End
      Begin VB.Menu mnuLineEdicion1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuInsertar 
         Caption         =   "&Insertar"
         Begin VB.Menu Npcalazarpormapa 
            Caption         =   "&Npc al azar por mapa"
         End
         Begin VB.Menu mnuInsertarTransladosAdyasentes 
            Caption         =   "&Translados a Mapas Adyasentes"
         End
         Begin VB.Menu mnuInsertarSuperficieAlAzar 
            Caption         =   "Superficie al &Azar"
         End
         Begin VB.Menu mnuInsertarSuperficieEnBordes 
            Caption         =   "Superficie en los &Bordes del Mapa"
         End
         Begin VB.Menu mnuInsertarSuperficieEnTodo 
            Caption         =   "Superficie en Todo el Mapa"
         End
         Begin VB.Menu mnuBloquearBordes 
            Caption         =   "Bloqueo en &Bordes del Mapa"
         End
         Begin VB.Menu mnuBloquearMapa 
            Caption         =   "Bloqueo en &Todo el Mapa"
         End
      End
      Begin VB.Menu mnuQuitar 
         Caption         =   "&Quitar"
         Begin VB.Menu Todas_las_Particulas 
            Caption         =   "Todas las Particulas"
         End
         Begin VB.Menu Todas_las_luces 
            Caption         =   "Todas las luces"
         End
         Begin VB.Menu mnuQuitarTranslados 
            Caption         =   "Todos los &Translados"
         End
         Begin VB.Menu mnuQuitarBloqueos 
            Caption         =   "Todos los &Bloqueos"
         End
         Begin VB.Menu mnuQuitarNPCs 
            Caption         =   "Todos los &NPC's"
         End
         Begin VB.Menu mnuQuitarNPCsHostiles 
            Caption         =   "Todos los NPC's &Hostiles"
         End
         Begin VB.Menu mnuQuitarObjetos 
            Caption         =   "Todos los &Objetos"
         End
         Begin VB.Menu mnuQuitarTriggers 
            Caption         =   "Todos los Tri&gger's"
         End
         Begin VB.Menu mnuQuitarSuperficieBordes 
            Caption         =   "Superficie de los B&ordes"
         End
         Begin VB.Menu mnuQuitarSuperficieDeCapa 
            Caption         =   "Superficie de la &Capa Seleccionada"
         End
         Begin VB.Menu mnuLineEdicion2 
            Caption         =   "-"
         End
         Begin VB.Menu mnuQuitarTODO 
            Caption         =   "TODO"
         End
      End
      Begin VB.Menu mnuLineEdicion3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFunciones 
         Caption         =   "&Funciones"
         Begin VB.Menu mnuQuitarFunciones 
            Caption         =   "&Quitar Funciones"
            Shortcut        =   {F4}
         End
         Begin VB.Menu mnuAutoQuitarFunciones 
            Caption         =   "Auto-&Quitar Funciones"
            Checked         =   -1  'True
         End
      End
      Begin VB.Menu mnuConfigAvanzada 
         Caption         =   "Configuracin A&vanzada de Superficie"
      End
      Begin VB.Menu mnuLineEdicion4 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAutoCompletarSuperficies 
         Caption         =   "Auto-Completar &Superficies"
      End
      Begin VB.Menu mnuAutoCapturarSuperficie 
         Caption         =   "Auto-C&apturar informacin de la Superficie"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuAutoCapturarTranslados 
         Caption         =   "Auto-&Capturar informacin de los Translados"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuAutoGuardarMapas 
         Caption         =   "Configuracin de Auto-&Guardar Mapas"
      End
   End
   Begin VB.Menu mnuVer 
      Caption         =   "&Ver"
      Begin VB.Menu mnuCapas 
         Caption         =   "...&Capas"
         Begin VB.Menu mnuVerCapa 
            Caption         =   "Capa &1 (Piso)"
            Checked         =   -1  'True
            Index           =   1
         End
         Begin VB.Menu mnuVerCapa 
            Caption         =   "Capa &2 (costas, etc)"
            Checked         =   -1  'True
            Index           =   2
         End
         Begin VB.Menu mnuVerCapa 
            Caption         =   "Capa &3 (costas/puentes)"
            Checked         =   -1  'True
            Index           =   3
         End
         Begin VB.Menu mnuVerCapa 
            Caption         =   "Capa &4 (arboles, etc)"
            Checked         =   -1  'True
            Index           =   4
         End
         Begin VB.Menu mnuVerCapa 
            Caption         =   "Capa &5 (techos, etc)"
            Index           =   5
         End
      End
      Begin VB.Menu mnuVerTranslados 
         Caption         =   "...&Translados"
      End
      Begin VB.Menu mnuVerBloqueos 
         Caption         =   "...&Bloqueos"
      End
      Begin VB.Menu mnuVerNPCs 
         Caption         =   "...&NPC's"
      End
      Begin VB.Menu mnuVerObjetos 
         Caption         =   "...&Objetos"
      End
      Begin VB.Menu mnuVerTriggers 
         Caption         =   "...Tri&gger's"
      End
      Begin VB.Menu mnuVerMarco 
         Caption         =   "...Marco"
      End
      Begin VB.Menu mnuVerGrilla 
         Caption         =   "...Gri&lla"
      End
      Begin VB.Menu mnuVerLuces 
         Caption         =   "...Luces"
      End
      Begin VB.Menu mnuVerParticulas 
         Caption         =   "...Particulas"
      End
      Begin VB.Menu mnuVerAutomatico 
         Caption         =   "Control &Automaticamente"
         Checked         =   -1  'True
      End
   End
   Begin VB.Menu mnuPaneles 
      Caption         =   "&Paneles"
      Begin VB.Menu mnuSuperficie 
         Caption         =   "&Superficie"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuTranslados 
         Caption         =   "&Translados"
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuBloquear 
         Caption         =   "&Bloquear"
         Shortcut        =   {F7}
      End
      Begin VB.Menu mnuNPCs 
         Caption         =   "&NPC's"
         Shortcut        =   {F8}
      End
      Begin VB.Menu mnuNPCsHostiles 
         Caption         =   "NPC's &Hostiles"
         Shortcut        =   {F9}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuObjetos 
         Caption         =   "&Objetos"
         Shortcut        =   {F11}
      End
      Begin VB.Menu mnuTriggers 
         Caption         =   "Tri&gger's"
         Shortcut        =   {F12}
      End
      Begin VB.Menu mnuQSuperficie 
         Caption         =   "Ocultar Superficie"
         Shortcut        =   +{F5}
      End
      Begin VB.Menu mnuQTranslados 
         Caption         =   "Ocultar Translados"
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuQBloquear 
         Caption         =   "Ocultar Bloquear"
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuQNPCs 
         Caption         =   "Ocultar NPC's"
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuQNPCsHostiles 
         Caption         =   "Ocultar NPC's Hostiles"
         Shortcut        =   +{F9}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuQObjetos 
         Caption         =   "Ocultar Objetos"
         Shortcut        =   +{F11}
      End
      Begin VB.Menu mnuQTriggers 
         Caption         =   "Ocultar Trigger's"
         Shortcut        =   +{F12}
      End
   End
   Begin VB.Menu mnuOpciones 
      Caption         =   "&Opciones"
      Begin VB.Menu mnuInformes 
         Caption         =   "&Informes"
      End
      Begin VB.Menu mnuModoCaminata 
         Caption         =   "Modalidad &Caminata"
      End
      Begin VB.Menu mnuOptimizar 
         Caption         =   "Optimi&zar Mapa"
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuEditarIndices 
         Caption         =   "Editar Indices.ini"
      End
      Begin VB.Menu mnuActualizarIndices 
         Caption         =   "Actualizar ndices..."
      End
      Begin VB.Menu mnuExportarIndiceSQLite 
         Caption         =   "Exportar indice SQLite de mapas"
      End
   End
   Begin VB.Menu mnuObjSc 
      Caption         =   "mnuObjSc"
      Visible         =   0   'False
      Begin VB.Menu mnuConfigObjTrans 
         Caption         =   "&Utilizar como Objeto de Translados"
      End
   End
   Begin VB.Menu ladder 
      Caption         =   "AO 20"
      Begin VB.Menu minimapSave 
         Caption         =   "Guardar MiniMap"
      End
      Begin VB.Menu SaveAllMiniMap 
         Caption         =   "Save All MiniMap"
      End
      Begin VB.Menu Stopminimap 
         Caption         =   "Stop Save All MiniMap"
      End
      Begin VB.Menu openminimap 
         Caption         =   "Abrir Mapa del mundo"
      End
      Begin VB.Menu borrarnegros 
         Caption         =   "Borrar bordes negros"
      End
      Begin VB.Menu abrirmapn 
         Caption         =   "Abrir mapa Nro"
      End
      Begin VB.Menu vergraficoslistado 
         Caption         =   "Ver Grficos"
      End
      Begin VB.Menu Ambientacones 
         Caption         =   "Ambientaciones"
      End
      Begin VB.Menu copyborder 
         Caption         =   "Copiar Bordes Manual"
      End
      Begin VB.Menu copyauto 
         Caption         =   "Copiar Bordes Aut."
      End
      Begin VB.Menu desptranslados 
         Caption         =   "Desplazar Translados"
      End
      Begin VB.Menu mnuCopiarCapasF1 
         Caption         =   "Copiar capas 1-4"
         Shortcut        =   {F1}
      End
      Begin VB.Menu mnuCopiarCapasF2 
         Caption         =   "Copiar capas 2-4"
         Shortcut        =   {F2}
      End
      Begin VB.Menu mnuCopiarCapasF3 
         Caption         =   "Copiar capas 3-4"
         Shortcut        =   {F3}
      End
   End
   Begin VB.Menu MiniMap_ 
      Caption         =   "MiniMap"
      Begin VB.Menu MiniMap_Npcs 
         Caption         =   "Npcs"
      End
      Begin VB.Menu MiniMap_objetos 
         Caption         =   "Objetos"
      End
      Begin VB.Menu MiniMap_Bloqueos 
         Caption         =   "Bloqueos"
      End
      Begin VB.Menu MiniMap_particulas 
         Caption         =   "Particulas"
      End
      Begin VB.Menu MiniMap_ndemapa 
         Caption         =   "Nro de mapa"
      End
      Begin VB.Menu Dibujarmini 
         Caption         =   "Dibujar"
      End
   End
   Begin VB.Menu mapppear 
      Caption         =   "Heramientas VisoWE"
      Begin VB.Menu Autoreparar 
         Caption         =   "Herramientas para Autoreparar"
      End
      Begin VB.Menu ins_ladder 
         Caption         =   "Insertar"
         Begin VB.Menu objalazar 
            Caption         =   "Objeto al Azar"
         End
         Begin VB.Menu arbolazar 
            Caption         =   "Arboles al azar"
         End
      End
      Begin VB.Menu blqq 
         Caption         =   "Bloquear"
         Begin VB.Menu blqspaciosvacios 
            Caption         =   "Espacios vacios"
         End
      End
      Begin VB.Menu BloquesOpen 
         Caption         =   "Bloques"
      End
   End
End
Attribute VB_Name = "FrmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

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
'Funcion para Visor WE
Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lparam As Long) As Long

Private Const WM_CLOSE = &H10

Private Declare Function ShellExecute _
                Lib "shell32.dll" _
                Alias "ShellExecuteA" (ByVal hWnd As Long, _
                                       ByVal lpOperation As String, _
                                       ByVal lpFile As String, _
                                       ByVal lpParameters As String, _
                                       ByVal lpDirectory As String, _
                                       ByVal nShowCmd As Long) As Long

Option Explicit

Private Const OGG_MUSIC_FOLDER As String = "\..\Recursos\OGG\"
Private Const OGG_MUSIC_PREFIX As String = "ost_"
Private Const OGG_MUSIC_EXT    As String = ".ogg"

Private Const SW_SHOWNORMAL           As Long = 1
Private Const SHELL_EXECUTE_MIN_OK    As Long = 32

Public tX         As Byte

Public tY         As Byte

Public LastX      As Byte

Public LastY      As Byte

Public MouseX     As Long

Public MouseY     As Long

Public MouseBoton As Long

Public MouseShift As Long

Private clicX     As Long

Private clicY     As Long

Private shlShell  As Shell32.Shell

Private shlFolder As Shell32.folder

Private Const OBJ_FUNC_INDEX As Integer = 2

Private Const OBJ_LIST_INDEX As Integer = 3

Private Const NPC_FUNC_INDEX As Integer = 0

Private suppressObjectFilterChange As Boolean

Private Const MAP_FLAG_ENABLED_SUFFIX As String = " activado."
Private Const MAP_FLAG_DISABLED_SUFFIX As String = " desactivado."
Private Const MAP_FLAG_MESSAGE_COLOR As Integer = 255
Private Const MAP_LEVEL_MIN_VALUE As Integer = 0
Private Const MAP_LEVEL_MAX_VALUE As Integer = 255
Private Const MAP_LEVEL_MESSAGE_COLOR As Integer = 255
Private Const MAP_LEVEL_MIN_MESSAGE As String = "Nivel minimo de mapa cambiado a: "
Private Const MAP_LEVEL_MAX_MESSAGE As String = "Nivel maximo de mapa cambiado a: "

Private Sub bloqqq_Click()

        On Error GoTo bloqqq_Click_Err

        Dim X As Byte

        Dim Y As Byte

        Dim i As Long

100     For X = 1 To 100
102         For Y = 1 To 100

104             If MapData(X, Y).Graphic(1).grhindex = 1 Then
106                 MapData(X, Y).blocked = 1

                End If

                ' If MapData(X, y).OBJInfo.objindex = 472 Then
                ' MapData(X, y).OBJInfo.objindex = 0
                ' MapData(X, y).Graphic(3).grhindex = 735
                '  MapData(x, y).Graphic(3).grhindex = 738
                ' End If
108         Next Y
110     Next X

        Exit Sub
bloqqq_Click_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.bloqqq_Click", Erl)

114     Resume Next

End Sub

Private Sub abrirmapn_Click()

        Dim Mapa As Integer

100     Mapa = Val(InputBox("Ingrese el numero de mapa qe desea abrir."))

102     If Mapa <> 0 Then
104         If Not ConfirmSaveCurrentMap(PATH_Save & FrmMain.MapPest(4).Caption) Then Exit Sub

110         Dialog.filename = PATH_Save & NameMap_Save & Mapa & ".csm"

112         If FileExist(Dialog.filename, vbArchive) = False Then Exit Sub
114         Call modMapIO.NuevoMapa
116         DoEvents
118         modMapIO.AbrirMapa Dialog.filename
120         EngineRun = True
122         Call cmdNombreAuto_Click
            Exit Sub

        End If

        Exit Sub

End Sub

Private Sub agua_Click()

        On Error GoTo agua_Click_Err

100     cGrh.Text = DameGrhIndex(137)
102     Call modPaneles.VistaPreviaDeSup
        Exit Sub
agua_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.agua_Click", Erl)

106     Resume Next

End Sub

Private Sub Ambientacones_Click()

        On Error GoTo Ambientacones_Click_Err

100     AmbientacionesForm.Show , FrmMain
        Exit Sub
Ambientacones_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Ambientacones_Click", Erl)

104     Resume Next

End Sub

Private Sub arbolazar_Click()

        On Error GoTo arbolazar_Click_Err

100     FrmArboles.Show
        Exit Sub
arbolazar_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.arbolazar_Click", Erl)

104     Resume Next

End Sub

Private Sub arena_Click()

        On Error GoTo arena_Click_Err

100     cGrh.Text = DameGrhIndex(245)
102     Call modPaneles.VistaPreviaDeSup
        Exit Sub
arena_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.arena_Click", Erl)

106     Resume Next

End Sub

Private Sub Autoreparar_Click()
100     AutoReparacion.TxtNroGRH.Text = FrmMain.cGrh.Text
102     AutoReparacion.TxtAgregar.Text = FrmMain.cGrh.Text
104     AutoReparacion.txtGrh3bloq.Text = FrmMain.cGrh.Text
106     AutoReparacion.Show

End Sub

Private Sub BloqAll_Click()

        On Error GoTo BloqAll_Click_Err

        Dim i As Integer

100     If maskBloqueo = &HF Then

102         For i = 0 To 3
104             chkBloqueo(i).value = vbUnchecked
            Next
106         maskBloqueo = 0
        Else

108         For i = 0 To 3
110             chkBloqueo(i).value = vbChecked
            Next
112         maskBloqueo = &HF

        End If

        Exit Sub
BloqAll_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.BloqAll_Click", Erl)

116     Resume Next

End Sub

Private Sub BloquesOpen_Click()

        On Error GoTo BloquesOpen_Click_Err

100     Call CargarBloq
        Exit Sub
BloquesOpen_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.BloquesOpen_Click", Erl)

104     Resume Next

End Sub

Private Sub blqspaciosvacios_Click()

        On Error GoTo blqspaciosvacios_Click_Err

        Dim X As Byte

        Dim Y As Byte

        Dim i As Long

100     For Y = YMinMapSize To YMaxMapSize
102         For X = XMinMapSize To XMaxMapSize

104             If MapData(X, Y).Graphic(1).grhindex = 0 Or MapData(X, Y).Graphic(1).grhindex = 1 Then
106                 MapData(X, Y).blocked = 1

                End If

108         Next X
110     Next Y

112     Call DibujarMiniMapa
        Exit Sub
blqspaciosvacios_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.blqspaciosvacios_Click", Erl)

116     Resume Next

End Sub

Private Sub borrarnegros_Click()

        On Error GoTo borrarnegros_Click_Err

        Dim X As Byte

        Dim Y As Byte

        Dim i As Long

100     For Y = YMinMapSize To YMaxMapSize
102         For X = XMinMapSize To XMaxMapSize

                '***************************************************************************************************
                'ReyarB Estos Grhs hay que pasarlos a BorrarNegros.ini. serian los Grh que estas demas en los mapas
                '***************************************************************************************************
104             If MapData(X, Y).Graphic(2).grhindex = 7284 Or MapData(X, Y).Graphic(2).grhindex = 7303 Or MapData(X, Y).Graphic(2).grhindex = 7304 Or MapData(X, Y).Graphic(2).grhindex = 7308 Or MapData(X, Y).Graphic(2).grhindex = 7310 Or MapData(X, Y).Graphic(2).grhindex = 7315 Or MapData(X, Y).Graphic(2).grhindex = 7316 Or _
                        MapData(X, Y).Graphic(2).grhindex = 7306 Or MapData(X, Y).Graphic(2).grhindex = 7328 Or MapData(X, Y).Graphic(2).grhindex = 7327 Or MapData(X, Y).Graphic(2).grhindex = 7357 Or MapData(X, Y).Graphic(2).grhindex = 29382 Or MapData(X, Y).Graphic(2).grhindex = 29384 Or MapData(X, Y).Graphic(2).grhindex = 29383 Or _
                        MapData(X, Y).Graphic(2).grhindex = 7290 Or MapData(X, Y).Graphic(2).grhindex = 7291 Or MapData(X, Y).Graphic(2).grhindex = 7358 Or MapData(X, Y).Graphic(2).grhindex = 7376 Or MapData(X, Y).Graphic(2).grhindex = 7313 Or MapData(X, Y).Graphic(2).grhindex = 7314 Or MapData(X, Y).Graphic(2).grhindex = 29379 Or _
                        MapData(X, Y).Graphic(2).grhindex = 29649 Or MapData(X, Y).Graphic(2).grhindex = 29393 Or MapData(X, Y).Graphic(2).grhindex = 29401 Or MapData(X, Y).Graphic(2).grhindex = 29403 Or MapData(X, Y).Graphic(2).grhindex = 29366 Or MapData(X, Y).Graphic(2).grhindex = 29388 Or MapData(X, Y).Graphic(2).grhindex = 29390 Or _
                        MapData(X, Y).Graphic(2).grhindex = 29392 Or MapData(X, Y).Graphic(2).grhindex = 29395 Or MapData(X, Y).Graphic(2).grhindex = 29396 Or MapData(X, Y).Graphic(2).grhindex = 29399 Or MapData(X, Y).Graphic(2).grhindex = 29398 Or MapData(X, Y).Graphic(2).grhindex = 29397 Or MapData(X, Y).Graphic(2).grhindex = 29407 Or _
                        MapData(X, Y).Graphic(2).grhindex = 29408 Or MapData(X, Y).Graphic(2).grhindex = 29409 Or MapData(X, Y).Graphic(2).grhindex = 29410 Or MapData(X, Y).Graphic(2).grhindex = 29373 Or MapData(X, Y).Graphic(2).grhindex = 29372 Or MapData(X, Y).Graphic(2).grhindex = 7321 Or MapData(X, Y).Graphic(2).grhindex = 7297 Or _
                        MapData(X, Y).Graphic(2).grhindex = 7300 Or MapData(X, Y).Graphic(2).grhindex = 7301 Or MapData(X, Y).Graphic(2).grhindex = 7302 Or MapData(X, Y).Graphic(2).grhindex = 29619 Or MapData(X, Y).Graphic(2).grhindex = 7311 Or MapData(X, Y).Graphic(2).grhindex = 29612 Or MapData(X, Y).Graphic(2).grhindex = 29630 Or _
                        MapData(X, Y).Graphic(2).grhindex = 29618 Or MapData(X, Y).Graphic(2).grhindex = 29634 Or MapData(X, Y).Graphic(2).grhindex = 29625 Or MapData(X, Y).Graphic(2).grhindex = 29628 Or MapData(X, Y).Graphic(2).grhindex = 29629 Or MapData(X, Y).Graphic(2).grhindex = 29631 Or MapData(X, Y).Graphic(2).grhindex = 29632 Or _
                        MapData(X, Y).Graphic(2).grhindex = 29637 Or MapData(X, Y).Graphic(2).grhindex = 29638 Or MapData(X, Y).Graphic(2).grhindex = 29640 Or MapData(X, Y).Graphic(2).grhindex = 29642 Or MapData(X, Y).Graphic(2).grhindex = 29643 Or MapData(X, Y).Graphic(2).grhindex = 29645 Or MapData(X, Y).Graphic(2).grhindex = 29646 Or _
                        MapData(X, Y).Graphic(2).grhindex = 29655 Or MapData(X, Y).Graphic(2).grhindex = 29656 Or MapData(X, Y).Graphic(2).grhindex = 29647 Or MapData(X, Y).Graphic(2).grhindex = 29648 Or MapData(X, Y).Graphic(2).grhindex = 29651 Or MapData(X, Y).Graphic(2).grhindex = 29653 Or MapData(X, Y).Graphic(2).grhindex = 7325 Or _
                        MapData(X, Y).Graphic(2).grhindex = 7326 Or MapData(X, Y).Graphic(2).grhindex = 7354 Or MapData(X, Y).Graphic(2).grhindex = 7373 Or MapData(X, Y).Graphic(2).grhindex = 7371 Or MapData(X, Y).Graphic(2).grhindex = 7365 Or MapData(X, Y).Graphic(2).grhindex = 29597 Or MapData(X, Y).Graphic(2).grhindex = 29595 Or _
                        MapData(X, Y).Graphic(2).grhindex = 29596 Or MapData(X, Y).Graphic(2).grhindex = 29571 Or MapData(X, Y).Graphic(2).grhindex = 29608 Or MapData(X, Y).Graphic(2).grhindex = 29607 Or MapData(X, Y).Graphic(2).grhindex = 29588 Or MapData(X, Y).Graphic(2).grhindex = 29590 Or MapData(X, Y).Graphic(2).grhindex = 29583 Or _
                        MapData(X, Y).Graphic(2).grhindex = 29584 Or MapData(X, Y).Graphic(2).grhindex = 29586 Or MapData(X, Y).Graphic(2).grhindex = 7369 Or MapData(X, Y).Graphic(2).grhindex = 7367 Or MapData(X, Y).Graphic(2).grhindex = 7352 Or MapData(X, Y).Graphic(2).grhindex = 7375 Or MapData(X, Y).Graphic(2).grhindex = 7351 Or MapData(X, Y).Graphic(2).grhindex = 7368 Or MapData(X, Y).Graphic(2).grhindex = 7332 Or MapData(X, Y).Graphic(2).grhindex = 7339 Or MapData(X, Y).Graphic(2).grhindex = 7366 Or MapData(X, Y).Graphic(2).grhindex = 7360 Or MapData(X, Y).Graphic(2).grhindex = 7338 Or MapData(X, Y).Graphic(2).grhindex = 7363 Or MapData(X, Y).Graphic(2).grhindex = 29582 Or MapData(X, Y).Graphic(2).grhindex = 29581 Or MapData(X, Y).Graphic(2).grhindex = 29580 Or MapData(X, Y).Graphic(2).grhindex = 29593 Or MapData(X, Y).Graphic(2).grhindex = 29594 Or MapData(X, Y).Graphic(2).grhindex = 29570 Or MapData(X, Y).Graphic(2).grhindex = 29599 Or MapData(X, Y).Graphic(2).grhindex = 29601 Or _
                        MapData(X, Y).Graphic(2).grhindex = 29591 Or MapData(X, Y).Graphic(2).grhindex = 7349 Or MapData(X, Y).Graphic(2).grhindex = 7348 Or MapData(X, Y).Graphic(2).grhindex = 7345 Or MapData(X, Y).Graphic(2).grhindex = 29606 Or MapData(X, Y).Graphic(2).grhindex = 29605 Or MapData(X, Y).Graphic(2).grhindex = 29577 Or MapData(X, Y).Graphic(2).grhindex = 7350 Or MapData(X, Y).Graphic(2).grhindex = 7362 Or MapData(X, Y).Graphic(2).grhindex = 7338 Or MapData(X, Y).Graphic(2).grhindex = 7317 Or MapData(X, Y).Graphic(2).grhindex = 7319 Or MapData(X, Y).Graphic(2).grhindex = 8272 Or MapData(X, Y).Graphic(2).grhindex = 8263 Then
                    Rem 7357 Or 7358 Or 7375 Or 7376 Or 22590 Or 22588 Or 22594 Or 22595 Or 22582 Or 22583 Then
106                 MapData(X, Y).Graphic(2).grhindex = 0

                End If

108             If MapData(X, Y).Graphic(1).grhindex = 0 Then
110                 MapData(X, Y).Graphic(1).grhindex = 1

                End If

112         Next X
114     Next Y

116     Call DibujarMiniMapa
118     Call mnuGuardarMapa_Click
        Exit Sub
borrarnegros_Click_Err:
120     Call RegistrarError(Err.Number, Err.Description, "FrmMain.borrarnegros_Click", Erl)

122     Resume Next

End Sub

Private Sub cCantFunc_Change(index As Integer)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo cCantFunc_Change_Err

100     If Val(cCantFunc(index)) < 1 Then
102         cCantFunc(index).Text = 1

        End If

104     If Val(cCantFunc(index)) > 10000 Then
106         cCantFunc(index).Text = 10000

        End If

        Exit Sub
cCantFunc_Change_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cCantFunc_Change", Erl)

110     Resume Next

End Sub

Private Sub cCapas_Change()

        On Error GoTo cCapas_Change_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 31/05/06
        '*************************************************
100     If Val(cCapas.Text) < 1 Then
102         cCapas.Text = 1

        End If

104     If Val(cCapas.Text) > MAP_LAYER_COUNT Then
106         cCapas.Text = MAP_LAYER_COUNT
        End If

108     cCapas.Tag = vbNullString
        Exit Sub
cCapas_Change_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cCapas_Change", Erl)

112     Resume Next

End Sub

Private Sub cCapas_KeyPress(KeyAscii As Integer)
        On Error GoTo cCapas_KeyPress_Err

100     If IsNumeric(Chr(KeyAscii)) = False Then KeyAscii = 0
        Exit Sub
cCapas_KeyPress_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cCapas_KeyPress", Erl)

104     Resume Next

End Sub

Private Sub cFiltro_Change(index As Integer)
99      If suppressObjectFilterChange Then Exit Sub
100     Call Filtrar(index)

End Sub

Private Sub cFiltro_GotFocus(index As Integer)
        On Error GoTo cFiltro_GotFocus_Err

100     HotKeysAllow = False
        Exit Sub
cFiltro_GotFocus_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cFiltro_GotFocus", Erl)

104     Resume Next

End Sub

Private Sub cFiltro_KeyPress(index As Integer, KeyAscii As Integer)
        On Error GoTo cFiltro_KeyPress_Err
100     If KeyAscii = 13 Then
102         Call Filtrar(index)

        End If

        Exit Sub
cFiltro_KeyPress_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cFiltro_KeyPress", Erl)

106     Resume Next

End Sub

Private Sub cFiltro_LostFocus(index As Integer)

        On Error GoTo cFiltro_LostFocus_Err

100     HotKeysAllow = True
        Exit Sub
cFiltro_LostFocus_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cFiltro_LostFocus", Erl)

104     Resume Next

End Sub

Private Sub cGrh_KeyPress(KeyAscii As Integer)
        On Error GoTo Fallo

100     If KeyAscii = 13 Then
102         Call fPreviewGrh(cGrh.Text)

104         If FrmMain.cGrh.ListCount > 5 Then
106             FrmMain.cGrh.RemoveItem 0

            End If

108         FrmMain.cGrh.AddItem FrmMain.cGrh.Text

        End If

        Exit Sub
Fallo:
110     cGrh.Text = 1

End Sub

Private Sub cGrh_KeyUp(KeyCode As Integer, Shift As Integer)
        On Error GoTo cGrh_KeyUp_Err

100     Call modPaneles.PreviewTypedGrh

        Exit Sub
cGrh_KeyUp_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cGrh_KeyUp", Erl)
End Sub

Private Sub cGrh_Click()
        On Error GoTo cGrh_Click_Err

100     Call modPaneles.PreviewTypedGrh

        Exit Sub
cGrh_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cGrh_Click", Erl)
End Sub

Private Sub Check1_Click()

        On Error GoTo Check1_Click_Err

100     If LoadingMap Then Exit Sub
102     If MapDat.lluvia = 0 Then
104         MapDat.lluvia = 1
106         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Lluvia en mapa activada.", 255, 255, 255, False, True, False)
        Else
108         MapDat.lluvia = 0
110         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Lluvia en mapa desactivada.", 255, 255, 255, False, True, False)

        End If

112     MapInfo.Changed = 1
        Exit Sub
Check1_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Check1_Click", Erl)

116     Resume Next

End Sub

Private Sub Check10_Click()

        On Error GoTo Check10_Click_Err

100     MiniMap_objetos = Not MiniMap_objetos
        Exit Sub
Check10_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Check10_Click", Erl)

104     Resume Next

End Sub

Private Sub Check11_Click()

        On Error GoTo Check11_Click_Err

100     MiniMap_Npcs = Not MiniMap_Npcs
        Exit Sub
Check11_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Check11_Click", Erl)

104     Resume Next

End Sub

Private Sub Check2_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

        On Error GoTo Check2_MouseUp_Err

100     If Nieba = 0 Then
102         Nieba = 1
104         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Nieve en mapa activada.", 255, 255, 255, False, True, False)
        Else
106         Nieba = 0
108         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Nieve en mapa desactivada.", 255, 255, 255, False, True, False)

        End If

110     MapInfo.Changed = 1
        Exit Sub
Check2_MouseUp_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Check2_MouseUp", Erl)

114     Resume Next

End Sub

Private Sub Check3_Click()

        On Error GoTo Check3_MouseUp_Err

100     If LoadingMap Or isSyncingLightOptions Then Exit Sub
102     If ColorAmb <> 0 Then
104         Picture3.Enabled = False
106         Picture3.BackColor = vbBlack
108         Call AddtoRichTextBox(FrmMain.RichTextBox1, "La luz del mapa sera segun la climatologia.", 255, 255, 255, False, True, False)
110         ColorAmb = 0 'Luz Base por defecto5
112         Call ApplyViewBaseLight
114         LuzMapa.Text = 0
116         LightA.LightRenderAll
        Else
118         Picture3.Enabled = True
120         Picture3.BackColor = &HFFFFFF
122         ColorAmb = MAP_DAY_BASE_LIGHT
124         Call ApplyViewBaseLight
126         LuzMapa.Text = Hex(&HFFFFFF)
128         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Luz del mapa segun climatologia desactivada.", 255, 255, 255, False, True, False)
130         LightA.LightRenderAll

        End If

        Call SyncLightOptions
132     MapInfo.Changed = 1
        Exit Sub
Check3_MouseUp_Err:
134     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Check3_MouseUp", Erl)

136     Resume Next

End Sub

Private Sub DiaNoche()

        On Error GoTo DiaNoche_Err

100     isNightView = Not isNightView
102     Call ApplyViewBaseLight

104     If isNightView Then
106         LvBOpcion(DAY_NIGHT_TOGGLE_BUTTON).BackColor = TOGGLE_BUTTON_ON_COLOR
108         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Vista de trabajo: noche (no modifica el mapa).", 255, 255, 255, False, True, False)
        Else
110         LvBOpcion(DAY_NIGHT_TOGGLE_BUTTON).BackColor = TOGGLE_BUTTON_OFF_COLOR
112         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Vista de trabajo: dia (no modifica el mapa).", 255, 255, 255, False, True, False)

        End If

        Exit Sub
DiaNoche_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.DiaNoche", Erl)

116     Resume Next

End Sub

Private Sub ApplyViewBaseLight()

        On Error GoTo ApplyViewBaseLight_Err

100     If isNightView Then
102         Call engine.Map_Base_Light_Set(NIGHT_VIEW_BASE_LIGHT)
104     ElseIf ColorAmb <> 0 Then
106         Call engine.Map_Base_Light_Set(ColorAmb)
        Else
108         Call engine.Map_Base_Light_Set(MAP_DAY_BASE_LIGHT)

        End If

        Exit Sub
ApplyViewBaseLight_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ApplyViewBaseLight", Erl)

112     Resume Next

End Sub

Public Sub ResetNightView()

        On Error GoTo ResetNightView_Err

100     isNightView = False
102     LvBOpcion(DAY_NIGHT_TOGGLE_BUTTON).BackColor = TOGGLE_BUTTON_OFF_COLOR

        Exit Sub
ResetNightView_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ResetNightView", Erl)

106     Resume Next

End Sub

Private Sub SetMapBaseLight(ByVal baseLight As Long)

        On Error GoTo SetMapBaseLight_Err

100     ColorAmb = baseLight
102     Picture3.Enabled = True
104     Picture3.BackColor = RGB((baseLight And COLOR_RED_MASK) \ COLOR_RED_DIVISOR, (baseLight And COLOR_GREEN_MASK) \ COLOR_GREEN_DIVISOR, baseLight And COLOR_BLUE_MASK)
106     LuzMapa.Text = Hex(baseLight And COLOR_RGB_MASK)
108     Call ApplyViewBaseLight
110     Call SyncLightOptions
112     MapInfo.Changed = 1

        Exit Sub
SetMapBaseLight_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.SetMapBaseLight", Erl)

116     Resume Next

End Sub

Public Sub SyncLightOptions()

        On Error GoTo SyncLightOptions_Err

100     isSyncingLightOptions = True
102     Check3.value = IIf(ColorAmb = 0, vbChecked, vbUnchecked)
104     optLight(LIGHT_OPTION_DAY).value = (ColorAmb = MAP_DAY_BASE_LIGHT)
106     optLight(LIGHT_OPTION_NIGHT).value = (ColorAmb = MAP_NIGHT_BASE_LIGHT)
108     isSyncingLightOptions = False

        Exit Sub
SyncLightOptions_Err:
110     isSyncingLightOptions = False
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.SyncLightOptions", Erl)

114     Resume Next

End Sub

Private Sub optLight_Click(index As Integer)

        On Error GoTo optLight_Click_Err

100     If LoadingMap Or isSyncingLightOptions Then Exit Sub

102     If index = LIGHT_OPTION_NIGHT Then
104         Call SetMapBaseLight(MAP_NIGHT_BASE_LIGHT)
106         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Luz base del mapa: noche.", 255, 255, 255, False, True, False)
        Else
108         Call SetMapBaseLight(MAP_DAY_BASE_LIGHT)
110         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Luz base del mapa: dia.", 255, 255, 255, False, True, False)

        End If

        Exit Sub
optLight_Click_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.optLight_Click", Erl)

114     Resume Next

End Sub

Private Sub chkInviCata_Click()

        On Error GoTo chkInviCata_Click_Err

100     If LoadingMap Then Exit Sub
102     If MapDat.lluvia = 0 Then
104         MapDat.lluvia = 1
106         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Invi Catas activado.", 255, 255, 255, False, True, False)
        Else
108         MapDat.lluvia = 0
110         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Invi Catas desactivado.", 255, 255, 255, False, True, False)

        End If

112     MapInfo.Changed = 1
        Exit Sub
chkInviCata_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.chkInviCata_Click", Erl)

116     Resume Next

End Sub

Private Sub cmdNombreAuto_Click()
        Dim numeroMapa As String

        Dim NombreMapa As String

100     Call ApplyMapNameFromNameMapa
End Sub

Private Sub txtMapa_Change()

End Sub

Function ObtenerNombreMapa(numeroMapa As String) As String

        On Error GoTo ObtenerNombreMapa_Err

        Dim rutaArchivo  As String
        Dim Linea        As String
        Dim separatorPos As Long
        Dim lineKey      As String
        Dim searchedKey  As String
        Dim ff           As Integer

100     rutaArchivo = App.Path & "\..\Recursos\init\NameMapa.dat"
102     If LenB(Dir$(rutaArchivo)) = 0 Then Exit Function

104     searchedKey = LCase$("mapa" & Trim$(numeroMapa))

106     ff = FreeFile
108     Open rutaArchivo For Input As #ff

110     Do Until EOF(ff)
112         Line Input #ff, Linea
114         separatorPos = InStr(Linea, "=")

116         If separatorPos > 1 Then
118             lineKey = LCase$(Trim$(Left$(Linea, separatorPos - 1)))

120             If lineKey = searchedKey Then
122                 ObtenerNombreMapa = Trim$(mid$(Linea, separatorPos + 1))
                    Exit Do
                End If
            End If
124     Loop

126     Close #ff
        Exit Function

ObtenerNombreMapa_Err:
128     If ff <> 0 Then Close #ff
130     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ObtenerNombreMapa", Erl)

End Function

Public Sub ApplyMapNameFromNameMapa()

        On Error GoTo ApplyMapNameFromNameMapa_Err

        Dim nameFromFile As String

100     nameFromFile = ObtenerNombreMapa(Label16.Caption)
102     If LenB(nameFromFile) = 0 Then Exit Sub
104     If txtnamemapa.Text = nameFromFile Then Exit Sub

106     txtnamemapa.Text = nameFromFile
108     MapInfo.Changed = 1
110     StatTxt.Text = "Nombre del mapa tomado de NameMapa.dat: " & nameFromFile

        Exit Sub
ApplyMapNameFromNameMapa_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ApplyMapNameFromNameMapa", Erl)

End Sub

Function FileOpen(fileNum As Integer) As Boolean

        On Error Resume Next

        Dim dummy As String

100     Input #fileNum, dummy

102     If Err.Number <> 0 Then
104         Err.Clear
106         FileOpen = False
        Else
108         FileOpen = True

        End If

End Function

Private Sub ListaParticulas_Click()

        On Error GoTo ListaParticulas_Click_Err

        Dim particleIndex As Long

100     If ListaParticulas.ListIndex < 0 Then Exit Sub
102     particleIndex = Val(ReadField(2, ListaParticulas.List(ListaParticulas.ListIndex), Asc("#")))
104     numerodeparticula.Text = particleIndex
106     Call ShowParticlePreview(particleIndex)
        Exit Sub
ListaParticulas_Click_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ListaParticulas_Click", Erl)

110     Resume Next

End Sub

Private Sub FillParticleList(ByVal filterText As String)

        On Error GoTo FillParticleList_Err

        Dim particleIndex As Long
        Dim searchText    As String
        Dim displayText   As String

100     searchText = LCase$(Trim$(filterText))
102     Call ListaParticulas.Clear

104     For particleIndex = 1 To ParticulasTotales
106         displayText = StreamData(particleIndex).Name & " - #" & particleIndex

108         If LenB(searchText) = 0 Or InStr(1, LCase$(displayText), searchText, vbBinaryCompare) > 0 Then
110             Call ListaParticulas.AddItem(displayText)
            End If

112     Next particleIndex

        Exit Sub
FillParticleList_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.FillParticleList", Erl)

116     Resume Next

End Sub

Private Sub ShowParticlePreview(ByVal particleIndex As Long)

        On Error GoTo ShowParticlePreview_Err

100     If particleIndex < 1 Or particleIndex > ParticulasTotales Then Exit Sub
102     If StreamData(particleIndex).NumGrhs < 1 Then Exit Sub
104     Call GrhRenderToHdcFit(picture1, StreamData(particleIndex).grh_list(1))

        Exit Sub
ShowParticlePreview_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ShowParticlePreview", Erl)

108     Resume Next

End Sub

Private Sub txtParticleFilter_Change()

        On Error GoTo txtParticleFilter_Change_Err

100     Call FillParticleList(txtParticleFilter.Text)

        Exit Sub
txtParticleFilter_Change_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.txtParticleFilter_Change", Erl)

104     Resume Next

End Sub

Private Sub txtParticleFilter_GotFocus()

100     HotKeysAllow = False

End Sub

Private Sub txtParticleFilter_LostFocus()

100     HotKeysAllow = True

End Sub

Private Sub LvBMundo_Click(index As Integer)
100     Call FrmMundo.Show

End Sub

Private Sub LvBToolsHaracin_Click(index As Integer)
100     Radio = 1

102     If Radio = 0 Then Radio = 1
104     If Radio >= 5 Then Radio = 5
106     FrmRender.Show

End Sub

Private Sub lvlMax_Change()

        On Error GoTo lvlMax_Change_Err

        Dim value As Double

100     If LoadingMap Then Exit Sub

102     value = Val(lvlMax.Text)

104     If value < MAP_LEVEL_MIN_VALUE Then
106         lvlMax.Text = CStr(MAP_LEVEL_MIN_VALUE)
108         Exit Sub
        End If

110     If value > MAP_LEVEL_MAX_VALUE Then
112         lvlMax.Text = CStr(MAP_LEVEL_MAX_VALUE)
114         Exit Sub
        End If

116     MapDat.level = (MapDat.level And &HFFFF00FF) Or (value * &H100)
118     MapInfo.Changed = 1
120     Call AddtoRichTextBox(FrmMain.RichTextBox1, MAP_LEVEL_MAX_MESSAGE & value, MAP_LEVEL_MESSAGE_COLOR, MAP_LEVEL_MESSAGE_COLOR, MAP_LEVEL_MESSAGE_COLOR, False, True, False)
        Exit Sub
lvlMax_Change_Err:
122     Call RegistrarError(Err.Number, Err.Description, "FrmMain.lvlMax_Change", Erl)

124     Resume Next

End Sub

Private Sub lvlMin_Change()

        On Error GoTo lvlMin_Change_Err

        Dim value As Double

100     If LoadingMap Then Exit Sub

102     value = Val(lvlMin.Text)

104     If value < MAP_LEVEL_MIN_VALUE Then
106         lvlMin.Text = CStr(MAP_LEVEL_MIN_VALUE)
108         Exit Sub
        End If

110     If value > MAP_LEVEL_MAX_VALUE Then
112         lvlMin.Text = CStr(MAP_LEVEL_MAX_VALUE)
114         Exit Sub
        End If

116     MapDat.level = (MapDat.level And &HFFFFFF00) Or value
118     MapInfo.Changed = 1
120     Call AddtoRichTextBox(FrmMain.RichTextBox1, MAP_LEVEL_MIN_MESSAGE & value, MAP_LEVEL_MESSAGE_COLOR, MAP_LEVEL_MESSAGE_COLOR, MAP_LEVEL_MESSAGE_COLOR, False, True, False)
        Exit Sub
lvlMin_Change_Err:
122     Call RegistrarError(Err.Number, Err.Description, "FrmMain.lvlMin_Change", Erl)

124     Resume Next

End Sub

Private Sub mnuCopiarCapasF1_Click()
100     Call CopiarSeleccionGrupoCapas(1)

End Sub

Private Sub mnuCopiarCapasF2_Click()
100     Call CopiarSeleccionGrupoCapas(2)

End Sub

Private Sub mnuCopiarCapasF3_Click()
100     Call CopiarSeleccionGrupoCapas(3)

End Sub
Private Sub mnuCapa1_Click()
100     Call PegarSeleccionCapa1

End Sub

Private Sub mnuCapa2_Click()
100     Call PegarSeleccionCapa2

End Sub

Private Sub mnuCapa3_Click()
100     Call PegarSeleccionCapa3

End Sub

Private Sub mnuCapa4_Click()
100     Call PegarSeleccionCapa4

End Sub

Private Sub mnuVerMarco_Click()

        On Error GoTo mnuVerMarco_Click_Err

100     VerMarco = (VerMarco = False)
102     mnuVerMarco.Checked = VerMarco
        Exit Sub
mnuVerMarco_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerMarco_Click", Erl)

106     Resume Next

End Sub

Private Sub numerodeparticula_Change()

    'FrmMain.ListaParticulas.ListIndex = FrmMain.numerodeparticula.Text
End Sub

Private Sub OutMap_Change()

100     If LoadingMap Then Exit Sub
102     MapDat.salida = Val(OutMap.Text) & "-" & Val(OutX.Text) & "-" & Val(OutY.Text)
104     MapInfo.Changed = 1

End Sub

Private Sub OutX_Change()

100     If LoadingMap Then Exit Sub
102     MapDat.salida = Val(OutMap.Text) & "-" & Val(OutX.Text) & "-" & Val(OutY.Text)
104     MapInfo.Changed = 1

End Sub

Private Sub OutY_Change()

100     If LoadingMap Then Exit Sub
102     MapDat.salida = Val(OutMap.Text) & "-" & Val(OutX.Text) & "-" & Val(OutY.Text)
104     MapInfo.Changed = 1

End Sub

Private Sub ProbarMidi_Click()
    On Error GoTo ProbarMidi_Click_Err
    Dim mciResult     As Long
    Dim musicNumber   As Integer
    Dim oggFilePath   As String

100 If IsPlaying Then
102     mciResult = mciSendString("close mus", 0&, 0, 0)
104     IsPlaying = False
    End If

106 musicNumber = Val(FrmMain.TxtMidi.Text)
108 If musicNumber <= 0 Then Exit Sub

110 oggFilePath = App.Path & OGG_MUSIC_FOLDER & OGG_MUSIC_PREFIX & CStr(musicNumber) & OGG_MUSIC_EXT

112 If Dir$(oggFilePath) = vbNullString Then
114     Call AddtoRichTextBox(FrmMain.RichTextBox1, "No existe " & oggFilePath, 255, 0, 0, False, True, False)
        Exit Sub
    End If

116 If ShellExecute(FrmMain.hwnd, "open", oggFilePath, vbNullString, vbNullString, SW_SHOWNORMAL) <= SHELL_EXECUTE_MIN_OK Then
118     Call AddtoRichTextBox(FrmMain.RichTextBox1, "No hay un programa asociado para abrir archivos .ogg", 255, 0, 0, False, True, False)
    End If
    Exit Sub

ProbarMidi_Click_Err:
126     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ProbarMidi_Click", Erl)

End Sub

Private Sub Seguro_Click()

        On Error GoTo Check4_MouseUp_Err

100     If LoadingMap Then Exit Sub
102     If MapDat.Seguro = 1 Then
104         MapDat.Seguro = 0
106         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Mapa cambiado a inseguro", 255, 255, 255, False, True, False)
        Else
108         MapDat.Seguro = 1
110         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Mapa cambiado a seguro.", 255, 255, 255, False, True, False)

        End If

112     MapInfo.Changed = 1
        Exit Sub
Check4_MouseUp_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Check4_MouseUp", Erl)

116     Resume Next

End Sub

Private Sub invicata_Click()

        On Error GoTo Check5_MouseUp_Err

100     If LoadingMap Then Exit Sub
102     If MapDat.InviCata_mode = 1 Then
104         MapDat.InviCata_mode = 0
106         Call AddtoRichTextBox(FrmMain.RichTextBox1, "InviCata de mapa desactivado.", 255, 255, 255, False, True, False)
        Else
108         MapDat.InviCata_mode = 1
110         Call AddtoRichTextBox(FrmMain.RichTextBox1, "InviCata de mapa activado.", 255, 255, 255, False, True, False)

        End If

112     MapInfo.Changed = 1
        Exit Sub
Check5_MouseUp_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Check5_MouseUp", Erl)

116     Resume Next

End Sub

Private Sub Check6_Click()

        On Error GoTo Check6_Click_Err

100     AlphaTecho = Not AlphaTecho
        Exit Sub
Check6_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Check6_Click", Erl)

104     Resume Next

End Sub

Private Sub Command14_Click()

        On Error GoTo Command14_Click_Err

        Dim Y As Integer

        Dim X As Integer

100     For Y = YMinMapSize To YMaxMapSize
102         For X = XMinMapSize To XMaxMapSize

104             If MapData(X, Y).particle_Index = 180 Then
106                 MapData(X, Y).particle_Index = 0

                End If

108         Next X
110     Next Y

        Exit Sub
Command14_Click_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Command14_Click", Erl)

114     Resume Next

End Sub

Private Sub Command15_Click()

        On Error GoTo Command15_Click_Err

        Dim Y As Long

        Dim X As Long

100     For Y = YMinMapSize To YMaxMapSize
102         For X = XMinMapSize To XMaxMapSize
                'If MapData(X, Y).NPCIndex = Text1 Then
                '     MapData(X, Y).NPCIndex = Text2
                'End If
104         Next X
106     Next Y

108     Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
        Exit Sub
Command15_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Command15_Click", Erl)

112     Resume Next

End Sub

Private Sub Command4_Click()

        On Error GoTo Command4_Click_Err

100     SavePicture MiniMapas2.image, App.Path & "\recursos\minimapas\" & MapPest(4).Caption & ".png"
        '102     Debug.Print Dialog.FileName
102     Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
        Exit Sub
Command4_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Command4_Click", Erl)

106     Resume Next

End Sub

Private Sub chkBloqueo_Click(index As Integer)

        On Error GoTo chkBloqueo_Click_Err

100     maskBloqueo = maskBloqueo Xor 2 ^ index
        Exit Sub
chkBloqueo_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.chkBloqueo_Click", Erl)

104     Resume Next

End Sub

Private Sub cmdCovertitMap_Click()

        On Error GoTo cmdCovertitMap_Click_Err

100     FormatoIAO = True

        Dim i As Integer

102     For i = 1 To 318
104         FormatoIAO = False

106         If FileExist(App.Path & "\Conversor\Mapa" & i & ".map", vbNormal) = True Then
108             Call modMapIO.NuevoMapa
110             Call MapaV3_Cargar(App.Path & "\Conversor\Mapa" & i & ".map")
112             FormatoIAO = True
114             Call MapaV2_Guardar(App.Path & "\Conversor\Mapa" & i & ".csm")

                'Info.Caption = "Mapa" & i & " convertido correctamente!"
            End If

116     Next i

        Exit Sub
cmdCovertitMap_Click_Err:
118     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cmdCovertitMap_Click", Erl)

120     Resume Next

End Sub

Private Sub cmdDM_Click(index As Integer)

        On Error GoTo cmdDM_Click_Err

100     frmConfigSup.DespMosaic.value = vbChecked

102     Select Case index

            Case 0 'A
104             frmConfigSup.DMLargo.Text = Val(frmConfigSup.DMLargo.Text) + 1

106         Case 1 '<
108             frmConfigSup.DMAncho.Text = Val(frmConfigSup.DMAncho.Text) + 1

110         Case 2 '>
112             frmConfigSup.DMAncho.Text = Val(frmConfigSup.DMAncho.Text) - 1

114         Case 3 'V
116             frmConfigSup.DMLargo.Text = Val(frmConfigSup.DMLargo.Text) - 1

118         Case 4 '0
120             frmConfigSup.DMAncho.Text = 0
122             frmConfigSup.DMLargo.Text = 0

        End Select

        Exit Sub
cmdDM_Click_Err:
124     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cmdDM_Click", Erl)

126     Resume Next

End Sub

Private Sub Remplazograficos()

        On Error GoTo Remplazograficos_Err

        Dim Y As Integer

        Dim X As Integer

        Dim c As Integer

        Dim D As Integer

100     For Y = YMinMapSize To YMaxMapSize
102         For X = XMinMapSize To XMaxMapSize
                '***************************************************************************
                'ReyarB  comprobar bien antes de usar
                '***************************************************************************
                ' If MapData(X, y).OBJInfo.objindex > 0 Then
                '  If ObjData(MapData(X, y).OBJInfo.objindex).ObjType = 4 Then
                '   If MapData(X, y).Graphic(3).grhindex = MapData(X, y).ObjGrh.grhindex Then MapData(X, y).Graphic(3).grhindex = 0
                '   MapData(X, y).OBJInfo.objindex = 0
                '   MapData(X, y).OBJInfo.Amount = 0
                '   MapData(X, y).Blocked = 0
                ' End If
                '  End If
                '            If MapData(X, y).Graphic(c).grhindex = txtGRH.Text Then
                '                MapData(X, y).Graphic(D).grhindex = TxtGrh2.Text
                '                'InitGrh MapData(X, y).Graphic(2), 0
                '                MapData(X, y).Graphic(2).grhindex = TxtGrh.Text
                '                InitGrh MapData(X, y).Graphic(2), TxtGrh2.Text
                '            End If
                '        If MapData(X, y).Graphic(3).grhindex = 12445 Then
                '            MapData(X, y).Graphic(3).grhindex = 0
                '            'InitGrh MapData(X, y).Graphic(2), 0
                '            MapData(X, y).Graphic(2).grhindex = 12445
                '            InitGrh MapData(X, y).Graphic(2), 12445
                '        End If
                ' Dim num As Long
                ' For num = 943 To 950
                '   If MapData(X, y).Graphic(3).grhindex = num Then
                ' MapData(X, y).Graphic(3).grhindex = 0
                'InitGrh MapData(X, y).Graphic(2), 0
                'MapData(X, y).Graphic(2).grhindex = num
                ' InitGrh MapData(X, y).Graphic(2), num
                ' End If
                ' Next num
104         Next X
106     Next Y

        Exit Sub
Remplazograficos_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Remplazograficos", Erl)

110     Resume Next

End Sub

Private Sub copyauto_Click()

        On Error GoTo copyauto_Click_Err

100     Form3.Show , FrmMain
        Exit Sub
copyauto_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.copyauto_Click", Erl)

104     Resume Next

End Sub

Private Sub copyborder_Click()

        On Error GoTo copyborder_Click_Err

100     Form2.Show , FrmMain
        Exit Sub
copyborder_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.copyborder_Click", Erl)

104     Resume Next

End Sub

Private Sub desptranslados_Click()

        On Error GoTo desptranslados_Click_Err

100     DesplazarTranslados.Show
        Exit Sub
desptranslados_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.desptranslados_Click", Erl)

104     Resume Next

End Sub

Private Sub Dibujarmini_Click()

        On Error GoTo Dibujarmini_Click_Err

100     Call DibujarMiniMapa
        Exit Sub
Dibujarmini_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Dibujarmini_Click", Erl)

104     Resume Next

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
        On Error GoTo Form_KeyDown_Err
        Dim NpcSeleccionadoIndex As Integer
        Dim BloquearAjusteOffset As Boolean

9650    If KeyCode = vbKeyEscape And PasteModeActive Then
9652        Call EndPasteMode
9654        KeyCode = 0
            Exit Sub
        End If

        '    If KeyCode = vbKeySpace Then
        '        If FrmBloques.Visible = True Then
        '            Call InsertarBloque
        '
        '        End If
        '
        '    End If
100     If Not ShouldBypassGlobalNumericShortcuts Then

            If MostrarNpcDesc = True And (Shift = 0 Or (Shift And vbCtrlMask) <> 0 Or KeyCode = vbKeyAdd Or KeyCode = vbKeySubtract Or KeyCode = 187 Or KeyCode = 189) Then
                Select Case KeyCode
                    Case vbKeyUp
                        If (Shift And vbCtrlMask) <> 0 Then
                            MoverNpcSeleccionadoDesc 0, -1
                        Else
                            If MostrarNpcDescX >= XMinMapSize And MostrarNpcDescX <= XMaxMapSize And MostrarNpcDescY >= YMinMapSize And MostrarNpcDescY <= YMaxMapSize Then
                                NpcSeleccionadoIndex = MapData(MostrarNpcDescX, MostrarNpcDescY).npcIndex
                            End If
                            BloquearAjusteOffset = False
                            If MostrarNpcDescBody > 0 Then
                                AjustarOffsetBodyNPC MostrarNpcDescBody, 0, -1
                            End If
                        End If
                        KeyCode = 0
                        Exit Sub
                    Case vbKeyRight
                        If (Shift And vbCtrlMask) <> 0 Then
                            MoverNpcSeleccionadoDesc 1, 0
                        Else
                            If MostrarNpcDescX >= XMinMapSize And MostrarNpcDescX <= XMaxMapSize And MostrarNpcDescY >= YMinMapSize And MostrarNpcDescY <= YMaxMapSize Then
                                NpcSeleccionadoIndex = MapData(MostrarNpcDescX, MostrarNpcDescY).npcIndex
                            End If
                            BloquearAjusteOffset = (NpcSeleccionadoIndex > 0 And NpcData(NpcSeleccionadoIndex).head <= 0)
                            If MostrarNpcDescBody > 0 Then
                                If BloquearAjusteOffset Then
                                    StatTxt.Text = "Sin Head: ajuste X bloqueado (Y permitido)"
                                Else
                                    AjustarOffsetBodyNPC MostrarNpcDescBody, 1, 0
                                End If
                            End If
                        End If
                        KeyCode = 0
                        Exit Sub
                    Case vbKeyDown
                        If (Shift And vbCtrlMask) <> 0 Then
                            MoverNpcSeleccionadoDesc 0, 1
                        Else
                            If MostrarNpcDescX >= XMinMapSize And MostrarNpcDescX <= XMaxMapSize And MostrarNpcDescY >= YMinMapSize And MostrarNpcDescY <= YMaxMapSize Then
                                NpcSeleccionadoIndex = MapData(MostrarNpcDescX, MostrarNpcDescY).npcIndex
                            End If
                            BloquearAjusteOffset = False
                            If MostrarNpcDescBody > 0 Then
                                AjustarOffsetBodyNPC MostrarNpcDescBody, 0, 1
                            End If
                        End If
                        KeyCode = 0
                        Exit Sub
                    Case vbKeyLeft
                        If (Shift And vbCtrlMask) <> 0 Then
                            MoverNpcSeleccionadoDesc -1, 0
                        Else
                            If MostrarNpcDescX >= XMinMapSize And MostrarNpcDescX <= XMaxMapSize And MostrarNpcDescY >= YMinMapSize And MostrarNpcDescY <= YMaxMapSize Then
                                NpcSeleccionadoIndex = MapData(MostrarNpcDescX, MostrarNpcDescY).npcIndex
                            End If
                            BloquearAjusteOffset = (NpcSeleccionadoIndex > 0 And NpcData(NpcSeleccionadoIndex).head <= 0)
                            If MostrarNpcDescBody > 0 Then
                                If BloquearAjusteOffset Then
                                    StatTxt.Text = "Sin Head: ajuste X bloqueado (Y permitido)"
                                Else
                                    AjustarOffsetBodyNPC MostrarNpcDescBody, -1, 0
                                End If
                            End If
                        End If
                        KeyCode = 0
                        Exit Sub
                    Case vbKeyAdd
                        If MostrarNpcDescBody > 0 Then AjustarVelocidadBodyNPC MostrarNpcDescBody, 0.0555
                        KeyCode = 0
                        Exit Sub
                    Case 187
                        If (Shift And vbShiftMask) <> 0 Then
                            If MostrarNpcDescBody > 0 Then AjustarVelocidadBodyNPC MostrarNpcDescBody, 0.0555
                            KeyCode = 0
                            Exit Sub
                        End If
                    Case vbKeySubtract
                        If MostrarNpcDescBody > 0 Then AjustarVelocidadBodyNPC MostrarNpcDescBody, -0.0555
                        KeyCode = 0
                        Exit Sub
                    Case 189
                        If MostrarNpcDescBody > 0 Then AjustarVelocidadBodyNPC MostrarNpcDescBody, -0.0555
                        KeyCode = 0
                        Exit Sub
                End Select
            End If

102         If Shift = 0 Then
                Select Case KeyCode

                    Case vbKey1, vbKeyNumpad1
104                     cCapas.Text = 1
106                     KeyCode = 0

                    Case vbKey2, vbKeyNumpad2
108                     cCapas.Text = 2
110                     KeyCode = 0

                    Case vbKey3, vbKeyNumpad3
112                     cCapas.Text = 3
114                     KeyCode = 0

                    Case vbKey4, vbKeyNumpad4
116                     cCapas.Text = 4
118                     KeyCode = 0

                    Case vbKey5, vbKeyNumpad5
9010                    cCapas.Text = 5
9012                    KeyCode = 0

                End Select
            End If


        End If

120     If (Shift And vbCtrlMask) <> 0 And (Shift And vbShiftMask) <> 0 Then

122         Select Case KeyCode

                Case vbKeyS

124                 If cSeleccionarSuperficie.Enabled = True Then
126                     cSeleccionarSuperficie.value = (cSeleccionarSuperficie.value = False)
128                     Call cSeleccionarSuperficie_Click
130                     KeyCode = 0

                    End If

            End Select

        End If

        Exit Sub
Form_KeyDown_Err:
132     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Form_KeyDown", Erl)

134     Resume Next

End Sub

Private Function ManejarAtajoSeleccionCapas(ByRef KeyCode As Integer, ByVal Shift As Integer) As Boolean

        On Error GoTo ManejarAtajoSeleccionCapas_Err

        If Shift <> 0 Then Exit Function

100     Select Case KeyCode

            Case vbKeyF1
102             Call CopiarSeleccionGrupoCapas(1)
104             KeyCode = 0
106             ManejarAtajoSeleccionCapas = True

            Case vbKeyF2
108             Call CopiarSeleccionGrupoCapas(2)
110             KeyCode = 0
112             ManejarAtajoSeleccionCapas = True

            Case vbKeyF3
114             Call CopiarSeleccionGrupoCapas(3)
116             KeyCode = 0
118             ManejarAtajoSeleccionCapas = True

        End Select

        Exit Function
ManejarAtajoSeleccionCapas_Err:
120     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ManejarAtajoSeleccionCapas", Erl)

122     Resume Next

End Function
Private Function ShouldBypassGlobalNumericShortcuts() As Boolean

        On Error GoTo ShouldBypassGlobalNumericShortcuts_Err

100     If ActiveControl Is Nothing Then Exit Function

102     Select Case TypeName(ActiveControl)

            Case "TextBox", "ComboBox"
104             ShouldBypassGlobalNumericShortcuts = True

        End Select

        Exit Function
ShouldBypassGlobalNumericShortcuts_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ShouldBypassGlobalNumericShortcuts", Erl)

108     Resume Next

End Function

Private Sub hielo_Click()

        On Error GoTo hielo_Click_Err

100     cGrh.Text = DameGrhIndex(621)
102     Call modPaneles.VistaPreviaDeSup
        Exit Sub
hielo_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.hielo_Click", Erl)

106     Resume Next

End Sub

Private Sub Label16_Click()

        On Error GoTo Label16_Click_Err

        ' Timer4.Enabled = True
        Exit Sub
Label16_Click_Err:
100     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Label16_Click", Erl)

102     Resume Next

End Sub

Private Sub LuzMapa_Change()

    'MapInfo.Changed = 1
End Sub

Private Sub LvBOpcion_Click(index As Integer)

        On Error GoTo LvBOpcion_Click_Err

100     Select Case index

            Case 0
102             Call SetBlocksVisible(Not VerBlockeados)

112         Case 1
114             mnuVerTranslados.Checked = (mnuVerTranslados.Checked = False)

116             If mnuVerTranslados.Checked = False Then
118                 LvBOpcion(1).BackColor = &H80000000
                Else
120                 LvBOpcion(1).BackColor = &H80FF80

                End If

122         Case 2
124             mnuVerObjetos.Checked = (mnuVerObjetos.Checked = False)

126             If mnuVerObjetos.Checked = False Then
128                 LvBOpcion(2).BackColor = &H80000000
                Else
130                 LvBOpcion(2).BackColor = &H80FF80

                End If

132         Case 3
134             cVerTriggers.value = (cVerTriggers.value = False)
136             mnuVerTriggers.Checked = cVerTriggers.value

138             If mnuVerTriggers.Checked = False Then
140                 LvBOpcion(3).BackColor = &H80000000
                Else
142                 LvBOpcion(3).BackColor = &H80FF80

                End If

144         Case 4
146             mnuVerCapa(1).Checked = (mnuVerCapa(1).Checked = False)

148             If mnuVerCapa(1).Checked = False Then
150                 LvBOpcion(4).BackColor = &H80000000
                Else
152                 LvBOpcion(4).BackColor = &H80FF80

                End If

154         Case 5
156             mnuVerCapa(2).Checked = (mnuVerCapa(2).Checked = False)

158             If mnuVerCapa(2).Checked = False Then
160                 LvBOpcion(5).BackColor = &H80000000
                Else
162                 LvBOpcion(5).BackColor = &H80FF80

                End If

164         Case 6
166             mnuVerCapa(3).Checked = (mnuVerCapa(3).Checked = False)

168             If mnuVerCapa(3).Checked = False Then
170                 LvBOpcion(6).BackColor = &H80000000
                Else
172                 LvBOpcion(6).BackColor = &H80FF80

                End If

174         Case 7
176             mnuVerCapa(4).Checked = (mnuVerCapa(4).Checked = False)

178             If mnuVerCapa(4).Checked = False Then
180                 LvBOpcion(7).BackColor = &H80000000
                Else
182                 LvBOpcion(7).BackColor = &H80FF80

                End If
            
9000        Case LAYER5_TOGGLE_BUTTON
9002            mnuVerCapa(5).Checked = (mnuVerCapa(5).Checked = False)

9004            If mnuVerCapa(5).Checked = False Then
9006                LvBOpcion(LAYER5_TOGGLE_BUTTON).BackColor = &H80000000
                Else
9008                LvBOpcion(LAYER5_TOGGLE_BUTTON).BackColor = &H80FF80
                End If

9020        Case LIGHT_MARKS_TOGGLE_BUTTON
9022            Call SetLightsVisible(Not mnuVerLuces.Checked)

9030        Case PARTICLE_MARKS_TOGGLE_BUTTON
9032            Call SetParticlesVisible(Not mnuVerParticulas.Checked)

184         Case 8
186             Call frmOptimizar.cOptimizar_Click
                'Norte
188             Call CopiarEspejado(1, 100, 11, 22) 'Command1_Click copio para pegar al Norte
190             Call PegarEspejado("Norte") 'pego en el norte
                ' copio el de arriba al oeste
192             Call CopiarEspejado(14, 27, 1, 100) 'Command2_Click copio para pegar en Oeste
194             Call PegarEspejado("Oeste") 'pego en el Oeste
                ' vuelvo
196             Call CopiarEspejado(75, 87, 1, 100) 'Command3_Click copio para pegar al Este
198             Call PegarEspejado("Este") ' pego en el Este
                'copio al sur
200             Call CopiarEspejado(1, 100, 81, 90) 'Command4_Click copia para pegar al Sur
202             Call PegarEspejado("Sur") 'pego en el Sur
                'Oeste
204             Call CopiarEspejado(14, 27, 1, 100) 'Command2_Click copio para pegar en Oeste
206             Call PegarEspejado("Oeste") 'pego en el Oeste
                'copio sur y vuelvo
208             Call CopiarEspejado(1, 100, 81, 90) 'Command4_Click copia para pegar al Sur
210             Call PegarEspejado("Sur") 'pego en el Sur
212             Call CopiarEspejado(1, 100, 11, 22) 'Command1_Click copio para pegar al Norte
214             Call PegarEspejado("Norte") 'pego en el norte
216             Call CopiarEspejado(75, 87, 1, 100) 'Command3_Click copio para pegar al Este
218             Call PegarEspejado("Este") ' pego en el Este
                'Este
220             Call CopiarEspejado(75, 87, 1, 100) 'Command3_Click copio para pegar al Este
222             Call PegarEspejado("Este") ' pego en el Este
                ' copio y vuelvo al norte
224             Call CopiarEspejado(1, 100, 11, 22) 'Command1_Click copio para pegar al Norte
226             Call PegarEspejado("Norte") 'pego en el norte
228             Call CopiarEspejado(1, 100, 81, 90) 'Command4_Click copia para pegar al Sur
230             Call PegarEspejado("Sur") 'pego en el Sur
232             Call CopiarEspejado(14, 27, 1, 100) 'Command2_Click copio para pegar en Oeste
234             Call PegarEspejado("Oeste") 'pego en el Oeste
                'Sur
236             Call CopiarEspejado(1, 100, 81, 90) 'Command4_Click copia para pegar al Sur
238             Call PegarEspejado("Sur") 'pego en el Sur
                'copio este y vuelvo
240             Call CopiarEspejado(75, 87, 1, 100) 'Command3_Click copio para pegar al Este
242             Call PegarEspejado("Este") ' pego en el Este
244             Call CopiarEspejado(14, 27, 1, 100) 'Command2_Click copio para pegar en Oeste
246             Call PegarEspejado("Oeste") 'pego en el Oeste
248             Call CopiarEspejado(1, 100, 11, 22) 'Command1_Click copio para pegar al Norte
250             Call PegarEspejado("Norte") 'pego en el norte

252         Case 9
254             Call frmOptimizar.cOptimizar_Click
256             frmUnionAdyacente.Show

258         Case 10
260             Form2.Show , FrmMain

262         Case 11
264             abrirmapn_Click

266         Case 12

268             If LvBOpcion(12).Caption = "Visor GRHs" Then
270                 Shell App.Path & "\VisorWE.exe", vbNormalFocus ' Abre el archivo ejecutable en una nueva ventana
272                 LvBOpcion(12).Caption = "Cerrar Visor"
                Else
274                 Call CerrarProceso("Asistente para Haracin")
276                 LvBOpcion(12).Caption = "Visor GRHs"

                End If

278         Case 13 'Norte
280             Call CopiarEspejado(1, 100, 11, 22) 'Command1_Click copio para pegar al Norte
282             Call PegarEspejado("Norte") 'pego en el norte
284             Call CopiarEspejado(1, 100, 81, 90) 'Command4_Click copia para pegar al Sur
286             Call PegarEspejado("Sur") 'pego en el Sur

288         Case 14 'Oeste
290             Call CopiarEspejado(14, 27, 1, 100) 'Command2_Click copio para pegar en Oeste
292             Call PegarEspejado("Oeste") 'pego en el Oeste
294             Call CopiarEspejado(75, 87, 1, 100) 'Command3_Click copio para pegar al Este
296             Call PegarEspejado("Este") ' pego en el Este

298         Case 15 'Este
300             Call CopiarEspejado(75, 87, 1, 100) 'Command3_Click copio para pegar al Este
302             Call PegarEspejado("Este") ' pego en el Este
304             Call CopiarEspejado(14, 27, 1, 100) 'Command2_Click copio para pegar en Oeste
306             Call PegarEspejado("Oeste") 'pego en el Oeste

308         Case 16 'Sur
310             Call CopiarEspejado(1, 100, 81, 90) 'Command4_Click copia para pegar al Sur
312             Call PegarEspejado("Sur") 'pego en el Sur
314             Call CopiarEspejado(1, 100, 11, 22) 'Command1_Click copio para pegar al Norte
316             Call PegarEspejado("Norte") 'pego en el norte

318         Case 17
320             Call modEdicion.Bloquear_Bordes
322             Call frmOptimizar.cOptimizar_Click

324         Case 18
326             mnuAutoCompletarSuperficies_Click

328         Case 19
330             Call DiaNoche

338         Case 20
340             cSeleccionarSuperficie = False
342             cGrh = 0
344             Call InsertarBloque

346         Case 21
348             Call frmRemplazo.Show

350         Case 22
356             Call mnuQuitarTriggers_Click

        End Select

        Exit Sub
LvBOpcion_Click_Err:
360     Call RegistrarError(Err.Number, Err.Description, "FrmMain.LvBOpcion_Click", Erl)

362     Resume Next

End Sub

Private Sub SetLightsVisible(ByVal isVisible As Boolean)

        On Error GoTo SetLightsVisible_Err

100     VerMarcasLuces = isVisible
102     mnuVerLuces.Checked = isVisible

104     If isVisible Then
106         LvBOpcion(LIGHT_MARKS_TOGGLE_BUTTON).BackColor = TOGGLE_BUTTON_ON_COLOR
        Else
108         LvBOpcion(LIGHT_MARKS_TOGGLE_BUTTON).BackColor = TOGGLE_BUTTON_OFF_COLOR
        End If

        Exit Sub
SetLightsVisible_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.SetLightsVisible", Erl)

112     Resume Next

End Sub

Private Sub SetParticlesVisible(ByVal isVisible As Boolean)

        On Error GoTo SetParticlesVisible_Err

100     VerMarcasParticulas = isVisible
102     mnuVerParticulas.Checked = isVisible

104     If isVisible Then
106         LvBOpcion(PARTICLE_MARKS_TOGGLE_BUTTON).BackColor = TOGGLE_BUTTON_ON_COLOR
        Else
108         LvBOpcion(PARTICLE_MARKS_TOGGLE_BUTTON).BackColor = TOGGLE_BUTTON_OFF_COLOR
        End If

        Exit Sub
SetParticlesVisible_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.SetParticlesVisible", Erl)

112     Resume Next

End Sub

Public Sub SetBlocksVisible(ByVal isVisible As Boolean)

        On Error GoTo SetBlocksVisible_Err

100     VerBlockeados = isVisible
102     mnuVerBloqueos.Checked = isVisible

104     If isVisible Then
106         LvBOpcion(0).BackColor = TOGGLE_BUTTON_ON_COLOR
        Else
108         LvBOpcion(0).BackColor = TOGGLE_BUTTON_OFF_COLOR
        End If

        Exit Sub
SetBlocksVisible_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.SetBlocksVisible", Erl)

112     Resume Next

End Sub

Private Sub MapFlags_Click(index As Integer)

        On Error GoTo MapFlags_Click_Err

        Dim Flag As Integer
        Dim flagSuffix As String

100     If Not LoadingMap Then

102         Flag = 2 ^ index
104         MapDat.restrict_mode = Val(MapDat.restrict_mode) Xor Flag
106         MapInfo.Changed = 1

108         If MapFlags(index).value = vbChecked Then
110             flagSuffix = MAP_FLAG_ENABLED_SUFFIX
            Else
112             flagSuffix = MAP_FLAG_DISABLED_SUFFIX
            End If

114         Call AddtoRichTextBox(FrmMain.RichTextBox1, MapFlags(index).Caption & flagSuffix, MAP_FLAG_MESSAGE_COLOR, MAP_FLAG_MESSAGE_COLOR, MAP_FLAG_MESSAGE_COLOR, False, True, False)

        End If

        Exit Sub
MapFlags_Click_Err:
116     Call RegistrarError(Err.Number, Err.Description, "FrmMain.MapFlags_Click", Erl)

118     Resume Next

End Sub

Private Sub MiniMap_Bloqueos_Click()

        On Error GoTo MiniMap_Bloqueos_Click_Err

100     MiniMap_Bloqueos.Checked = (MiniMap_Bloqueos.Checked = False)
102     MMiniMap_Bloqueos = Not MMiniMap_Bloqueos
104     Call DibujarMiniMapa
        Exit Sub
MiniMap_Bloqueos_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.MiniMap_Bloqueos_Click", Erl)

108     Resume Next

End Sub

Private Sub MiniMap_ndemapa_Click()

        On Error GoTo MiniMap_ndemapa_Click_Err

100     MiniMap_ndemapa.Checked = (MiniMap_ndemapa.Checked = False)
102     MMiniMap_Nombre = Not MMiniMap_Nombre
104     Call DibujarMiniMapa
        Exit Sub
MiniMap_ndemapa_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.MiniMap_ndemapa_Click", Erl)

108     Resume Next

End Sub

Private Sub MiniMap_Npcs_Click()

        On Error GoTo MiniMap_Npcs_Click_Err

100     MiniMap_Npcs.Checked = (MiniMap_Npcs.Checked = False)
102     MMiniMap_Npcs = Not MMiniMap_Npcs
104     Call DibujarMiniMapa
        Exit Sub
MiniMap_Npcs_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.MiniMap_Npcs_Click", Erl)

108     Resume Next

End Sub

Private Sub MiniMap_objetos_Click()

        On Error GoTo MiniMap_objetos_Click_Err

100     MiniMap_objetos.Checked = (MiniMap_objetos.Checked = False)
102     MMiniMap_objetos = Not MMiniMap_objetos
104     Call DibujarMiniMapa
        Exit Sub
MiniMap_objetos_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.MiniMap_objetos_Click", Erl)

108     Resume Next

End Sub

Private Sub MiniMap_particulas_Click()

        On Error GoTo MiniMap_particulas_Click_Err

100     MiniMap_particulas.Checked = (MiniMap_particulas.Checked = False)
102     MMiniMap_particulas = Not MMiniMap_particulas
104     Call DibujarMiniMapa
        Exit Sub
MiniMap_particulas_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.MiniMap_particulas_Click", Erl)

108     Resume Next

End Sub

Private Sub mnuAbrirMapaLong_Click()
100     Dialog.CancelError = True

        On Error GoTo ErrHandler

102     FormatoIAO = False
104     If Not DeseaGuardarMapa(Dialog.FileName) Then Exit Sub
106     ObtenerNombreArchivo False

108     If Len(Dialog.filename) < 3 Then Exit Sub
110     If WalkMode = True Then
112         Call modGeneral.ToggleWalkMode

        End If

114     Call modMapIO.NuevoMapa
116     modMapIO.AbrirMapa Dialog.filename
118     DoEvents
120     mnuReAbrirMapa.Enabled = True
122     EngineRun = True
        Exit Sub
ErrHandler:

End Sub

Private Sub mnuActualizarIndices_Click()

        On Error GoTo mnuActualizarIndices_Click_Err

100     frmActualizarIndices.Show , Me
        Exit Sub
mnuActualizarIndices_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuActualizarIndices_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuEditarIndices_Click()
100     Shell "C:\WINDOWS\System32\notepad.exe " & App.Path & "\..\Recursos\init\indices.ini", vbNormalFocus

End Sub

Private Sub mnuExportarIndiceSQLite_Click()

        On Error GoTo mnuExportarIndiceSQLite_Click_Err

If MsgBox("Se va a generar el indice SQLite de todos los mapas de la carpeta actual." & vbCrLf & _
                  "El editor cargara los mapas uno por uno y al finalizar intentara restaurar el mapa actual.", _
                  vbInformation + vbOKCancel, "Indice SQLite de mapas") = vbCancel Then Exit Sub

Call modMapSQLiteIndex.ExportarIndiceSQLite
        Exit Sub

mnuExportarIndiceSQLite_Click_Err:
Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuExportarIndiceSQLite_Click", Erl)
Resume Next

End Sub



Private Sub niebla_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

        On Error GoTo niebla_MouseUp_Err

100     If nieblaV = 0 Then
102         nieblaV = 1
104         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Niebla en mapa activada.", 255, 255, 255, False, True, False)
        Else
106         nieblaV = 0
108         Call AddtoRichTextBox(FrmMain.RichTextBox1, "Niebla en mapa desactivada.", 255, 255, 255, False, True, False)

        End If

110     MapInfo.Changed = 1
        Exit Sub
niebla_MouseUp_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.niebla_MouseUp", Erl)

114     Resume Next

End Sub

Private Sub cInsertarFunc_Click(index As Integer)

        On Error GoTo cInsertarFunc_Click_Err
100     If cInsertarFunc(index).value = True Then
102         cQuitarFunc(index).Enabled = False

106         If Index <> OBJ_FUNC_INDEX And Index <> NPC_FUNC_INDEX Then cCantFunc(Index).Enabled = False
108         Call modPaneles.EstSelectPanel((index) + 3, True)
        Else
110         cQuitarFunc(index).Enabled = True

114         If Index <> OBJ_FUNC_INDEX And Index <> NPC_FUNC_INDEX Then cCantFunc(Index).Enabled = True
116         Call modPaneles.EstSelectPanel((index) + 3, False)

        End If

        Exit Sub
cInsertarFunc_Click_Err:
118     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cInsertarFunc_Click", Erl)

120     Resume Next

End Sub

Private Sub cMoverNpc_Click()

        On Error GoTo cMoverNpc_Click_Err

100     If cMoverNpc.Value = True Then
102         cInsertarFunc(NPC_FUNC_INDEX).Enabled = False
104         cQuitarFunc(NPC_FUNC_INDEX).Enabled = False
106         StatTxt.Text = "Mover NPC: hace clic en un NPC del mapa para levantarlo."
        Else
108         Call CancelNpcMove
110         cInsertarFunc(NPC_FUNC_INDEX).Enabled = True
112         cQuitarFunc(NPC_FUNC_INDEX).Enabled = True
        End If

        Exit Sub
cMoverNpc_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cMoverNpc_Click", Erl)

116     Resume Next

End Sub

Private Sub cInsertarTrans_Click()

        On Error GoTo cInsertarTrans_Click_Err
100     If cInsertarTrans.value = True Then
102         cQuitarTrans.Enabled = False
104         Call modPaneles.EstSelectPanel(1, True)
        Else
106         cQuitarTrans.Enabled = True
108         Call modPaneles.EstSelectPanel(1, False)

        End If

        Exit Sub
cInsertarTrans_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cInsertarTrans_Click", Erl)

112     Resume Next

End Sub

Private Sub cInsertarTrigger_Click()

        On Error GoTo cInsertarTrigger_Click_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
100     If cInsertarTrigger.value = True Then
102         cQuitarTrigger.Enabled = False
104         Call modPaneles.EstSelectPanel(6, True)
        Else
106         cQuitarTrigger.Enabled = True
108         Call modPaneles.EstSelectPanel(6, False)

        End If

        Exit Sub
cInsertarTrigger_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cInsertarTrigger_Click", Erl)

112     Resume Next

End Sub

Public Sub cmdInformacionDelMapa_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo cmdInformacionDelMapa_Click_Err

100     UserMap = Label16.Caption
102     Call CargarZonas

104     If SeleccionIX > 0 And NumZonas > 0 Then
106         AgregarZona = 3
108         frmMapInfo.txtIrZona.Text = NumZonas + 1
110         frmMapInfo.tZX1.Text = SeleccionIX
112         frmMapInfo.tZX2.Text = SeleccionFX
114         frmMapInfo.tZY1.Text = SeleccionIY
116         frmMapInfo.tZY2.Text = SeleccionFY

        End If

118     frmMapInfo.Show
120     frmMapInfo.visible = True
122     MapaActual = FrmMain.Label16.Caption
        'Call frmMapInfo.cmdIraZona_Click
        Exit Sub
cmdInformacionDelMapa_Click_Err:
124     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cmdInformacionDelMapa_Click", Erl)

126     Resume Next

End Sub

Private Sub cmdQuitarFunciones_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo cmdQuitarFunciones_Click_Err

100     Call mnuQuitarFunciones_Click
        Exit Sub
cmdQuitarFunciones_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cmdQuitarFunciones_Click", Erl)

104     Resume Next

End Sub

Private Sub Command1_Click()

        'Timer1.Enabled = True
        On Error Resume Next

        Dim folder As String

100     If shlShell Is Nothing Then
102         Set shlShell = New Shell32.Shell

        End If

104     Set shlFolder = shlShell.BrowseForFolder(Me.hWnd, "Seleccione la carpeta de los mapas a convertir", 1)

106     If shlFolder Is Nothing Then Exit Sub
108     FormatoIAO = True

        Dim Mapa As Long

110     For Mapa = 0 To shlFolder.Items.Count - 1
112         Call modMapIO.NuevoMapa
114         Call Load_Map_Data_CSM_Fast_ConBloqueosViejos(shlFolder.Self.Path & "\" & shlFolder.Items.Item(Mapa))
116         Call Save_Map_Data(App.Path & "\Mapas Convertidos\" & shlFolder.Items.Item(Mapa))
        Next
118     Set shlFolder = Nothing

End Sub

Private Sub Command3_Click()

        On Error GoTo Command3_Click_Err

100     Label1.Caption = MapData(90, 50).TileExit.Map ' & " Derecha" 'Derecha
102     Label2.Caption = MapData(11, 50).TileExit.Map ' & " Izquierda" 'Izquierda
104     Label3.Caption = MapData(50, 10).TileExit.Map '& " arriba" 'arriba
106     Label4.Caption = MapData(50, 91).TileExit.Map ' & " Abajo" 'Abajo
        Exit Sub
Command3_Click_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Command3_Click", Erl)

110     Resume Next

End Sub

Private Sub cUnionManual_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo cUnionManual_Click_Err

100     cInsertarTrans.value = (cUnionManual.value = True)
102     Call cInsertarTrans_Click
        Exit Sub
cUnionManual_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cUnionManual_Click", Erl)

106     Resume Next

End Sub

Private Sub cverTriggers_Click()
        On Error GoTo cverTriggers_Click_Err

100     mnuVerTriggers.Checked = cVerTriggers.value
        Exit Sub
cverTriggers_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cverTriggers_Click", Erl)

104     Resume Next

End Sub

Private Sub cNumFunc_KeyPress(index As Integer, KeyAscii As Integer)
        On Error GoTo cNumFunc_KeyPress_Err

100     If KeyAscii = 13 Then

            Dim Cont As String

102         Cont = FrmMain.cNumFunc(index).Text
104         Call cNumFunc_LostFocus(index)

106         If Cont <> FrmMain.cNumFunc(index).Text Then Exit Sub
108         If FrmMain.cNumFunc(index).ListCount > 5 Then
110             FrmMain.cNumFunc(index).RemoveItem 0

            End If

112         FrmMain.cNumFunc(index).AddItem FrmMain.cNumFunc(index).Text
            Exit Sub
114     ElseIf KeyAscii = 8 Then
116     ElseIf IsNumeric(Chr(KeyAscii)) = False Then
118         KeyAscii = 0
            Exit Sub

        End If

        Exit Sub
cNumFunc_KeyPress_Err:
120     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cNumFunc_KeyPress", Erl)

122     Resume Next

End Sub

Private Sub cNumFunc_KeyUp(index As Integer, KeyCode As Integer, Shift As Integer)
        On Error GoTo cNumFunc_KeyUp_Err

99      If Index = OBJ_FUNC_INDEX Then Call FilterObjectsByNumber(cNumFunc(Index).Text)

100     If cNumFunc(index).Text = vbNullString Then
102         FrmMain.cNumFunc(index).Text = IIf(index = 1, 500, 1)

        End If

        Exit Sub
cNumFunc_KeyUp_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cNumFunc_KeyUp", Erl)

106     Resume Next

End Sub

Private Sub cNumFunc_LostFocus(index As Integer)
        On Error GoTo cNumFunc_LostFocus_Err

100     If index = 0 Then
102         If FrmMain.cNumFunc(index).Text > 499 Or FrmMain.cNumFunc(index).Text < 1 Then
104             FrmMain.cNumFunc(index).Text = 1

            End If

106     ElseIf index = 1 Then

108         If FrmMain.cNumFunc(index).Text < 500 Or FrmMain.cNumFunc(index).Text > 32000 Then
110             FrmMain.cNumFunc(index).Text = 500

            End If

112     ElseIf index = 2 Then

114         If FrmMain.cNumFunc(index).Text < 1 Or FrmMain.cNumFunc(index).Text > 32000 Then
116             FrmMain.cNumFunc(index).Text = 1

            End If

        End If

        Exit Sub
cNumFunc_LostFocus_Err:
118     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cNumFunc_LostFocus", Erl)

120     Resume Next

End Sub

Private Sub ClearObjectNameFilter()

        On Error GoTo ClearObjectNameFilter_Err

100     If LenB(cFiltro(OBJ_LIST_INDEX).Text) = 0 Then Exit Sub
102     suppressObjectFilterChange = True
104     cFiltro(OBJ_LIST_INDEX).Text = vbNullString
106     suppressObjectFilterChange = False

        Exit Sub
ClearObjectNameFilter_Err:
108     suppressObjectFilterChange = False
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ClearObjectNameFilter", Erl)

112     Resume Next

End Sub

Private Sub FilterObjectsByNumber(ByVal numberText As String)

        On Error GoTo FilterObjectsByNumber_Err

100     Call ClearObjectNameFilter

102     If LenB(Trim$(numberText)) = 0 Or Not IsNumeric(numberText) Then
104         Call FillFilteredList(OBJ_LIST_INDEX, vbNullString)
        Else
106         Call FillFilteredList(OBJ_LIST_INDEX, "#" & Trim$(numberText))
        End If

        Exit Sub
FilterObjectsByNumber_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.FilterObjectsByNumber", Erl)

110     Resume Next

End Sub

Private Sub cInsertarBloqueo_Click()
        On Error GoTo cInsertarBloqueo_Click_Err

100     cInsertarBloqueo.Tag = vbNullString

102     If cInsertarBloqueo.value = True Then
104         cQuitarBloqueo.Enabled = False
106         Call modPaneles.EstSelectPanel(2, True)
        Else
108         cQuitarBloqueo.Enabled = True
110         Call modPaneles.EstSelectPanel(2, False)

        End If

        Exit Sub
cInsertarBloqueo_Click_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cInsertarBloqueo_Click", Erl)

114     Resume Next

End Sub

Private Sub cQuitarBloqueo_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo cQuitarBloqueo_Click_Err

100     cInsertarBloqueo.Tag = vbNullString

102     If cQuitarBloqueo.value = True Then
104         cInsertarBloqueo.Enabled = False
106         Call modPaneles.EstSelectPanel(2, True)
        Else
108         cInsertarBloqueo.Enabled = True
110         Call modPaneles.EstSelectPanel(2, False)

        End If

        Exit Sub
cQuitarBloqueo_Click_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cQuitarBloqueo_Click", Erl)

114     Resume Next

End Sub

Private Sub cQuitarEnEstaCapa_Click()

        On Error GoTo cQuitarEnEstaCapa_Click_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
100     If cQuitarEnEstaCapa.value = True Then
102         lListado(0).Enabled = False
104         cFiltro(0).Enabled = False
106         cGrh.Enabled = False
108         cSeleccionarSuperficie.Enabled = False
110         cQuitarEnTodasLasCapas.Enabled = False
112         Call modPaneles.EstSelectPanel(0, True)
        Else
114         lListado(0).Enabled = True
116         cFiltro(0).Enabled = True
118         cGrh.Enabled = True
120         cSeleccionarSuperficie.Enabled = True
122         cQuitarEnTodasLasCapas.Enabled = True
124         Call modPaneles.EstSelectPanel(0, False)

        End If

        Exit Sub
cQuitarEnEstaCapa_Click_Err:
126     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cQuitarEnEstaCapa_Click", Erl)

128     Resume Next

End Sub

Private Sub cQuitarEnTodasLasCapas_Click()

        On Error GoTo cQuitarEnTodasLasCapas_Click_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
100     If cQuitarEnTodasLasCapas.value = True Then
102         cCapas.Enabled = False
104         lListado(0).Enabled = False
106         cFiltro(0).Enabled = False
108         cGrh.Enabled = False
110         cSeleccionarSuperficie.Enabled = False
112         cQuitarEnEstaCapa.Enabled = False
114         Call modPaneles.EstSelectPanel(0, True)
        Else
116         cCapas.Enabled = True
118         lListado(0).Enabled = True
120         cFiltro(0).Enabled = True
122         cGrh.Enabled = True
124         cSeleccionarSuperficie.Enabled = True
126         cQuitarEnEstaCapa.Enabled = True
128         Call modPaneles.EstSelectPanel(0, False)

        End If

        Exit Sub
cQuitarEnTodasLasCapas_Click_Err:
130     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cQuitarEnTodasLasCapas_Click", Erl)

132     Resume Next

End Sub

Private Sub cQuitarFunc_Click(index As Integer)
        On Error GoTo cQuitarFunc_Click_Err

100     If cQuitarFunc(index).value = True Then
102         cInsertarFunc(index).Enabled = False
106         If Index <> NPC_FUNC_INDEX Then cCantFunc(Index).Enabled = False
108         cNumFunc(index).Enabled = False
110         cFiltro((index) + 1).Enabled = False
112         lListado((index) + 1).Enabled = False
114         Call modPaneles.EstSelectPanel((index) + 3, True)
        Else
116         cInsertarFunc(index).Enabled = True
120         If Index <> NPC_FUNC_INDEX Then cCantFunc(Index).Enabled = True
122         cNumFunc(index).Enabled = True
124         cFiltro((index) + 1).Enabled = True
126         lListado((index) + 1).Enabled = True
128         Call modPaneles.EstSelectPanel((index) + 3, False)

        End If

        Exit Sub
cQuitarFunc_Click_Err:
130     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cQuitarFunc_Click", Erl)

132     Resume Next

End Sub

Private Sub cQuitarTrans_Click()

        On Error GoTo cQuitarTrans_Click_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
100     If cQuitarTrans.value = True Then
102         cInsertarTransOBJ.Enabled = False
104         cInsertarTrans.Enabled = False
106         cUnionManual.Enabled = False
108         cUnionAuto.Enabled = False
110         tTMapa.Enabled = False
112         tTX.Enabled = False
114         tTY.Enabled = False
116         mnuInsertarTransladosAdyasentes.Enabled = False
118         Call modPaneles.EstSelectPanel(1, True)
        Else
120         tTMapa.Enabled = True
122         tTX.Enabled = True
124         tTY.Enabled = True
126         cUnionAuto.Enabled = True
128         cUnionManual.Enabled = True
130         cInsertarTrans.Enabled = True
132         cInsertarTransOBJ.Enabled = True
134         mnuInsertarTransladosAdyasentes.Enabled = True
136         Call modPaneles.EstSelectPanel(1, False)

        End If

        Exit Sub
cQuitarTrans_Click_Err:
138     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cQuitarTrans_Click", Erl)

140     Resume Next

End Sub

Private Sub cQuitarTrigger_Click()

        On Error GoTo cQuitarTrigger_Click_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
100     If cQuitarTrigger.value = True Then
102         lListado(4).Enabled = False
104         cInsertarTrigger.Enabled = False
106         Call modPaneles.EstSelectPanel(6, True)
        Else
108         lListado(4).Enabled = True
110         cInsertarTrigger.Enabled = True
112         Call modPaneles.EstSelectPanel(6, False)

        End If

        Exit Sub
cQuitarTrigger_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cQuitarTrigger_Click", Erl)

116     Resume Next

End Sub

Public Sub cSeleccionarSuperficie_Click()

        On Error GoTo cSeleccionarSuperficie_Click_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
100     If cSeleccionarSuperficie.value = True Then
102         cQuitarEnTodasLasCapas.Enabled = False
104         cQuitarEnEstaCapa.Enabled = False
106         Call modPaneles.EstSelectPanel(0, True)
        Else
108         cQuitarEnTodasLasCapas.Enabled = True
110         cQuitarEnEstaCapa.Enabled = True
112         Call modPaneles.EstSelectPanel(0, False)

            'Clipboard.Clear 'ReyarB copy paste
        End If

        Exit Sub
cSeleccionarSuperficie_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cSeleccionarSuperficie_Click", Erl)

116     Resume Next

End Sub

Private Sub cUnionAuto_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        'Call MapPest_Click(4)
        On Error GoTo cUnionAuto_Click_Err

100     frmUnionAdyacente.Show
        Exit Sub
cUnionAuto_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cUnionAuto_Click", Erl)

104     Resume Next

End Sub

Private Sub Form_Click()
    'Me.SetFocus
End Sub

Private Sub Form_Load()
        On Error GoTo Form_Load_Err

100     Call FixUtf8Captions
101     Call LoadLayerCombo
        Call SetLightsVisible(mnuVerLuces.Checked)
        Call SetParticlesVisible(mnuVerParticulas.Checked)
        Call LoadHouseTemplates
102     Me.Caption = "WorldEditor DX8"
104     Me.WindowState = vbMaximized
        Exit Sub
Form_Load_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Form_Load", Erl)

108     Resume Next

End Sub

Private Sub LoadLayerCombo()

        On Error GoTo LoadLayerCombo_Err

        Dim layerNumber As Integer

100     cCapas.Clear

102     For layerNumber = 1 To MAP_LAYER_COUNT
104         Call cCapas.AddItem(CStr(layerNumber))
106     Next layerNumber

108     cCapas.ListIndex = 0
        Exit Sub
LoadLayerCombo_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.LoadLayerCombo", Erl)

112     Resume Next

End Sub

Private Sub FixUtf8Captions()

        On Error GoTo FixUtf8Captions_Err

100     Frame1.Caption = Utf8ToUnicode(Frame1.Caption)
102     Frame2.Caption = Utf8ToUnicode(Frame2.Caption)
104     cmdInformacionDelMapa.Caption = Utf8ToUnicode(cmdInformacionDelMapa.Caption)

106     mnuEdicion.Caption = Utf8ToUnicode(mnuEdicion.Caption)
108     mnuCortar.Caption = Utf8ToUnicode(mnuCortar.Caption)
110     mnuCopiar.Caption = Utf8ToUnicode(mnuCopiar.Caption)
112     mnuPegar.Caption = Utf8ToUnicode(mnuPegar.Caption)
114     mnuBloquearS.Caption = Utf8ToUnicode(mnuBloquearS.Caption)
116     mnuRealizarOperacion.Caption = Utf8ToUnicode(mnuRealizarOperacion.Caption)
118     mnuDeshacerPegado.Caption = Utf8ToUnicode(mnuDeshacerPegado.Caption)
120     mnuInfoMap.Caption = Utf8ToUnicode(mnuInfoMap.Caption)
122     mnuAutoCapturarSuperficie.Caption = Utf8ToUnicode(mnuAutoCapturarSuperficie.Caption)
124     mnuAutoCapturarTranslados.Caption = Utf8ToUnicode(mnuAutoCapturarTranslados.Caption)
126     mnuAutoGuardarMapas.Caption = Utf8ToUnicode(mnuAutoGuardarMapas.Caption)
128     mnuActualizarIndices.Caption = Utf8ToUnicode(mnuActualizarIndices.Caption)
130     abrirmapn.Caption = Utf8ToUnicode(abrirmapn.Caption)
132     MiniMap_ndemapa.Caption = Utf8ToUnicode(MiniMap_ndemapa.Caption)

        Exit Sub
FixUtf8Captions_Err:

134     Call RegistrarError(Err.Number, Err.Description, "FrmMain.FixUtf8Captions", Erl)

136     Resume Next

End Sub

Private Sub Form_Activate()

    '    ' Cdigo a ejecutar al terminar de cargar el formulario
    '    Dim Leer As New clsIniManager
    '
    '
    '    Call Leer.Initialize(IniPath & "WorldEditor.ini")
    '
    '    ' Obj de Translado
    '    UltimoMapax = (Leer.GetValue("PATH", "UltimoMapa"))
    '
    '    Dialog.FileName = UltimoMapax
    '
    '    Call modMapIO.NuevoMapa
    '    modMapIO.AbrirMapa Dialog.FileName
    '    DoEvents
    '    mnuReAbrirMapa.Enabled = True
    '    EngineRun = True
    '
    '
    '    'mnuAbrirMapa_Click
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

    'If Seleccionando Then CopiarSeleccion
End Sub

Private Sub Frame2_DragDrop(Source As Control, X As Single, Y As Single)

    Rem Estado Climatico
End Sub

Private Sub insertarLuz_Click()

        On Error GoTo insertarLuz_Click_Err

100     If insertarLuz.value = True Then
102         QuitarLuz.Enabled = False
        Else
104         QuitarLuz.Enabled = True

        End If

        Exit Sub
insertarLuz_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.insertarLuz_Click", Erl)

108     Resume Next

End Sub

Private Sub insertarParticula_Click()

        On Error GoTo insertarParticula_Click_Err

100     modEdicion.Deshacer_Add "Insertar Particula" ' Hago deshacer

102     If insertarParticula.value = True Then
104         quitarparticula.Enabled = False
        Else
106         quitarparticula.Enabled = True

        End If

        Exit Sub
insertarParticula_Click_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.insertarParticula_Click", Erl)

110     Resume Next

End Sub

Private Sub insnpcrandom_Click()

        On Error GoTo insnpcrandom_Click_Err

        Dim cantidad As Byte

100     cantidad = InputBox("Ingrese la cantidad de npcs ingresamos")
        Exit Sub
insnpcrandom_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.insnpcrandom_Click", Erl)

104     Resume Next

End Sub

Private Sub lListado_Click(index As Integer)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 29/05/06
        '*************************************************
        On Error GoTo lListado_Click_Err

100     If HotKeysAllow = False Then
102         lListado(index).Tag = lListado(index).ListIndex

104         Select Case index

                Case 0
106                 cGrh.Text = DameGrhIndex(ReadField(2, lListado(index).Text, Asc("#")))

108                 If SupData(ReadField(2, lListado(index).Text, Asc("#"))).Capa <> 0 Then
110                     If LenB(ReadField(2, lListado(index).Text, Asc("#"))) = 0 Then cCapas.Tag = cCapas.Text
112                     cCapas.Text = SupData(ReadField(2, lListado(index).Text, Asc("#"))).Capa
                    Else

114                     If LenB(cCapas.Tag) <> 0 Then
116                         cCapas.Text = cCapas.Tag
118                         cCapas.Tag = vbNullString

                        End If

                    End If

                    'If SupData(ReadField(2, lListado(index).Text, Asc("#"))).Block = True Then
                    '   If LenB(cInsertarBloqueo.Tag) = 0 Then cInsertarBloqueo.Tag = IIf(cInsertarBloqueo.value = True, 1, 0)
                    '    cInsertarBloqueo.value = True
                    '   Call cInsertarBloqueo_Click
                    ' Else
                    '    If LenB(cInsertarBloqueo.Tag) <> 0 Then
                    '        cInsertarBloqueo.value = IIf(Val(cInsertarBloqueo.Tag) = 1, True, False)
                    '       cInsertarBloqueo.Tag = vbNullString
                    '       Call cInsertarBloqueo_Click
                    '   End If
                    'End If
120                 Call fPreviewGrh(cGrh.Text)

122             Case 1
124                 cNumFunc(0).Text = ReadField(2, lListado(index).Text, Asc("#"))
126                 Call Grh_Render_To_Hdc(Picture1, BodyData(NpcData(cNumFunc(0).Text).body).Walk(3).grhindex, 0, 0, False)

128             Case 2
130                 cNumFunc(1).Text = ReadField(2, lListado(index).Text, Asc("#"))
132                 Call Grh_Render_To_Hdc(Picture1, ObjData(cNumFunc(2).Text).grhindex, 0, 0, False)

134             Case 3
136                 cNumFunc(2).Text = ReadField(2, lListado(index).Text, Asc("#"))
138                 Call Grh_Render_To_Hdc(Picture1, ObjData(cNumFunc(2).Text).grhindex, 0, 0, False)

140             Case 4
142                 TriggerBox = FrmMain.lListado(4).ListIndex

            End Select

        Else

            Rem lListado(index).ListIndex = lListado(index).Tag
        End If

144     Call modPaneles.VistaPreviaDeSup
        Exit Sub
lListado_Click_Err:
146     Call RegistrarError(Err.Number, Err.Description, "FrmMain.lListado_Click", Erl)

148     Resume Next

End Sub

Private Sub lListado_MouseDown(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

        On Error GoTo lListado_MouseDown_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 29/05/06
        '*************************************************
100     If index = 3 And Button = 2 Then
102         If lListado(3).ListIndex > -1 Then Me.PopupMenu mnuObjSc
        End If

104     If index = 0 And Button = 2 Then
106         If lListado(0).ListIndex > -1 Then
108             frmEditarSuperficie.CargarSuperficie Val(ReadField(2, lListado(0).Text, Asc("#")))
110             frmEditarSuperficie.Show vbModal, Me
            End If
        End If

        Exit Sub
lListado_MouseDown_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.lListado_MouseDown", Erl)

114     Resume Next

End Sub



Private Sub lListado_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 22/05/06
        '*************************************************
        On Error GoTo lListado_MouseMove_Err

100     HotKeysAllow = False
        Exit Sub
lListado_MouseMove_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.lListado_MouseMove", Erl)

104     Resume Next

End Sub

Private Sub LuzColor_Click()

        On Error GoTo LuzColor_Click_Err

100     ColorLuz.Text = Selected_Color(CLng(Val(ColorLuz.Text)))
101     Call UpdateLightColorPreview(CLng(Val(ColorLuz.Text)))
        Exit Sub
LuzColor_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.LuzColor_Click", Erl)

104     Resume Next

End Sub

Public Sub NextMap()
100     Call MapPest_Click(5)

End Sub

Private Sub MapPest_Click(index As Integer)

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo MapPest_Click_Err

100     If index = 5 And Timer4.Enabled = True Then

            Dim e    As Byte

            Dim arch As String

102         e = 2
104         arch = App.Path & "\..\Recursos\MiniMap\translados.ini"

106         If MapData(50, 91).TileExit.Map = 0 Then
108             e = 2
110             Call WriteVar(arch, MapPest(4).Caption, "Abajo", CLng(MapData(50 + e, 91).TileExit.Map))
            Else
112             Call WriteVar(arch, MapPest(4).Caption, "Abajo", CLng(MapData(50, 91).TileExit.Map))

            End If

114         If MapData(50, 10).TileExit.Map = 0 Then
116             Call WriteVar(arch, MapPest(4).Caption, "Arriba", CLng(MapData(50 + e, 10).TileExit.Map))
            Else
118             Call WriteVar(arch, MapPest(4).Caption, "Arriba", CLng(MapData(50, 10).TileExit.Map))

            End If

120         If CLng(MapData(13, 50).TileExit.Map) = 0 Then
122             Call WriteVar(arch, MapPest(4).Caption, "Izquierda", CLng(MapData(13, 50 + e).TileExit.Map))
            Else
124             Call WriteVar(arch, MapPest(4).Caption, "Izquierda", CLng(MapData(13, 50).TileExit.Map))

            End If

126         If CLng(MapData(88, 50).TileExit.Map) = 0 Then
128             Call WriteVar(arch, MapPest(4).Caption, "Derecha", CLng(MapData(88, 50 + e).TileExit.Map))
            Else
130             Call WriteVar(arch, MapPest(4).Caption, "Derecha", CLng(MapData(88, 50).TileExit.Map))

            End If

132         SavePicture MiniMapas2.image, App.Path & "\recursos\minimapas\" & MapPest(4).Caption & ".png"

134         If MapPest(5).visible = False Then
136             Timer4.Enabled = False
138             Call AddtoRichTextBox(FrmMain.RichTextBox1, "Generacion de minimapas finalizada.", 255, 255, 255, False, True, False)
                Exit Sub

            End If

        End If

        Dim Mapa As Integer

        ' Preguntar antes de tocar nada del mapa actual
139     If Not ConfirmSaveCurrentMap(PATH_Save & FrmMain.MapPest(4).Caption) Then Exit Sub

140     Mapa = index + NumMap_Save - 4
142     MapaActual = Mapa
144     Call cmdNombreAuto_Click
146     Form3.Label5.Caption = MapaActual
148     Label16.Caption = MapaActual

156     Dialog.filename = PATH_Save & NameMap_Save & Mapa & ".csm"

158     If FileExist(Dialog.filename, vbArchive) = False Then Exit Sub
160     Call modMapIO.NuevoMapa
162     DoEvents
164     modMapIO.AbrirMapa Dialog.filename
166     EngineRun = True
        Exit Sub
        Exit Sub
ErrHandler:
168     MsgBox Err.Description
        Exit Sub
MapPest_Click_Err:
170     Call RegistrarError(Err.Number, Err.Description, "FrmMain.MapPest_Click", Erl)

172     Resume Next

End Sub

Private Sub MiniMap_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

        On Error GoTo MiniMap_MouseDown_Err

100     UserPos.X = CByte(X)
102     UserPos.Y = CByte(Y)
104     bRefreshRadar = True
        Exit Sub
MiniMap_MouseDown_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.MiniMap_MouseDown", Erl)

108     Resume Next

End Sub

Private Sub minimapSave_Click()

        On Error GoTo minimapSave_Click_Err

100     SavePicture MiniMapas2.image, App.Path & "\recursos\minimapas\" & MapPest(4).Caption & ".png"
        Exit Sub
minimapSave_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.minimapSave_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuAbrirMapa_Click()
100     Dialog.CancelError = True

        On Error GoTo ErrHandler

102     If Not DeseaGuardarMapa(Dialog.FileName) Then Exit Sub
104     ObtenerNombreArchivo False

106     If Len(Dialog.filename) < 3 Then Exit Sub
108     If WalkMode = True Then
110         Call modGeneral.ToggleWalkMode

        End If

112     Call modMapIO.NuevoMapa
114     modMapIO.AbrirMapa Dialog.filename
116     DoEvents
118     mnuReAbrirMapa.Enabled = True
120     EngineRun = True
        Exit Sub
ErrHandler:

End Sub

Private Sub mnuacercade_Click()
        On Error GoTo mnuacercade_Click_Err

100     frmAbout.Show
        Exit Sub
mnuacercade_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuacercade_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuAutoCapturarTranslados_Click()
        On Error GoTo mnuAutoCapturarTranslados_Click_Err

100     mnuAutoCapturarTranslados.Checked = (mnuAutoCapturarTranslados.Checked = False)
        Exit Sub
mnuAutoCapturarTranslados_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuAutoCapturarTranslados_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuAutoCapturarSuperficie_Click()
        On Error GoTo mnuAutoCapturarSuperficie_Click_Err

100     mnuAutoCapturarSuperficie.Checked = (mnuAutoCapturarSuperficie.Checked = False)
        Exit Sub
mnuAutoCapturarSuperficie_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuAutoCapturarSuperficie_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuAutoCompletarSuperficies_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuAutoCompletarSuperficies_Click_Err

100     mnuAutoCompletarSuperficies.Checked = (mnuAutoCompletarSuperficies.Checked = False)

102     If mnuAutoCompletarSuperficies.Checked = False Then
104         FrmMain.LvBOpcion(18).Caption = "Grh Normal"
        Else
106         FrmMain.LvBOpcion(18).Caption = "AutoCompletar"

        End If

        Exit Sub
mnuAutoCompletarSuperficies_Click_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuAutoCompletarSuperficies_Click", Erl)

110     Resume Next

End Sub

Private Sub mnuAutoGuardarMapas_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuAutoGuardarMapas_Click_Err

100     frmAutoGuardarMapa.Show
        Exit Sub
mnuAutoGuardarMapas_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuAutoGuardarMapas_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuAutoQuitarFunciones_Click()
        On Error GoTo mnuAutoQuitarFunciones_Click_Err

100     mnuAutoQuitarFunciones.Checked = (mnuAutoQuitarFunciones.Checked = False)
        Exit Sub
mnuAutoQuitarFunciones_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuAutoQuitarFunciones_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuBloquear_Click()
        On Error GoTo mnuBloquear_Click_Err

        Dim i As Byte

100     For i = 0 To LAST_PANEL_INDEX

102         If i <> 2 Then
104             FrmMain.SelectPanel(i).value = False
106             Call VerFuncion(i, False)

            End If

        Next
108     modPaneles.VerFuncion 2, True
        Exit Sub
mnuBloquear_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuBloquear_Click", Erl)

112     Resume Next

End Sub

Private Sub mnuBloquearBordes_Click()
        On Error GoTo mnuBloquearBordes_Click_Err

100     Call modEdicion.Bloquear_Bordes
        Exit Sub
mnuBloquearBordes_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuBloquearBordes_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuBloquearMapa_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuBloquearMapa_Click_Err

100     Call modEdicion.Bloqueo_Todo(&HF)
        Exit Sub
mnuBloquearMapa_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuBloquearMapa_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuBloquearS_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 01/11/08
        '*************************************************
        On Error GoTo mnuBloquearS_Click_Err

100     Call modEdicion.Deshacer_Add("Bloquear Seleccin")
102     Call BlockearSeleccion
        Exit Sub
mnuBloquearS_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuBloquearS_Click", Erl)

106     Resume Next

End Sub

Private Sub mnuConfigAvanzada_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuConfigAvanzada_Click_Err

100     frmConfigSup.Show
        Exit Sub
mnuConfigAvanzada_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuConfigAvanzada_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuConfigObjTrans_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 29/05/06
        '*************************************************
        On Error GoTo mnuConfigObjTrans_Click_Err

100     Cfg_TrOBJ = cNumFunc(2).Text
        Exit Sub
mnuConfigObjTrans_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuConfigObjTrans_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuCopiar_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 01/11/08
        '*************************************************
        On Error GoTo mnuCopiar_Click_Err

100     Call CopiarSeleccion
        Exit Sub
mnuCopiar_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuCopiar_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuCortar_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 01/11/08
        '*************************************************
        On Error GoTo mnuCortar_Click_Err

100     Call modEdicion.Deshacer_Add("Cortar Seleccin")
102     Call CortarSeleccion
        Exit Sub
mnuCortar_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuCortar_Click", Erl)

106     Resume Next

End Sub

Private Sub mnuDeshacer_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 15/10/06
        '*************************************************
        On Error GoTo mnuDeshacer_Click_Err

100     Call modEdicion.Deshacer_Recover
        Exit Sub
mnuDeshacer_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuDeshacer_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuDeshacerPegado_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 01/11/08
        '*************************************************
        On Error GoTo mnuDeshacerPegado_Click_Err

100     Call modEdicion.Deshacer_Add("Deshacer Pegado de Seleccin")
102     Call DePegar
        Exit Sub
mnuDeshacerPegado_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuDeshacerPegado_Click", Erl)

106     Resume Next

End Sub

Private Sub mnuGRHaBMP_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 01/11/08
        '*************************************************
        On Error GoTo mnuGRHaBMP_Click_Err

100     frmGRHaBMP.Show
        Exit Sub
mnuGRHaBMP_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuGRHaBMP_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuGuardarcomoBMP_Click()

        '*************************************************
        'Author: Salvito
        'Last modified: 01/05/2008 - ^[GS]^
        '*************************************************
        On Error GoTo mnuGuardarcomoBMP_Click_Err

        Dim Ratio As Integer

100     Ratio = CInt(Val(InputBox("En que escala queres Renderizar? Entre 1 y 20.", "Elegi Escala", "1")))

102     If Ratio < 1 Then Ratio = 1
104     If Ratio >= 1 And Ratio <= 20 Then

        End If

        Exit Sub
mnuGuardarcomoBMP_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuGuardarcomoBMP_Click", Erl)

108     Resume Next

End Sub

Private Sub mnuGuardarcomoJPG_Click()

        '*************************************************
        'Author: Salvito
        'Last modified: 01/05/2008 - ^[GS]^
        '*************************************************
        On Error GoTo mnuGuardarcomoJPG_Click_Err

        Dim Ratio As Integer

100     Ratio = CInt(Val(InputBox("En que escala queres Renderizar? Entre 1 y 20.", "Elegi Escala", "1")))

102     If Ratio < 1 Then Ratio = 1
104     If Ratio >= 1 And Ratio <= 20 Then

        End If

        Exit Sub
mnuGuardarcomoJPG_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuGuardarcomoJPG_Click", Erl)

108     Resume Next

End Sub

Public Sub mnuGuardarMapa_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuGuardarMapa_Click_Err

100     Call modEdicion.Bloquear_Bordes
102     SavePicture MiniMapas2.image, App.Path & "\recursos\minimapas\" & MapPest(4).Caption & ".png"
104     Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
        Exit Sub
mnuGuardarMapa_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuGuardarMapa_Click", Erl)

108     Resume Next

End Sub

Private Sub mnuGuardarMapaComo_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuGuardarMapaComo_Click_Err

100     modMapIO.GuardarMapa
        Exit Sub
mnuGuardarMapaComo_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuGuardarMapaComo_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuGuardarUltimaConfig_Click()

    '*************************************************
    'Author: ^[GS]^
    'Last modified: 23/05/06
    '*************************************************
    Rem mnuGuardarUltimaConfig.Checked = (mnuGuardarUltimaConfig.Checked = False)
End Sub

Private Sub mnuInfoMap_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuInfoMap_Click_Err

100     frmMapInfo.Show
102     frmMapInfo.visible = True
        Exit Sub
mnuInfoMap_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuInfoMap_Click", Erl)

106     Resume Next

End Sub

Private Sub mnuInformes_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuInformes_Click_Err

100     frmInformes.Show
        Exit Sub
mnuInformes_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuInformes_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuInsertarSuperficieAlAzar_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuInsertarSuperficieAlAzar_Click_Err

100     Call modEdicion.Superficie_Azar
        Exit Sub
mnuInsertarSuperficieAlAzar_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuInsertarSuperficieAlAzar_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuInsertarSuperficieEnBordes_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuInsertarSuperficieEnBordes_Click_Err

100     Call modEdicion.Superficie_Bordes
        Exit Sub
mnuInsertarSuperficieEnBordes_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuInsertarSuperficieEnBordes_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuInsertarSuperficieEnTodo_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuInsertarSuperficieEnTodo_Click_Err

100     Call modEdicion.Superficie_Todo
        Exit Sub
mnuInsertarSuperficieEnTodo_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuInsertarSuperficieEnTodo_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuInsertarTransladosAdyasentes_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuInsertarTransladosAdyasentes_Click_Err

100     frmUnionAdyacente.Show
        Exit Sub
mnuInsertarTransladosAdyasentes_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuInsertarTransladosAdyasentes_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuManual_Click()

        On Error GoTo mnuManual_Click_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 24/11/08
        '*************************************************
100     If LenB(Dir(App.Path & "\manual\index.html", vbArchive)) <> 0 Then
102         Call Shell("explorer " & App.Path & "\manual\index.html")
104         DoEvents

        End If

        Exit Sub
mnuManual_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuManual_Click", Erl)

108     Resume Next

End Sub

Private Sub mnuModoCaminata_Click()

        On Error GoTo mnuModoCaminata_Click_Err

100     ToggleWalkMode
        Exit Sub
mnuModoCaminata_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuModoCaminata_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuNPCs_Click()
        On Error GoTo mnuNPCs_Click_Err

        Dim i As Byte

100     For i = 0 To LAST_PANEL_INDEX

102         If i <> 3 Then
104             FrmMain.SelectPanel(i).value = False
106             Call VerFuncion(i, False)

            End If

        Next
108     modPaneles.VerFuncion 3, True
        Exit Sub
mnuNPCs_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuNPCs_Click", Erl)

112     Resume Next

End Sub

'Private Sub mnuNPCsHostiles_Click()
'Dim i As Byte
'For i = 0 To 6
'    If i <> 4 Then
'        frmMain.SelectPanel(i).value = False
'        Call VerFuncion(i, False)
'    End If
'Next
'modPaneles.VerFuncion 4, True
'End Sub

Private Sub mnuNuevoMapa_Click()
        On Error GoTo mnuNuevoMapa_Click_Err

        Dim loopc As Integer

100     If Not DeseaGuardarMapa(Dialog.FileName) Then Exit Sub

102     For loopc = 0 To FrmMain.MapPest.Count
104         FrmMain.MapPest(loopc).visible = False
        Next
106     FrmMain.Dialog.filename = Empty

108     If WalkMode = True Then
110         Call modGeneral.ToggleWalkMode

        End If

112     Call modMapIO.NuevoMapa
114     Call cmdInformacionDelMapa_Click
        Exit Sub
mnuNuevoMapa_Click_Err:
116     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuNuevoMapa_Click", Erl)

118     Resume Next

End Sub

Private Sub mnuObjetos_Click()

        On Error GoTo mnuObjetos_Click_Err

        Dim i As Byte

100     For i = 0 To LAST_PANEL_INDEX

102         If i <> 5 Then
104             FrmMain.SelectPanel(i).value = False
106             Call VerFuncion(i, False)

            End If

        Next
108     modPaneles.VerFuncion 5, True
        Exit Sub
mnuObjetos_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuObjetos_Click", Erl)

112     Resume Next

End Sub

Private Sub mnuOptimizar_Click()
        On Error GoTo mnuOptimizar_Click_Err

100     frmOptimizar.Show
        Exit Sub
mnuOptimizar_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuOptimizar_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuPegar_Click()
        On Error GoTo mnuPegar_Click_Err

100     Call BeginPasteMode
        Exit Sub
mnuPegar_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuPegar_Click", Erl)

112     Resume Next

End Sub

Private Sub mnuQBloquear_Click()
        On Error GoTo mnuQBloquear_Click_Err

100     modPaneles.VerFuncion 2, False
        Exit Sub
mnuQBloquear_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQBloquear_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQNPCs_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuQNPCs_Click_Err

100     modPaneles.VerFuncion 3, False
        Exit Sub
mnuQNPCs_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQNPCs_Click", Erl)

104     Resume Next

End Sub

'Private Sub mnuQNPCsHostiles_Click()
'*************************************************
'Author: ^[GS]^
'Last modified: 20/05/06
'*************************************************
'modPaneles.VerFuncion 4, False
'End Sub
Private Sub mnuQObjetos_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuQObjetos_Click_Err

100     modPaneles.VerFuncion 5, False
        Exit Sub
mnuQObjetos_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQObjetos_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQSuperficie_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuQSuperficie_Click_Err

100     modPaneles.VerFuncion 0, False
        Exit Sub
mnuQSuperficie_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQSuperficie_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQTranslados_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuQTranslados_Click_Err

100     modPaneles.VerFuncion 1, False
        Exit Sub
mnuQTranslados_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQTranslados_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQTriggers_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuQTriggers_Click_Err

100     modPaneles.VerFuncion 6, False
        Exit Sub
mnuQTriggers_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQTriggers_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQuitarBloqueos_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuQuitarBloqueos_Click_Err

100     Call modEdicion.Bloqueo_Todo(0)
        Exit Sub
mnuQuitarBloqueos_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQuitarBloqueos_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQuitarFunciones_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuQuitarFunciones_Click_Err

        ' Superficies
100     cSeleccionarSuperficie.value = False
102     Call cSeleccionarSuperficie_Click
104     cQuitarEnEstaCapa.value = False
106     Call cQuitarEnEstaCapa_Click
108     cQuitarEnTodasLasCapas.value = False
110     Call cQuitarEnTodasLasCapas_Click
        ' Translados
112     cQuitarTrans.value = False
114     Call cQuitarTrans_Click
116     cInsertarTrans.value = False
118     Call cInsertarTrans_Click
        ' Bloqueos
120     cQuitarBloqueo.value = False
122     Call cQuitarBloqueo_Click
124     cInsertarBloqueo.value = False
126     Call cInsertarBloqueo_Click
        ' Otras funciones
128     cInsertarFunc(0).value = False
130     Call cInsertarFunc_Click(0)
132     cInsertarFunc(1).value = False
134     Call cInsertarFunc_Click(1)
136     cInsertarFunc(2).value = False
138     Call cInsertarFunc_Click(2)
140     cQuitarFunc(0).value = False
142     Call cQuitarFunc_Click(0)
144     cQuitarFunc(1).value = False
146     Call cQuitarFunc_Click(1)
148     cQuitarFunc(2).value = False
150     Call cQuitarFunc_Click(2)
        ' Triggers
152     cInsertarTrigger.value = False
154     Call cInsertarTrigger_Click
156     cQuitarTrigger.value = False
158     Call cQuitarTrigger_Click
        ' particulas
160     insertarParticula.value = False
162     Call insertarParticula_Click
164     quitarparticula.value = False
166     Call quitarparticula_Click
        ' Luces
168     insertarLuz.value = False
170     Call insertarLuz_Click
172     QuitarLuz.value = False
174     Call QuitarLuz_Click
        Exit Sub
mnuQuitarFunciones_Click_Err:
176     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQuitarFunciones_Click", Erl)

178     Resume Next

End Sub

Private Sub mnuQuitarNPCs_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuQuitarNPCs_Click_Err

100     Call modEdicion.Quitar_NPCs(False)
        Exit Sub
mnuQuitarNPCs_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQuitarNPCs_Click", Erl)

104     Resume Next

End Sub

'Private Sub mnuQuitarNPCsHostiles_Click()
'*************************************************
'Author: ^[GS]^
'Last modified: 20/05/06
'*************************************************
'Call modEdicion.Quitar_NPCs(True)
'End Sub
Private Sub mnuQuitarObjetos_Click()
        On Error GoTo mnuQuitarObjetos_Click_Err

100     Call modEdicion.Quitar_Objetos
        Exit Sub
mnuQuitarObjetos_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQuitarObjetos_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQuitarSuperficieBordes_Click()
        On Error GoTo mnuQuitarSuperficieBordes_Click_Err

100     Call modEdicion.Quitar_Bordes
        Exit Sub
mnuQuitarSuperficieBordes_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQuitarSuperficieBordes_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQuitarSuperficieDeCapa_Click()
        On Error GoTo mnuQuitarSuperficieDeCapa_Click_Err

100     Call modEdicion.Quitar_Capa(cCapas.Text)
        Exit Sub
mnuQuitarSuperficieDeCapa_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQuitarSuperficieDeCapa_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQuitarTODO_Click()

        On Error GoTo mnuQuitarTODO_Click_Err

100     Call modEdicion.Borrar_Mapa
        Exit Sub
mnuQuitarTODO_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQuitarTODO_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQuitarTranslados_Click()

        On Error GoTo mnuQuitarTranslados_Click_Err

100     Call modEdicion.Quitar_Translados
        Exit Sub
mnuQuitarTranslados_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQuitarTranslados_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuQuitarTriggers_Click()

        On Error GoTo mnuQuitarTriggers_Click_Err

100     Call modEdicion.Quitar_Triggers
        Exit Sub
mnuQuitarTriggers_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuQuitarTriggers_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuReAbrirMapa_Click()
        On Error GoTo ErrHandler

100     If FileExist(Dialog.filename, vbArchive) = False Then Exit Sub
102     If Not ConfirmSaveCurrentMap(PATH_Save & FrmMain.MapPest(4).Caption) Then Exit Sub

108     Call modMapIO.NuevoMapa
110     modMapIO.AbrirMapa Dialog.filename
112     DoEvents
114     mnuReAbrirMapa.Enabled = True
116     EngineRun = True
        Exit Sub
ErrHandler:

End Sub

Private Sub mnuRealizarOperacion_Click()
        On Error GoTo mnuRealizarOperacion_Click_Err

100     Call modEdicion.Deshacer_Add("Realizar Operacin en Seleccin")
102     mnuAutoCompletarSuperficies.Checked = False
104     Call AccionSeleccion
        Exit Sub
mnuRealizarOperacion_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuRealizarOperacion_Click", Erl)

108     Resume Next

End Sub

Private Sub mnuSalir_Click()
        On Error GoTo mnuSalir_Click_Err

100     Unload Me
        Exit Sub
mnuSalir_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuSalir_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuSuperficie_Click()
        On Error GoTo mnuSuperficie_Click_Err

        Dim i As Byte

100     For i = 0 To LAST_PANEL_INDEX

102         If i <> 0 Then
104             FrmMain.SelectPanel(i).value = False
106             Call VerFuncion(i, False)

            End If

        Next
108     modPaneles.VerFuncion 0, True
        Exit Sub
mnuSuperficie_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuSuperficie_Click", Erl)

112     Resume Next

End Sub

Private Sub mnuTranslados_Click()

        On Error GoTo mnuTranslados_Click_Err

        Dim i As Byte

100     For i = 0 To LAST_PANEL_INDEX

102         If i <> 1 Then
104             FrmMain.SelectPanel(i).value = False
106             Call VerFuncion(i, False)

            End If

        Next
108     modPaneles.VerFuncion 1, True
        Exit Sub
mnuTranslados_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuTranslados_Click", Erl)

112     Resume Next

End Sub

Private Sub mnuTriggers_Click()
        On Error GoTo mnuTriggers_Click_Err

        Dim i As Byte

100     For i = 0 To LAST_PANEL_INDEX

102         If i <> 6 Then
104             FrmMain.SelectPanel(i).value = False
106             Call VerFuncion(i, False)

            End If

        Next
108     modPaneles.VerFuncion 6, True
        Exit Sub
mnuTriggers_Click_Err:
110     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuTriggers_Click", Erl)

112     Resume Next

End Sub

Private Sub mnuUtilizarDeshacer_Click()
        On Error GoTo mnuUtilizarDeshacer_Click_Err

100     mnuUtilizarDeshacer.Checked = (mnuUtilizarDeshacer.Checked = False)
        Exit Sub
mnuUtilizarDeshacer_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuUtilizarDeshacer_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuVerAutomatico_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 20/05/06
        '*************************************************
        On Error GoTo mnuVerAutomatico_Click_Err

100     mnuVerAutomatico.Checked = (mnuVerAutomatico.Checked = False)
        Exit Sub
mnuVerAutomatico_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerAutomatico_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuVerBloqueos_Click()
        On Error GoTo mnuVerBloqueos_Click_Err
        
100     Call SetBlocksVisible(Not VerBlockeados)
        Exit Sub
mnuVerBloqueos_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerBloqueos_Click", Erl)

106     Resume Next

End Sub

Private Sub mnuVerCapa_Click(Index As Integer)

        On Error GoTo mnuVerCapa_Click_Err

100     mnuVerCapa(Index).Checked = (mnuVerCapa(Index).Checked = False)
        Exit Sub

mnuVerCapa_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerCapa_Click", Erl)
104     Resume Next

End Sub

Private Sub mnuVerGrilla_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 24/11/08
        '*************************************************
        On Error GoTo mnuVerGrilla_Click_Err

100     VerGrilla = (VerGrilla = False)
102     mnuVerGrilla.Checked = VerGrilla
        Exit Sub
mnuVerGrilla_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerGrilla_Click", Erl)

106     Resume Next

End Sub

Private Sub mnuVerLuces_Click()

        On Error GoTo mnuVerLuces_Click_Err

100     Call SetLightsVisible(Not mnuVerLuces.Checked)
        Exit Sub
mnuVerLuces_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerLuces_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuVerNPCs_Click()

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 26/05/06
        '*************************************************
        On Error GoTo mnuVerNPCs_Click_Err

100     mnuVerNPCs.Checked = (mnuVerNPCs.Checked = False)
        Exit Sub
mnuVerNPCs_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerNPCs_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuVerObjetos_Click()
        On Error GoTo mnuVerObjetos_Click_Err

100     mnuVerObjetos.Checked = (mnuVerObjetos.Checked = False)
        Exit Sub
mnuVerObjetos_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerObjetos_Click", Erl)

104     Resume Next

End Sub

Public Sub mnuVerParticulas_Click()

        On Error GoTo mnuVerParticulas_Click_Err

100     Call SetParticlesVisible(Not mnuVerParticulas.Checked)
        Exit Sub
mnuVerParticulas_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerParticulas_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuVerTranslados_Click()
        On Error GoTo mnuVerTranslados_Click_Err

100     mnuVerTranslados.Checked = (mnuVerTranslados.Checked = False)
        Exit Sub
mnuVerTranslados_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerTranslados_Click", Erl)

104     Resume Next

End Sub

Private Sub mnuVerTriggers_Click()
        On Error GoTo mnuVerTriggers_Click_Err

100     cVerTriggers.value = (cVerTriggers.value = False)
102     mnuVerTriggers.Checked = cVerTriggers.value
        Exit Sub
mnuVerTriggers_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.mnuVerTriggers_Click", Erl)

106     Resume Next

End Sub

Private Sub picRadar_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

        On Error GoTo picRadar_MouseDown_Err

        '*************************************************
        'Author: ^[GS]^
        'Last modified: 29/05/06
        '*************************************************
100     If X < 11 Then X = 11
102     If X > 89 Then X = 89
104     If Y < 10 Then Y = 10
106     If Y > 92 Then Y = 92
108     UserPos.X = X
110     UserPos.Y = Y
112     bRefreshRadar = True
        Exit Sub
picRadar_MouseDown_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.picRadar_MouseDown", Erl)

116     Resume Next

End Sub

Private Sub picRadar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
        On Error GoTo picRadar_MouseMove_Err

100     MiRadarX = X
102     MiRadarY = Y
        Exit Sub
picRadar_MouseMove_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.picRadar_MouseMove", Erl)

106     Resume Next

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error GoTo Form_QueryUnload_Err

        ' Cambios sin guardar en el mapa: Cancelar no cierra el editor
99      If Not ConfirmSaveCurrentMap(PATH_Save & FrmMain.MapPest(4).Caption) Then
            Cancel = 1
            Exit Sub
        End If

        ' Guardar configuracion
        Rem WriteVar IniPath & "WorldEditor.ini", "CONFIGURACION", "GuardarConfig", IIf(FrmMain.mnuGuardarUltimaConfig.Checked = True, "1", "0")
100     WriteVar IniPath & "WorldEditor.ini", "PATH", "UltimoMapa", Dialog.filename
102     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "ControlAutomatico", IIf(FrmMain.mnuVerAutomatico.Checked = True, "1", "0")
104     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Capa2", IIf(FrmMain.mnuVerCapa(2).Checked = True, "1", "0")
106     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Capa3", IIf(FrmMain.mnuVerCapa(3).Checked = True, "1", "0")
108     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Capa4", IIf(FrmMain.mnuVerCapa(4).Checked = True, "1", "0")
109     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Capa5", IIf(FrmMain.mnuVerCapa(5).Checked = True, "1", "0")
110     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Translados", IIf(FrmMain.mnuVerTranslados.Checked = True, "1", "0")
112     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Objetos", IIf(FrmMain.mnuVerObjetos.Checked = True, "1", "0")
114     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "NPCs", IIf(FrmMain.mnuVerNPCs.Checked = True, "1", "0")
116     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Triggers", IIf(FrmMain.mnuVerTriggers.Checked = True, "1", "0")
118     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Marco", IIf(FrmMain.mnuVerMarco.Checked = True, "1", "0")
120     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Grilla", IIf(FrmMain.mnuVerGrilla.Checked = True, "1", "0")
122     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "Bloqueos", IIf(FrmMain.mnuVerBloqueos.Checked = True, "1", "0")
124     WriteVar IniPath & "WorldEditor.ini", "MOSTRAR", "LastPos", UserPos.X & "-" & UserPos.Y
126     WriteVar IniPath & "WorldEditor.ini", "CONFIGURACION", "UtilizarDeshacer", IIf(FrmMain.mnuUtilizarDeshacer.Checked = True, "1", "0")
128     WriteVar IniPath & "WorldEditor.ini", "CONFIGURACION", "AutoCapturarTrans", IIf(FrmMain.mnuAutoCapturarTranslados.Checked = True, "1", "0")
130     WriteVar IniPath & "WorldEditor.ini", "CONFIGURACION", "AutoCapturarSup", IIf(FrmMain.mnuAutoCapturarSuperficie.Checked = True, "1", "0")
132     WriteVar IniPath & "WorldEditor.ini", "CONFIGURACION", "ObjTranslado", Val(Cfg_TrOBJ)

        'Allow MainLoop to close program
134     If prgRun = True Then
136         prgRun = False
138         Cancel = 1

        End If

        Exit Sub
Form_QueryUnload_Err:
140     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Form_QueryUnload", Erl)

142     Resume Next

End Sub

Private Sub Npcalazarpormapa_Click()

        On Error GoTo Npcalazarpormapa_Click_Err

        Dim npcIndex As Long

        Dim X        As Byte

        Dim tmp      As String

        Dim Y        As Byte

        Dim i        As Byte

100     tmp = InputBox("Cuantos npcs?", "Ingresar npcs al azar por todo el mapa.")

102     If tmp = "" Then Exit Sub

104     For i = 1 To CLng(tmp)
106         X = RandomNumber(15, 87)
108         Y = RandomNumber(15, 87)

110         If (MapData(X, Y).blocked And &HF) <> &HF Then
112             npcIndex = FrmMain.cNumFunc(0).Text

114             If npcIndex <> MapData(X, Y).npcIndex Then
116                 modEdicion.Deshacer_Add "Insertar NPC" ' Hago deshacer
118                 MapInfo.Changed = 1 'Set changed flag
120                 Call MakeChar(NextOpenChar(), NpcData(npcIndex).body, NpcData(npcIndex).head, NpcData(npcIndex).heading, X, Y)
122                 MapData(X, Y).npcIndex = npcIndex

                End If

            End If

124     Next i

        Exit Sub
Npcalazarpormapa_Click_Err:
126     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Npcalazarpormapa_Click", Erl)

128     Resume Next

End Sub

Private Sub objalazar_Click()

        On Error GoTo objalazar_Click_Err

        Dim cantidad As Long

        Dim bloquear As Byte

        Dim objeto   As Long

        Dim X        As Byte

        Dim Y        As Byte

        Dim i        As Long

100     cantidad = InputBox("Ingrese la cantidad de objetos a mapear")

102     If cantidad <= 0 Then Exit Sub
104     bloquear = InputBox("Desea bloquear los obejtos? (1= SI | 0 = NO")

106     If bloquear > 1 Then Exit Sub
108     objeto = FrmMain.cNumFunc(2).Text

110     For i = 1 To cantidad
112         X = RandomNumber(10, 91)
114         Y = RandomNumber(8, 93)

116         If MapData(X, Y).Graphic(1).grhindex < 1505 Or MapData(X, Y).Graphic(1).grhindex > 1520 Then
118             MapInfo.Changed = 1 'Set changed flag
120             MapData(X, Y).blocked = bloquear * &HF
122             InitGrh MapData(X, Y).objGrh, ObjData(objeto).grhindex
124             MapData(X, Y).objInfo.objindex = objeto
126             MapData(X, Y).objInfo.amount = 1

            End If

128     Next i

130     Call AddtoRichTextBox(FrmMain.RichTextBox1, "Se agregaron " & cantidad & " " & ObjData(objeto).name & " al mapa.", 255, 255, 255, False, True, False)
        Exit Sub
objalazar_Click_Err:
132     Call RegistrarError(Err.Number, Err.Description, "FrmMain.objalazar_Click", Erl)

134     Resume Next

End Sub

Private Sub Objeto_Click()

        On Error GoTo Objeto_Click_Err

        Dim Y As Integer

        Dim X As Integer

100     For Y = YMinMapSize To YMaxMapSize
102         For X = XMinMapSize To XMaxMapSize
                'If MapData(X, Y).OBJInfo.objindex = Text1 Then
                '         InitGrh MapData(X, Y).ObjGrh, 1
                '        MapData(X, Y).OBJInfo.objindex = Text2
                '         MapData(X, Y).OBJInfo.Amount = 1
                ' End If
104         Next X
106     Next Y

        Exit Sub
Objeto_Click_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Objeto_Click", Erl)

110     Resume Next

End Sub

Private Sub openminimap_Click()

        On Error GoTo openminimap_Click_Err

        Dim ret As Long

100     ret = ShellExecute(Me.hWnd, "Open", App.Path & "\recursos\index.htm", "", "", 1)
        Exit Sub
openminimap_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.openminimap_Click", Erl)

104     Resume Next

End Sub

Private Sub pasto_Click()

        On Error GoTo pasto_Click_Err

100     cGrh.Text = DameGrhIndex(0)
102     Call modPaneles.VistaPreviaDeSup
        Exit Sub
pasto_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.pasto_Click", Erl)

106     Resume Next

End Sub

Private Sub Picture3_Click()

        On Error GoTo Picture3_Click_Err

100     If ColorAmb = 0 Then Exit Sub
102     ColorAmb = Selected_Color(ColorAmb)
104     LuzMapa = ColorAmb

        Dim BackC As Long

        Dim r, g, b As Byte

106     r = (LuzMapa And 16711680) / 65536
108     g = (LuzMapa And 65280) / 256
110     b = LuzMapa And 255
112     BackC = RGB(r, g, b)
114     Picture3.BackColor = BackC
116     LuzMapa.Text = Hex(LuzMapa)
118     Call ApplyViewBaseLight
120     Call AddtoRichTextBox(FrmMain.RichTextBox1, "Luz de mapa aceptada. Luz: " & ColorAmb & ".", 255, 255, 255, False, True, False)
        Call SyncLightOptions
122     MapInfo.Changed = 1
        Exit Sub
Picture3_Click_Err:
124     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Picture3_Click", Erl)

126     Resume Next

End Sub

Private Sub ProbarAmbiental_Click()

        On Error GoTo ProbarAmbiental_Click_Err

100     WavAmbiental.Show
        Exit Sub
ProbarAmbiental_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ProbarAmbiental_Click", Erl)

104     Resume Next

End Sub

Private Sub QuitarLuz_Click()

        On Error GoTo QuitarLuz_Click_Err

100     If QuitarLuz.value = True Then
102         insertarLuz.Enabled = False
        Else
104         insertarLuz.Enabled = True

        End If

        Exit Sub
QuitarLuz_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.QuitarLuz_Click", Erl)

108     Resume Next

End Sub

Private Sub quitarparticula_Click()

        On Error GoTo quitarparticula_Click_Err

100     If quitarparticula.value = True Then
102         insertarParticula.Enabled = False
        Else
104         insertarParticula.Enabled = True

        End If

        Exit Sub
quitarparticula_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.quitarparticula_Click", Erl)

108     Resume Next

End Sub

Private Sub render_mapa_Click()

        On Error GoTo render_mapa_Click_Err

        'Radio = Val(InputBox("Escriba la escala de 1 a 5 en la que generemos su mapa", "la escala se multiplica x 32")) 'ver ReyarB
100     Radio = 1

102     If Radio = 0 Then Radio = 1
104     If Radio >= 5 Then Radio = 5
106     FrmRender.Show
        Exit Sub
render_mapa_Click_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.render_mapa_Click", Erl)

110     Resume Next

End Sub

Private Sub renderer_Click()

        On Error GoTo renderer_Click_Err

100     Call ConvertCPtoTP(MouseX, MouseY, tX, tY)
102     UltimoClickX = tX
104     UltimoClickY = tY

106     If DesdeBloq = True Then
108         RepetirSup = False
110         modEdicion.Deshacer_Add "Insertar Auto-Completar Superficie' Hago deshacer"
112         DesdeBloq = False
114         Call PonerGrh
116         Call DibujarMiniMapa

118         If RepetirSup Then
120             Call InsertarBloque

            End If

        End If

        Exit Sub
renderer_Click_Err:
122     Call RegistrarError(Err.Number, Err.Description, "FrmMain.renderer_Click", Erl)

124     Resume Next

End Sub

Private Sub renderer_DblClick()

        On Error GoTo renderer_DblClick_Err

        Dim tX As Integer

        Dim tY As Integer

100     If Not MapaCargado Then Exit Sub
102     If SobreX > 0 And SobreY > 0 Then
104         DobleClick Val(SobreX), Val(SobreY)

        End If

        Exit Sub
renderer_DblClick_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.renderer_DblClick", Erl)

108     Resume Next

End Sub

Private Sub renderer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

        On Error GoTo renderer_MouseDown_Err

100     If Not MapaCargado Then Exit Sub
102     MouseX = X
103     MouseY = Y
104     Call ConvertCPtoTP(MouseX, MouseY, tX, tY)

9640    If PasteModeActive Then
9642        If Button = vbLeftButton Then
9644            Call ConfirmPasteAt(tX, tY)
9646        ElseIf Button = vbRightButton Then
9648            Call EndPasteMode
            End If
            Exit Sub
        End If

        'If Shift = 1 And Button = 2 Then PegarSeleccion tX, tY: Exit Sub
106     If Shift = 1 And Button = 1 Then
108         Seleccionando = True
110         SeleccionIX = tX '+ UserPos.X
112         SeleccionIY = tY '+ UserPos.Y
114         cmdInformacionDelMapa.Caption = "Crear Nueva Zona"
        Else
            If Button <> vbRightButton Then
                Call GuardarOffsetsPendientesBodyNPC
                MostrarNpcDesc = False
                AjustandoNpcDescOffset = False
            End If
116         ClickEdit Button, tX, tY
            AjustandoNpcDescOffset = (Button = vbRightButton And MostrarNpcDesc = True)
118         cmdInformacionDelMapa.Caption = "Informacion de Zonas"

        End If

        Exit Sub
renderer_MouseDown_Err:
120     Call RegistrarError(Err.Number, Err.Description, "FrmMain.renderer_MouseDown", Erl)

122     Resume Next

End Sub

Private Sub renderer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

        On Error GoTo renderer_MouseMove_Err

        Dim papelera As String

100     If Clipboard.GetText() <> "" And IsNumeric(Clipboard.GetText()) Then
102         papelera = Clipboard.GetText()

        End If

104     If papelera <> FrmMain.cGrh.Text And papelera > "" Then
            'FrmMain.cCapas.Text = "3"
106         frmConfigSup.MOSAICO.value = vbUnchecked
108         frmConfigSup.mAncho.Text = "0"
110         frmConfigSup.mLargo.Text = "0"
112         FrmMain.cGrh.Text = Clipboard.GetText()

114         If IsNumeric(FrmMain.cGrh.Text) Then
116             Call fPreviewGrh(FrmMain.cGrh.Text)

            End If

118         Call VistaPreviaDeSup

120         If Clipboard.GetText() <> "" Then
122             Clipboard.Clear

            End If

            '126         Debug.Print "portapapeles="; Clipboard.GetText()
        End If

124     MouseX = X
126     MouseY = Y
        hoverViewX = X
        hoverViewY = y

        'Make sure map is loaded
128     If Not MapaCargado Then Exit Sub
130     HotKeysAllow = True
132     Call ConvertCPtoTP(MouseX, MouseY, tX, tY)
134     POSX.Caption = "X: " & tX & " - Y: " & tY

136     If tX < 14 Or tY < 11 Or tX > 87 Or tY > 90 Then
138         POSX.ForeColor = vbRed
        Else
140         POSX.ForeColor = vbWhite

        End If

142     If Shift = 1 And Button = 1 Then
144         Seleccionando = True
146         SeleccionFX = tX '+ TileX
148         SeleccionFY = tY '+ TileY
        Else

150         If tX = 0 Then Exit Sub
152         If tY = 0 Then Exit Sub
154         If tX = LastX And tY = LastY Then Exit Sub
156         ClickEdit Button, tX, tY
158         LastX = tX
160         LastY = tY

        End If

        Exit Sub
renderer_MouseMove_Err:
162     Call RegistrarError(Err.Number, Err.Description, "FrmMain.renderer_MouseMove", Erl)

164     Resume Next

End Sub

Private Sub renderer_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

        AjustandoNpcDescOffset = MostrarNpcDesc

End Sub

Private Sub SaveAllMiniMap_Click()

        On Error GoTo SaveAllMiniMap_Click_Err

100     If MsgBox("Esta funcion generara todos los minimap de nuevo. Esta seguro que desea continuar?", vbExclamation + vbYesNo) = vbYes Then
102         Timer4.Enabled = True

        End If

        Exit Sub
SaveAllMiniMap_Click_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.SaveAllMiniMap_Click", Erl)

106     Resume Next

End Sub

Public Sub SelectPanel_Click(index As Integer)

        On Error GoTo SelectPanel_Click_Err
        Dim i As Byte

100     For i = 0 To LAST_PANEL_INDEX

102         If i <> index Then
104             SelectPanel(i).value = False
106             Call VerFuncion(i, False)

            End If

        Next

108     If mnuAutoQuitarFunciones.Checked = True Then Call mnuQuitarFunciones_Click
110     Call VerFuncion(index, SelectPanel(index).value)
        Exit Sub
SelectPanel_Click_Err:
112     Call RegistrarError(Err.Number, Err.Description, "FrmMain.SelectPanel_Click", Erl)

114     Resume Next

End Sub

Private Sub Stopminimap_Click()

        On Error GoTo Stopminimap_Click_Err

100     Timer4.Enabled = False
        Exit Sub
Stopminimap_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Stopminimap_Click", Erl)

104     Resume Next

End Sub

Private Sub Text3_Change()

End Sub

Private Sub TiggerEspecial_Click()

        Dim s As String

        Dim n As Long

        On Error GoTo TiggerEspecial_Click_Err

100     s = InputBox("Ingrese el nmero de trigger a usar.")

102     If LenB(s) = 0 Then
104         MsgBox "Cancelado"
106         Exit Sub

        End If

108     If Not IsNumeric(s) Then
110         MsgBox "Entrada invlida"
112         Exit Sub

        End If

114     n = CLng(s)

116     If n < 0 Or n > 255 Then
118         MsgBox "Ingrese un valor entre 0 y 255"
120         Exit Sub

        End If

122     TriggerBox = n
124     cInsertarTrigger.value = True
126     Call cInsertarTrigger_Click

128     MsgBox "Trigger elegido: " & n

        Exit Sub
TiggerEspecial_Click_Err:
130     Call RegistrarError(Err.Number, Err.Description, "FrmMain.TiggerEspecial_Click", Erl)

132     Resume Next

End Sub

Private Sub TimAutoGuardarMapa_Timer()

    On Error GoTo TimAutoGuardarMapa_Timer_Err
    If mnuAutoGuardarMapas.Checked = True Then
        bAutoGuardarMapaCount = bAutoGuardarMapaCount + 1

        If bAutoGuardarMapaCount >= bAutoGuardarMapa Then
            If MapInfo.Changed = 1 Then ' Solo guardo si el mapa esta modificado
                Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)

            End If

            bAutoGuardarMapaCount = 0

        End If

    End If

    Exit Sub
TimAutoGuardarMapa_Timer_Err:
    Call RegistrarError(Err.Number, Err.Description, "FrmMain.TimAutoGuardarMapa_Timer", Erl)

    Resume Next

End Sub

Public Sub ObtenerNombreArchivo(ByVal Guardar As Boolean)

        '*************************************************
        'Author: Unkwown
        'Last modified: 20/05/06
        '*************************************************
        On Error Resume Next

100     With Dialog

102         If FormatoIAO Then
104             .Filter = "Mapas de AO20 (*.csm)|*.csm"
            Else
106             .Filter = "Mapas de ArgentumOnline (*.map)|*.map"

            End If

108         If Guardar Then
110             .DialogTitle = "Guardar"
112             .DefaultExt = ".txt"
114             .filename = vbNullString
116             .flags = cdlOFNPathMustExist
118             .ShowSave
            Else
120             .DialogTitle = "Cargar"
122             .filename = vbNullString
124             .flags = cdlOFNFileMustExist
126             .ShowOpen

            End If

        End With

End Sub

Private Sub Timer1_Timer()

    On Error GoTo Timer1_Timer_Err

    Call MapPest_Click(5)
    Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
    Exit Sub
Timer1_Timer_Err:
    Call RegistrarError(Err.Number, Err.Description, "FrmMain.Timer1_Timer", Erl)

    Resume Next

End Sub

Private Sub Timer2_Timer()

    On Error GoTo Timer2_Timer_Err

    If engine.bRunning Then engine.Engine_ActFPS
    Exit Sub
Timer2_Timer_Err:
    Call RegistrarError(Err.Number, Err.Description, "FrmMain.Timer2_Timer", Erl)

    Resume Next

End Sub

Private Sub Timer4_Timer()

    On Error GoTo Timer4_Timer_Err

    'Call Command2_Click
    'Call modEdicion.Quitar_NPCs(False)
    'Call Form3.Command1_Click
    'Call DesplazarTranslados.Command1_Click
    'Call frmOptimizar.cOptimizar_Click
    'Call borrarnegros_Click
    'Call Form3.HacerTranslados
    ' SavePicture MiniMapas2.image, App.Path & "\recursos\minimapas\" & MapPest(4).Caption & ".png"
    'Call mnuGuardarMapa_Click
    'Call Command2_Click
    Timer4.Interval = 1
    Call MapPest_Click(5)
    Exit Sub
Timer4_Timer_Err:
    Call RegistrarError(Err.Number, Err.Description, "FrmMain.Timer4_Timer", Erl)

    Resume Next

End Sub

Public Sub Todas_las_luces_Click()

        On Error GoTo Todas_las_luces_Click_Err

        Dim X As Byte

        Dim Y As Byte

        Dim i As Long

100     For X = 1 To 100
102         For Y = 1 To 100
104             MapData(X, Y).luz.Rango = 0
106         Next Y
108     Next X

110     engine.Light_Remove_All
        Call RemoveAllFloorLights
112     MapInfo.Changed = 1
        Exit Sub
Todas_las_luces_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Todas_las_luces_Click", Erl)

116     Resume Next

End Sub

Public Sub Todas_las_Particulas_Click()

        On Error GoTo Todas_las_Particulas_Click_Err

        Dim X As Byte

        Dim Y As Byte

        Dim i As Long

100     For X = 1 To 100
102         For Y = 1 To 100
104             MapData(X, Y).particle_Index = 0
106         Next Y
108     Next X

110     engine.Particle_Group_Remove_All
112     MapInfo.Changed = 1
        Exit Sub
Todas_las_Particulas_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.Todas_las_Particulas_Click", Erl)

116     Resume Next

End Sub

Private Sub txtMapTerreno_Click()

        On Error GoTo txtMapTerreno_Click_Err

100     MapDat.terrain = txtMapTerreno
102     Call AddtoRichTextBox(FrmMain.RichTextBox1, "Terreno de mapa cambiada a: " & MapDat.terrain, 255, 255, 255, False, True, False)
104     MapInfo.Changed = 1
        Exit Sub
txtMapTerreno_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.txtMapTerreno_Click", Erl)

108     Resume Next

End Sub

Private Sub txtMapZona_Click()

        On Error GoTo txtMapZona_Click_Err

100     MapDat.zone = txtMapZona
102     Call AddtoRichTextBox(FrmMain.RichTextBox1, "Zona de mapa cambiada a: " & MapDat.zone, 255, 255, 255, False, True, False)
104     MapInfo.Changed = 1
        Exit Sub
txtMapZona_Click_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.txtMapZona_Click", Erl)

108     Resume Next

End Sub

Private Sub TxtMidi_Change()

        On Error GoTo TxtMidi_Change_Err

100     If Not IsNumeric(TxtMidi) Then Exit Sub
102     MidiMusic = CInt(TxtMidi)
104     MapDat.music_numberLow = MidiMusic
106     MapInfo.Changed = 1
        Exit Sub
TxtMidi_Change_Err:
108     Call RegistrarError(Err.Number, Err.Description, "FrmMain.TxtMidi_Change", Erl)

110     Resume Next

End Sub

Private Sub TxtMp3_Change()

        On Error GoTo TxtMp3_Change_Err

100     If Not IsNumeric(TxtMp3) Then Exit Sub
102     Mp3Music = CInt(TxtMp3)
104     MapInfo.Changed = 1
        Exit Sub
TxtMp3_Change_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.TxtMp3_Change", Erl)

108     Resume Next

End Sub

Private Sub txtnamemapa_Change()

        On Error GoTo txtnamemapa_Change_Err

100     MapDat.map_name = txtnamemapa
102     Call AddtoRichTextBox(FrmMain.RichTextBox1, "Nombre de mapa cambiado a:  " & MapDat.map_name, 255, 255, 255, False, True, False)
104     MapInfo.Changed = 1
        Exit Sub
txtnamemapa_Change_Err:
106     Call RegistrarError(Err.Number, Err.Description, "FrmMain.txtnamemapa_Change", Erl)

108     Resume Next

End Sub

Private Sub TxtWav_Change()

        On Error GoTo TxtWav_Change_Err

100     Ambiente = TxtWav
102     MapInfo.Changed = 1
        Exit Sub
TxtWav_Change_Err:
104     Call RegistrarError(Err.Number, Err.Description, "FrmMain.TxtWav_Change", Erl)

106     Resume Next

End Sub

Private Sub vergraficoslistado_Click()

        On Error GoTo vergraficoslistado_Click_Err

100     Form1.Show , FrmMain
        Exit Sub
vergraficoslistado_Click_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.vergraficoslistado_Click", Erl)

104     Resume Next

End Sub

Public Function CopiarEspejado(ByVal IX As Integer, ByVal fx As Integer, ByVal IY As Integer, ByVal fY As Integer)
100     SeleccionIX = IX
102     SeleccionFX = fx
104     SeleccionIY = IY
106     SeleccionFY = fY
        ' ? Cargar los GRHs necesarios antes de copiar
108     Call CargarGrhDelSector(IX, fx, IY, fY)
110     Call CopiarSeleccion

112     If MapInfo.Changed = 1 Then
114         If MsgBox("El " & FrmMain.MapPest(4).Caption & MSGMod, vbExclamation + vbYesNo) = vbYes Then
116             Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
            Else
118             MapInfo.Changed = 0
120             modMapIO.AbrirMapa FrmMain.Dialog.filename
122             Call CopiarEspejado(IX, fx, IY, fY)

            End If

        End If

End Function

Public Sub CargarGrhDelSector(ByVal X1 As Integer, ByVal X2 As Integer, ByVal Y1 As Integer, ByVal Y2 As Integer)

        Dim X   As Integer, Y As Integer, i As Byte

        Dim Grh As Long

        ' Limitar los valores para evitar overflow de MapData
100     If X1 < 1 Then X1 = 1
102     If Y1 < 1 Then Y1 = 1
104     If X2 > 100 Then X2 = 100
106     If Y2 > 100 Then Y2 = 100

108     For Y = Y1 To Y2
110         For X = X1 To X2
112             For i = 1 To 4
114                 Grh = MapData(X, Y).Graphic(i).grhindex

116                 If Grh > 0 Then
118                     If Grh >= LBound(GrhData) And Grh <= UBound(GrhData) Then
120                         If GrhData(Grh).NumFrames = 0 And GrhData(Grh).fileNum > 0 Then
122                             Call LoadGrhData(Grh)

                            End If

                        End If

                    End If

124             Next i
126         Next X
128     Next Y

End Sub

Private Sub cmdInsertHouse_Click()

        On Error GoTo cmdInsertHouse_Click_Err

        Dim houseIndex As Integer
        Dim mapRoute   As String

100     If lstHouses.ListIndex < 0 Then
102         Call MsgBox("Elegí una casa de la lista.", vbInformation)
            Exit Sub
        End If

104     houseIndex = lstHouses.ListIndex + 1
106     If houseIndex > HouseTemplateCount Then Exit Sub

108     With HouseTemplates(houseIndex)
110         mapRoute = PATH_Save & NameMap_Save & .MapNumber & ".csm"

112         If Not LoadHouseTemplateArea(mapRoute, .X1, .Y1, .X2, .Y2) Then
114             Call MsgBox("No se pudo leer la casa desde " & mapRoute, vbExclamation)
                Exit Sub
            End If
        End With

116     Call mnuQuitarFunciones_Click
118     Call BeginHousePasteMode

        Exit Sub
cmdInsertHouse_Click_Err:
120     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cmdInsertHouse_Click", Erl)

End Sub

Public Sub LoadGrh(ByVal Grh As Long)

        On Error Resume Next

        ' Verifica si el grh es vlido
100     If Grh <= 0 Or Grh > UBound(GrhData) Then Exit Sub

        ' Si ya est cargado, no hace nada
102     If GrhData(Grh).NumFrames > 0 Then Exit Sub

        ' Si tiene un archivo asignado, lo carga
104     If GrhData(Grh).fileNum > 0 Then
106         Call LoadGrhData(Grh)

        End If

End Sub

Public Sub LoadGrhData(ByVal Grh As Long)

        On Error Resume Next

        ' Validacin
100     If Grh <= 0 Or Grh > UBound(GrhData) Then Exit Sub

102     With GrhData(Grh)

            ' Si ya tiene frames, asumimos que est cargado
104         If .NumFrames > 0 Then Exit Sub

            ' Si tiene fileNum vlido, asignamos los valores bsicos
106         If .fileNum > 0 Then
108             .NumFrames = 1
110             ReDim .Frames(1 To 1)
112             .Frames(1) = Grh
114             .speed = 0

                ' La carga real de la textura debera estar asociada a un motor grfico.
                ' Si uss DirectX o alguna API, llamala aqu.
            End If

        End With

End Sub

Public Function PegarEspejado(ByVal Direccion As String)

        Dim MapaOriginal As Long

        Dim respuesta    As VbMsgBoxResult

100     Call Form2.VerMapaTraslado

102     If MapInfo.Changed = 1 Then
104         respuesta = MsgBox("El mapa actual tiene cambios. Deses guardarlo antes de continuar?", vbYesNoCancel + vbQuestion, "Guardar mapa")

106         If respuesta = vbYes Then
108             Call GuardarMapa
110             MapInfo.Changed = 0
112         ElseIf respuesta = vbCancel Then
                Exit Function

            End If

        End If

114     Select Case Direccion

            Case "Norte"

116             If Form2.lblMapaNorte.Caption <> "Norte" Then
118                 If FileExist(PATH_Save & NameMap_Save & CLng(Form2.lblMapaNorte.Caption) & ".csm", vbArchive) = True Then
120                     Call modMapIO.NuevoMapa
122                     FrmMain.Dialog.filename = PATH_Save & NameMap_Save & CLng(Form2.lblMapaNorte.Caption) & ".csm"
124                     modMapIO.AbrirMapa FrmMain.Dialog.filename
126                     FrmMain.mnuReAbrirMapa.Enabled = True
128                     SobreX = 1
130                     SobreY = 91
132                     UserPos.Y = 87

                    End If

                Else
                    Exit Function

                End If

134         Case "Sur"

136             If Form2.lblMapaSur.Caption <> "Sur" Then
138                 If FileExist(PATH_Save & NameMap_Save & CLng(Form2.lblMapaSur.Caption) & ".csm", vbArchive) = True Then
140                     Call modMapIO.NuevoMapa
142                     FrmMain.Dialog.filename = PATH_Save & NameMap_Save & CLng(Form2.lblMapaSur.Caption) & ".csm"
144                     modMapIO.AbrirMapa FrmMain.Dialog.filename
146                     FrmMain.mnuReAbrirMapa.Enabled = True
148                     SobreX = 1
150                     SobreY = 1
152                     UserPos.Y = 14

                    End If

                Else
                    Exit Function

                End If

154         Case "Este"

156             If Form2.lblMapaEste.Caption <> "Este" Then
158                 If FileExist(PATH_Save & NameMap_Save & CLng(Form2.lblMapaEste.Caption) & ".csm", vbArchive) = True Then
160                     Call modMapIO.NuevoMapa
162                     FrmMain.Dialog.filename = PATH_Save & NameMap_Save & CLng(Form2.lblMapaEste.Caption) & ".csm"
164                     modMapIO.AbrirMapa FrmMain.Dialog.filename
166                     FrmMain.mnuReAbrirMapa.Enabled = True
168                     SobreX = 1
170                     SobreY = 1
172                     UserPos.X = 19

                    End If

                Else
                    Exit Function

                End If

174         Case "Oeste"

176             If Form2.lblMapaOeste.Caption <> "Oeste" Then
178                 If FileExist(PATH_Save & NameMap_Save & CLng(Form2.lblMapaOeste.Caption) & ".csm", vbArchive) = True Then
180                     Call modMapIO.NuevoMapa
182                     FrmMain.Dialog.filename = PATH_Save & NameMap_Save & CLng(Form2.lblMapaOeste.Caption) & ".csm"
184                     modMapIO.AbrirMapa FrmMain.Dialog.filename
186                     FrmMain.mnuReAbrirMapa.Enabled = True
188                     SobreX = 88
190                     SobreY = 1
192                     UserPos.X = 83

                    End If

                Else
                    Exit Function

                End If

        End Select

        '182     Debug.Print Form2.lblMapaSur.Caption
        '184     Debug.Print FrmMain.Dialog.FileName
        ' ? Cargar todos los GRHs del sector copiado para evitar prdida de grficos al pegar
194     Call CargarGrhDelSector(SeleccionIX, SeleccionFX, SeleccionIY, SeleccionFY)
196     Call PegarSeleccion
198     Call modEdicion.Bloquear_Bordes
        'MapInfo.Changed = 1
200     Call modMapIO.GuardarMapa(PATH_Save & FrmMain.MapPest(4).Caption)
202     MapInfo.Changed = 0

End Function

Sub DibujarAreas()

        Dim i As Integer

100     MiniMap.Cls
102     MiniMap.ForeColor = vbRed

104     For i = 1 To NumAreas

106         If Areas(i).Mapa = UserMap Then
108             MiniMap.Line (Areas(i).X1, Areas(i).Y1)-(Areas(i).X2, Areas(i).Y1)
110             MiniMap.Line (Areas(i).X1, Areas(i).Y2)-(Areas(i).X2, Areas(i).Y2)
112             MiniMap.Line (Areas(i).X1, Areas(i).Y1)-(Areas(i).X1, Areas(i).Y2)
114             MiniMap.Line (Areas(i).X2, Areas(i).Y1)-(Areas(i).X2, Areas(i).Y2)

            End If

116     Next i

End Sub

Sub DibujarZonas()

        Dim i As Integer

100     MiniMap.Cls
102     MiniMap.ForeColor = vbYellow

104     For i = 1 To NumZonas

106         If Zonas(i).Mapa = UserMap Then
108             MiniMap.Line (Zonas(i).X1, Zonas(i).Y1)-(Zonas(i).X2, Zonas(i).Y1)
110             MiniMap.Line (Zonas(i).X1, Zonas(i).Y2)-(Zonas(i).X2, Zonas(i).Y2)
112             MiniMap.Line (Zonas(i).X1, Zonas(i).Y1)-(Zonas(i).X1, Zonas(i).Y2)
114             MiniMap.Line (Zonas(i).X2, Zonas(i).Y1)-(Zonas(i).X2, Zonas(i).Y2)

            End If

116     Next i

End Sub

Sub CerrarProceso(ByVal nombreVentana As String)

        Dim hWnd As Long

100     hWnd = FindWindow(vbNullString, nombreVentana) ' Busca la ventana del proceso

102     If hWnd <> 0 Then
104         SendMessage hWnd, WM_CLOSE, 0, 0 ' Cierra la ventana del proceso

        End If

End Sub

Private Sub ColorLuz_Change()
        On Error GoTo ColorLuz_Change_Err

100     Call UpdateLightColorPreview(CLng(Val(ColorLuz.Text)))
        Exit Sub
ColorLuz_Change_Err:
102     Call RegistrarError(Err.Number, Err.Description, "FrmMain.ColorLuz_Change", Erl)

104     Resume Next
End Sub

Private Sub cMoverObj_Click()

        On Error GoTo cMoverObj_Click_Err

100     If cMoverObj.value = True Then
102         cInsertarFunc(OBJ_FUNC_INDEX).Enabled = False
104         cQuitarFunc(OBJ_FUNC_INDEX).Enabled = False
106         StatTxt.Text = "Mover Objeto: hace clic en un objeto del mapa para levantarlo."
        Else
108         Call CancelObjMove
110         cInsertarFunc(OBJ_FUNC_INDEX).Enabled = True
112         cQuitarFunc(OBJ_FUNC_INDEX).Enabled = True
        End If

        Exit Sub
cMoverObj_Click_Err:
114     Call RegistrarError(Err.Number, Err.Description, "FrmMain.cMoverObj_Click", Erl)

116     Resume Next

End Sub
