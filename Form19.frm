VERSION 5.00
Begin VB.Form Form19 
   Caption         =   "Form10"
   ClientHeight    =   4455
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6510
   LinkTopic       =   "Form10"
   ScaleHeight     =   4455
   ScaleWidth      =   6510
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Propiedades:"
      Height          =   4215
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6255
      Begin VB.Label Label8 
         Caption         =   "SACMAG DE MEXICO"
         BeginProperty Font 
            Name            =   "Ebrima"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3600
         TabIndex        =   8
         Top             =   3360
         Width           =   2535
      End
      Begin VB.Label Label7 
         Caption         =   "18/12/2026"
         BeginProperty Font 
            Name            =   "Ebrima"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3600
         TabIndex        =   7
         Top             =   2400
         Width           =   2535
      End
      Begin VB.Label Label6 
         Caption         =   "3.2.7"
         BeginProperty Font 
            Name            =   "Ebrima"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   3600
         TabIndex        =   6
         Top             =   1440
         Width           =   2535
      End
      Begin VB.Label Label5 
         Caption         =   "Nomina Empresarial"
         BeginProperty Font 
            Name            =   "Ebrima"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   3600
         TabIndex        =   5
         Top             =   480
         Width           =   2415
      End
      Begin VB.Label Label4 
         Caption         =   "Editor:"
         BeginProperty Font 
            Name            =   "Ebrima"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   360
         TabIndex        =   4
         Top             =   3360
         Width           =   1695
      End
      Begin VB.Label Label3 
         Caption         =   "Ultima modificacion:"
         BeginProperty Font 
            Name            =   "Ebrima"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   360
         TabIndex        =   3
         Top             =   2400
         Width           =   3015
      End
      Begin VB.Label Label2 
         Caption         =   "Version:"
         BeginProperty Font 
            Name            =   "Ebrima"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   360
         TabIndex        =   2
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Nombre:"
         BeginProperty Font 
            Name            =   "Ebrima"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   360
         TabIndex        =   1
         Top             =   480
         Width           =   1095
      End
   End
End
Attribute VB_Name = "Form19"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' comentario
Private Sub Label7_Click()

End Sub

Private Sub Form_Activate()
    Static hVentanaConfigurada As Long
    ConfigurarVentanaTareas Me.hWnd, hVentanaConfigurada
End Sub
