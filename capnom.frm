VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form Form8 
   Caption         =   "Nomina Captura"
   ClientHeight    =   7995
   ClientLeft      =   7680
   ClientTop       =   2640
   ClientWidth     =   12015
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "capnom.frx":0000
   LinkTopic       =   "Form8"
   ScaleHeight     =   7995
   ScaleWidth      =   12015
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text4 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Consolas"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   7800
      TabIndex        =   16
      Top             =   600
      Width           =   2295
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   240
      TabIndex        =   15
      Top             =   7680
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSComDlg.CommonDialog excel 
      Left            =   9480
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   9000
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox Text3 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   7800
      TabIndex        =   13
      Top             =   1200
      Width           =   1815
   End
   Begin VB.TextBox Text2 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   240
      TabIndex        =   11
      Top             =   2400
      Width           =   2535
   End
   Begin MSFlexGridLib.MSFlexGrid ConNom1 
      Height          =   4005
      Left            =   240
      TabIndex        =   10
      Top             =   2880
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   7064
      _Version        =   393216
      Rows            =   24
      Cols            =   25
      FixedCols       =   2
      BackColorBkg    =   -2147483644
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3360
      TabIndex        =   7
      Top             =   600
      Width           =   2295
   End
   Begin VB.ComboBox Combo1 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      ItemData        =   "capnom.frx":0442
      Left            =   3360
      List            =   "capnom.frx":0444
      TabIndex        =   6
      Top             =   1200
      Width           =   2295
   End
   Begin VB.Frame Frame2 
      Caption         =   "Quincena:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   1800
      TabIndex        =   3
      Top             =   240
      Width           =   1335
      Begin VB.OptionButton Option4 
         Caption         =   "Segunda"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   840
         Width           =   1095
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Primera"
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
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Nomina:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1335
      Begin VB.OptionButton Option2 
         Caption         =   "Especial"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   2
         Top             =   840
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Normal"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.CommandButton CmdRestoreFilter 
      Caption         =   "Restaurar filtros"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10200
      TabIndex        =   18
      Top             =   600
      Visible         =   0   'False
      Width           =   1560
   End
   Begin VB.Label Label1 
      Caption         =   "Buscar:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6120
      TabIndex        =   17
      Top             =   600
      Width           =   975
   End
   Begin VB.Label Label9 
      Caption         =   "   Usando tarifas de impuestos : "
      Height          =   255
      Left            =   3000
      TabIndex        =   14
      Top             =   2400
      Width           =   6495
   End
   Begin VB.Label Label8 
      Caption         =   "Cantidad exenta:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6120
      TabIndex        =   12
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H0080FFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   9
      Top             =   1800
      Width           =   9375
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      Caption         =   "Nombre de la nomina especial"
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
      Left            =   3360
      TabIndex        =   8
      Top             =   240
      Width           =   2175
   End
   Begin VB.Menu capnoar 
      Caption         =   "&Archivo"
      Index           =   0
      Begin VB.Menu archnom 
         Caption         =   "&Archivar nomina"
         Index           =   2
         Shortcut        =   ^G
      End
      Begin VB.Menu edicionPersonalCaptura 
         Caption         =   "Edición personal"
         Shortcut        =   {F1}
      End
      Begin VB.Menu sep1 
         Caption         =   "-"
      End
      Begin VB.Menu capnosal 
         Caption         =   "&Salida"
         Index           =   1
      End
   End
   Begin VB.Menu NomEd 
      Caption         =   "&Edicion"
      Begin VB.Menu EdiNomSel 
         Caption         =   "&Seleccionar Todo"
         Shortcut        =   ^S
      End
      Begin VB.Menu EdNomSep1 
         Caption         =   "-"
      End
      Begin VB.Menu funcionPegar 
         Caption         =   "Pegar"
         Shortcut        =   ^V
      End
      Begin VB.Menu EdNomCopiar 
         Caption         =   "&Copiar"
         Shortcut        =   ^C
      End
   End
   Begin VB.Menu nomcapini 
      Caption         =   "&Captura"
      Index           =   0
      Begin VB.Menu nomcap_ini 
         Caption         =   "&Iniciar captura"
         Index           =   1
         Shortcut        =   {F5}
      End
      Begin VB.Menu capturaGeneral 
         Caption         =   "&Iniciar captura general"
      End
      Begin VB.Menu sep2 
         Caption         =   "-"
      End
      Begin VB.Menu CapArch 
         Caption         =   "&Archivo banamex"
         Index           =   2
      End
      Begin VB.Menu csep3 
         Caption         =   "-"
      End
      Begin VB.Menu CapDis 
         Caption         =   "&Distribucion Nomina"
      End
      Begin VB.Menu capsep4 
         Caption         =   "-"
      End
      Begin VB.Menu CapInrt 
         Caption         =   "&Internet"
      End
      Begin VB.Menu capsep5 
         Caption         =   "-"
      End
      Begin VB.Menu CFDI2 
         Caption         =   "C&FDI"
         Shortcut        =   {F6}
      End
   End
   Begin VB.Menu capact 
      Caption         =   "Ac&tualizacion"
      Index           =   0
      Begin VB.Menu capacimp 
         Caption         =   "&Impuestos"
         Checked         =   -1  'True
         Index           =   2
         Shortcut        =   {F8}
      End
      Begin VB.Menu sep3 
         Caption         =   "-"
      End
      Begin VB.Menu cap_act 
         Caption         =   "&Sumas"
         Index           =   1
         Shortcut        =   {F9}
      End
   End
   Begin VB.Menu capnomord 
      Caption         =   "&Ordenar"
      Index           =   0
      Begin VB.Menu capnoalf 
         Caption         =   "&Alfabeticamente"
         Index           =   1
         Shortcut        =   ^A
      End
      Begin VB.Menu capnomnum 
         Caption         =   "&Numericamente"
         Index           =   2
         Shortcut        =   ^N
      End
      Begin VB.Menu minToMax 
         Caption         =   "De menor a mayor"
         Shortcut        =   ^O
      End
      Begin VB.Menu sep4 
         Caption         =   "-"
      End
      Begin VB.Menu nomordeli 
         Caption         =   "&Eliminar"
         Index           =   3
      End
   End
   Begin VB.Menu capnoimp 
      Caption         =   "&Impresion"
      Index           =   0
      Begin VB.Menu capimpno 
         Caption         =   "&Nomina"
         Index           =   1
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra0"
            Index           =   0
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra1"
            Index           =   1
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra2"
            Index           =   2
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "-"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra20"
            Index           =   20
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra21"
            Index           =   21
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra22"
            Index           =   22
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra23"
            Index           =   23
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra24"
            Index           =   24
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra25"
            Index           =   25
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra26"
            Index           =   26
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra27"
            Index           =   27
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra28"
            Index           =   28
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra29"
            Index           =   29
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra30"
            Index           =   30
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra31"
            Index           =   31
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra32"
            Index           =   32
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra33"
            Index           =   33
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra34"
            Index           =   34
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra35"
            Index           =   35
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra36"
            Index           =   36
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra37"
            Index           =   37
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra38"
            Index           =   38
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra39"
            Index           =   39
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra40"
            Index           =   40
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra41"
            Index           =   41
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra42"
            Index           =   42
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra43"
            Index           =   43
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra44"
            Index           =   44
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra45"
            Index           =   45
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra46"
            Index           =   46
            Visible         =   0   'False
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra47"
            Index           =   47
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra48"
            Index           =   48
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra49"
            Index           =   49
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra50"
            Index           =   50
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra51"
            Index           =   51
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra52"
            Index           =   52
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra53"
            Index           =   53
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra54"
            Index           =   54
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra55"
            Index           =   55
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra56"
            Index           =   56
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra57"
            Index           =   57
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra58"
            Index           =   58
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra59"
            Index           =   59
         End
         Begin VB.Menu Mnunomobr 
            Caption         =   "obra60"
            Index           =   60
         End
      End
      Begin VB.Menu nomcaprec 
         Caption         =   "&Recibos"
         Index           =   2
         Begin VB.Menu caprectd 
            Caption         =   "&Todos"
            Index           =   1
         End
         Begin VB.Menu caprecind 
            Caption         =   "&Individuales"
            Index           =   2
         End
      End
      Begin VB.Menu imprche 
         Caption         =   "&Cheques"
         Index           =   0
         Begin VB.Menu cheajte 
            Caption         =   "&Ajustar impresion"
            Index           =   4
         End
         Begin VB.Menu sep5 
            Caption         =   "-"
         End
         Begin VB.Menu cheind 
            Caption         =   "&Individuales"
            Index           =   1
         End
         Begin VB.Menu chetot 
            Caption         =   "&Totales"
            Index           =   2
         End
         Begin VB.Menu sep6 
            Caption         =   "-"
         End
         Begin VB.Menu cheobra 
            Caption         =   "&Directorio de obra"
            Index           =   3
         End
      End
      Begin VB.Menu CapDetImp 
         Caption         =   "&Detalle Calculo Imptos"
      End
   End
   Begin VB.Menu exportar 
      Caption         =   "Exportar a Excel"
      Index           =   0
   End
   Begin VB.Menu Importar 
      Caption         =   "&Importar Datos"
   End
   Begin VB.Menu Borrar 
      Caption         =   "&Borrar"
      Begin VB.Menu Borrarblancos 
         Caption         =   "&BorrarBlancos"
         Index           =   1
      End
   End
End
Attribute VB_Name = "Form8"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sum(23) As Currency, sumv(29) As Currency, meselegido As Integer, diat As Currency
Dim integrado As Currency, seguro As Currency, diaseg As Currency
Dim limite As Integer, valcelant, hs_ext As Currency
Dim dato_ent, dato_sal As Currency, ruta As Integer
Dim si_impto As Integer, si_imss As Integer, compa$, mientras$, compa_re As Integer, comp As Integer, mientra As Integer
Dim sec(20) As Integer, retorno As Integer, actual As Integer
Dim conta As Integer, conta1 As Integer, conta2 As Integer, conta3 As Integer
Dim hoja As Integer, valtit As Integer, aumento(3) As Integer
Dim empieza As Integer, termina As Integer, fpago As Integer
Dim MiDía, qna As Integer, dia_pago As Integer
Dim impto1 As Integer, imss1 As Integer, f As Long, ii As Long, ii1 As Long
Dim exento As Currency, archiva_o, cuentaobra As Integer
Dim requisito As Integer, comp_ti As String, Clave As Integer
Dim si_hay As Integer, operacion, lim_conta As Integer
Dim fi_nm As Integer, anchopapel As Long, largopapel As Long
Dim Entrada As String * 32, abre, caso, Salida, numerillo As Integer, lincam As Currency
Dim Slinimpte As Currency, Slincam As Currency, Sabono As Integer
Dim porc_apli As Currency, p_vacacional As Currency, Detener As Integer, Detener1 As Integer
Dim PrincIngr As Long, PrincDesc As Long, Color_gris As Long, Nu_mero As Double, M_aximo As Long
Dim idsSalida As Object

Public subsidioParaElEmpleo As Currency

Private mRutaNominaActiva As String
Private mRestaurandoNomina As Boolean
Private mRegistrosOmitidos As Object

Private Sub Borrarblancos_Click(Index As Integer)
    Dim i As Integer
    Dim vacia As Boolean

    If Not PuedeEditarNominaActiva() Then Exit Sub
    ' Validar que ConNom1 tiene filas suficientes
    If ConNom1.Rows <= 1 Then
        MsgBox "No hay filas suficientes para procesar.", vbExclamation, "Error"
        Exit Sub
    End If
    ' Recorremos las filas de abajo hacia arriba
    For i = ConNom1.Rows - 1 To 1 Step -1
        vacia = True

        ' Verificar las columnas 4, 5, 6 y 7 (Índices 3, 4, 5, 6 porque en VB6 son base 0)
        Rem If Trim(ConNom1.TextMatrix(i, 3)) <> "" Then vacia = False
        Rem If Trim(ConNom1.TextMatrix(i, 4)) <> "" Then vacia = False
        If Trim(ConNom1.TextMatrix(i, 5)) <> "" Then vacia = False
        If Trim(ConNom1.TextMatrix(i, 6)) <> "" Then vacia = False
        If Trim(ConNom1.TextMatrix(i, 7)) <> "" Then vacia = False
        If Trim(ConNom1.TextMatrix(i, 8)) <> "" Then vacia = False
        Rem If Trim(ConNom1.TextMatrix(i, 9)) <> "" Then vacia = False
    

        ' Si está vacía, eliminar la fila
        If vacia Then
            ConNom1.RemoveItem i
        End If
    Next i

End Sub

Private Sub Form_Load()
    
    If SalidaDesdeVisor Then
        mRestaurandoNomina = True
        mRutaNominaActiva = ""
        archiva_o = 0
        Exit Sub
    End If
    
    Mnunomobr.Item(0).Visible = True
    Mnunomobr.Item(0).Caption = "Nomina Total"
    Mnunomobr.Item(1).Visible = True
    Mnunomobr.Item(1).Caption = "Todas las Obras"
    Mnunomobr.Item(2).Visible = True
    Mnunomobr.Item(2).Caption = "Nomina Oficina"
    Mnunomobr.Item(3).Visible = True
    Label9.Caption = Label9.Caption + Dir_imptos
    cuentaobra = 3
    Text1.Text = ""
    Text2.Text = ""
    Text3.Text = ""
    Importar.Enabled = False
    ConNom1.Clear
    ConNom1.Height = Form8.Height * 1.9
    ConNom1.Width = Form8.Width * 0.975
    cal_anual = 0
    meselegido = 1
    ProgressBar1.Left = 1500
    ProgressBar1.Top = Form8.Height * 1.3
    ProgressBar1.Width = Form8.ScaleWidth * 2

    Close 2
    Close 8
     
    Open "personal.dno" For Random As 2 Len = Len(personal)
    Dm = LOF(2) / Len(personal)
    Open "maestro.dno" For Random As 8 Len = Len(maestro)
    ddm = LOF(8) / Len(maestro)
     
    Get #8, 1, maestro
    Get #2, 1, personal
     
    If Dm > 0 Then
        ConNom1.Cols = 25
        ConNom1.Rows = Dm + 2
        For i = 1 To 12
            Combo1.AddItem RTrim$(mm(i))
        Next i
        Combo1.Text = Combo1.List(0)
        miMesesito = Month(Date)
        Combo1.ListIndex = miMesesito - 1
        Label7.Caption = "Nomina de la 1a.quincena de" + Combo1.Text + Str$(empresa.ao)
    Else
        Close 2
        MsgBox "No existe archivo de personal no es posible capturar la nomina"
    End If
        
    GoTo sale8

Manejo8:
   capnosal_Click 1
sale8:
End Sub

Private Sub Form_Activate()
    Static hVentanaConfigurada As Long
    ConfigurarVentanaTareas Me.hWnd, hVentanaConfigurada
End Sub

Private Sub RegistrarInicioNomina()
    Dim Datos As ControlFechaNomina
    Dim fso As Object
    Dim detalleError As String

    Set fso = CreateObject("Scripting.FileSystemObject")

    mRutaNominaActiva = fso.BuildPath(Form1.Dir1.Path, Trim$(Arch$))

    Datos.Tipo = N_ormal
    Datos.anio = empresa.ao
    Datos.Mes = meselegido
    Datos.DiaPago = dia_pago
    Datos.Quincena = QUIN
    Datos.fechaPago = CStr(MiFecha)
    Datos.CalculoAnual = cal_anual
    Datos.ExentoInicial = exento
    Datos.titulo = Label7.Caption

    If Not RegistrarNuevaNomina(mRutaNominaActiva, Datos, detalleError) Then
        mRutaNominaActiva = ""
        Err.Raise vbObjectError + 701, "Control de nomina", "No fue posible registrar la creacion de la nomina." & vbCrLf & detalleError
    End If
End Sub

Private Function PuedeEditarNominaActiva() As Boolean
    Dim fso As Object
    Dim rutaActual As String

    On Error GoTo Salida

    PuedeEditarNominaActiva = False
    
    If SalidaDesdeVisor Then Exit Function

    If mRutaNominaActiva = "" Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    rutaActual = fso.BuildPath(CurDir$, Trim$(Arch$))

    If StrComp(rutaActual, mRutaNominaActiva, vbTextCompare) <> 0 Then
        Exit Function
    End If
    PuedeEditarNominaActiva = NominaPuedeModificarse(mRutaNominaActiva)
Salida:

End Function

Private Sub FijarDatosCaptura()

    'Bloquear tipo de nomina
    Frame1.Enabled = False

    Option1.Enabled = False
    Option2.Enabled = False

    'Bloquear quincena
    Frame2.Enabled = False

    Option3.Enabled = False
    Option4.Enabled = False

    'Bloquear mes
    Combo1.Locked = True
    Combo1.Enabled = False

    'Bloquear nombre de nomina especial
    Text1.Locked = True
    Text1.Enabled = False

    'Bloquear exento inicial
    Text3.Locked = True
    Text3.Enabled = False

    'Impedir iniciar otra captura
    nomcap_ini(1).Enabled = False
    capturaGeneral.Enabled = False

End Sub

Private Sub nomcap_ini_Click(Index As Integer)
    IniciarCapturaControlada False
End Sub

Private Sub IniciarCapturaControlada(ByVal capturaCompleta As Boolean, Optional ByVal recalcular As Boolean = True)

    Dim nombreArchivo As String
    Dim rutaCompleta As String
    Dim fso As Object

On Error GoTo ErrorCaptura

    'Impedir cambiar la nomina activa
    If mRutaNominaActiva <> "" Then Exit Sub
    If archiva_o <> 0 Then
        MsgBox "Archive o cierre la captura actual.", vbInformation
        Exit Sub
    End If
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Option1.Value Then
        N_ormal = 0
        If Option3.Value Then
            nombreArchivo = UCase$(Left$(Combo1.Text, 3)) & "1" & Trim$(Str$(empresa.ao)) & ".NOM"
        Else
            nombreArchivo = UCase$(Left$(Combo1.Text, 3)) & "2" & Trim$(Str$(empresa.ao)) & ".NOM"
        End If
    Else
        N_ormal = 1
        If Trim$(Text1.Text) = "" Then Exit Sub
        nombreArchivo = Trim$(Text1.Text) & ".NOM"
    End If

    rutaCompleta = fso.BuildPath(Form1.Dir1.Path, nombreArchivo)
    If fso.FileExists(rutaCompleta) Then
        Close 2, 6, 8, 12, 14
        Me.Hide
        Form1.AbrirNominaEnVisor rutaCompleta
        Exit Sub
    End If

        'Evitar nombres reservados en nominas especiales
    If N_ormal = 1 Then
        If EsNombreNominaNormal(nombreArchivo) Then
            MsgBox "El nombre corresponde a una nomina normal.", vbInformation, "Captura de Nomina"
            Exit Sub
        End If
    Else
        If Not EsNombreNominaNormal(nombreArchivo) Then
            MsgBox "Seleccione un periodo de nomina valido.", vbInformation, "Captura de Nomina"
            Exit Sub
        End If
    End If
    mRutaNominaActiva = ""

    If capturaCompleta Then
        generarNominaGeneral
    Else
        generarNominas
        If recalcular Then FuncionImpuesto
    End If
    archiva_o = 1
    FijarDatosCaptura
    Exit Sub
ErrorCaptura:
    ProgressBar1.Visible = False
    MsgBox "No fue posible iniciar la captura." & vbCrLf & Err.Description, vbExclamation, "Captura de Nomina"
End Sub

Private Sub ReleaseObjects(o_Excel As Object, o_Libro As Object, o_Hoja As Object)
    If Not o_Excel Is Nothing Then Set o_Excel = Nothing
    If Not o_Libro Is Nothing Then Set o_Libro = Nothing
    If Not o_Hoja Is Nothing Then Set o_Hoja = Nothing
End Sub

Public Function Exportar_Excel(sOutputPath As String, FlexGrid As Object) As Boolean
 On Error GoTo Error_Handler
  
    Dim o_Excel As Object
    Dim o_Libro As Object
    Dim o_Hoja As Object
    Dim fila As Long
    Dim columna As Long
    
    ' -- Crea el objeto Excel, el objeto workBook y el objeto sheet
    Set o_Excel = CreateObject("Excel.Application")
    Set o_Libro = o_Excel.Workbooks.Add
    Set o_Hoja = o_Libro.Worksheets.Add
      
    ' -- Bucle para Exportar los datos
    With FlexGrid
        For fila = 1 To .Rows - 1
            'For Columna = 0 To .Cols - 1
            For columna = 0 To 1
                o_Hoja.Cells(fila, columna + 1).Value = .TextMatrix(fila, columna)
            Next
        Next
    End With
    
    o_Libro.Close True, sOutputPath
    ' -- Cerrar Excel
    o_Excel.Quit
    ' -- Terminar instancias
    Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
    Exportar_Excel = True
Exit Function
  
' -- Controlador de Errores
Error_Handler:
    ' -- Cierra la hoja y el la aplicación Excel
    If Not o_Libro Is Nothing Then: o_Libro.Close False
    If Not o_Excel Is Nothing Then: o_Excel.Quit
    Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
    If Err.Number <> 1004 Then MsgBox Err.Description, vbCritical
End Function

Sub DibujaLinea()
   
   For r1 = 3 To 10
       If ConNom1.TextMatrix(ConNom1.Row, r1) <> "" Then
           Primera = r1
           r1 = 10
       End If
   Next r1
   
   For r1 = 15 To 19
      If ConNom1.TextMatrix(ConNom1.Row, r1) <> "" Then
           Primera1 = r1
           r1 = 19
       End If
   Next r1

End Sub
Sub depura()
   caso = ""
    For t = 1 To Len(Entrada)
        If (Mid(Entrada, t, 1) >= Chr(48) And Mid(Entrada, t, 1) <= Chr(57)) And (t < 4) Then
            Rem nada
        Else
            caso = caso + Mid(Entrada, t, 1)
        End If
    Next
   Entrada = RTrim(caso)
End Sub

Sub leer_cat()
    Close 9
    sal_cat = 0: Entrada = ""
    abre = dir_obras + "CATAUX"
   
    Open abre For Random As 9 Len = Len(CATAUX)
    cat_fin = LOF(9) / Len(CATAUX)
   
    For rr = 11 To 410: Get 9, rr, CATAUX
        If Val(CATAUX.C1) = maestro.O_1 Then
            Entrada = RTrim(CATAUX.C2)
            sal_cat = 1
        End If
    Next rr
   
SALE_LEER:
    If sal_cat = 0 Then
        Entrada = "Capturar"
    End If
    
    depura
     
   Close 9
End Sub

Private Sub CapArch_Click(Index As Integer)
    Dim Impte_Tr As Currency, Siguiente As Integer
    
    Close 13, 12, 11
    TREXC.Show
    
    Open "bnxcla.dno" For Random As 12 Len = Len(Clbnx)
    Open "quin.txt" For Output As #11
    Open "Empcomp.dno" For Random As 13 Len = Len(Dat_ide)
    Get 13, 1, Dat_ide
    
    Slinimpte = 0: Sabono = 0: Siguiente = 0
    For r1 = 1 To limite
        li = r1
        rgtro = ConNom1.TextMatrix(li, 0)
    
        Get #2, rgtro, personal
        Get #8, rgtro, maestro
        LeerCuentaBanamex rgtro
    
        If Val(Clbnx.Q1) > 1 Then
        If IsNumeric(ConNom1.TextMatrix(r1, 20)) Then
            vales = ConNom1.TextMatrix(r1, 10)
        Else
            vales = 0
        End If
        If vales = "" Then vales = 0
            linimpte = ConNom1.TextMatrix(r1, 20)
            Slinimpte = Slinimpte + linimpte
            Sabono = Sabono + 1
        End If
    Next r1
    
    If Slinimpte = 0 Then GoTo terminuevo
        Slincam = Slinimpte - Int(Slinimpte)
        slinca$ = Mid(Str(Slincam), 3, 2)
        Slinimpte = Int(Slinimpte)
        slinimp$ = String(16 - Len(LTrim(Str(Slinimpte))), "0") + LTrim(Str(Slinimpte))
        If Len(slinca$) < 2 Then
            slinca$ = slinca$ + "0"
        End If
        cte = LTrim(RTrim(Dat_ide.clte))
        cte = String(12 - Len(cte), "0") + RTrim(Dat_ide.clte)
        LINARCH$ = "1" + cte
    
        If meselegido > 9 Then
            LINFECHA$ = LTrim(Str(dia_pago)) + LTrim(Str(meselegido)) + Right(RTrim(Str(empresa.ao)), 2)
        Else
            LINFECHA$ = LTrim(Str(dia_pago)) + "0" + LTrim(Str(meselegido)) + Right(RTrim(Str(empresa.ao)), 2)
        End If
      
        If dia_pago > 20 Then
            linQNA = meselegido * 2
        Else
            linQNA = meselegido * 2 - 1
        End If
        If linQNA > 9 Then
            linqn_a$ = "00" + LTrim(Str(linQNA))
        Else
            linqn_a$ = "000" + LTrim(Str(linQNA))
    End If
            
    LINARCH$ = LINARCH$ + LINFECHA$ + linqn_a$
    linemp$ = Left(empresa.name, 35)
      
    If Len(linemp$) < 36 Then
        linemp$ = linemp$ + String$(36 - Len(linemp$), " ")
    End If
      
    LINARCH$ = LINARCH$ + linemp$ + "QUIN" + String(16, " ") + "05" + String(40, " ") + "B" + "00"
    Print #11, LINARCH$
    LINARCH$ = "21001"
      
    If Len(RTrim(Dat_ide.suc)) < 4 Then
        susal = "0" + RTrim(Dat_ide.suc)
    Else
         susal = RTrim(Dat_ide.suc)
    End If
      
    ctaban = String(20 - Len(RTrim(Dat_ide.cta)), "0") + RTrim(Dat_ide.cta)
    LINARCH$ = LINARCH$ + slinimp$ + slinca$ + "01" + susal + ctaban + String(20, " ")
    Print #11, LINARCH$
    Slinimpte = 0
    
    For r1 = 1 To limite
        li = r1
        rgtro = ConNom1.TextMatrix(li, 0)
        Get #2, rgtro, personal
        Get #8, rgtro, maestro
        LeerCuentaBanamex rgtro
        referencia$ = String(8, " ") + "01"
        If Val(Clbnx.Q1) < 1 Then GoTo nuevo
            If ConNom1.TextMatrix(r1, 20) > "" Then
                vales = ConNom1.TextMatrix(r1, 10)
            Else
                vales = 0
        End If
        
        If vales = "" Then vales = 0
            linimpte = ConNom1.TextMatrix(r1, 20)
            Slinimpte = Slinimpte + linimpte
            lincam = linimpte - Int(linimpte)
            If lincam = 0 Then
                linca$ = "00"
            Else
                linca$ = Mid(Str(lincam), 3, 2)
            End If
        If Len(linca$) < 2 Then linca$ = linca$ + "0"
            Impte_Tr = linimpte
            linimpte = Int(linimpte)
            linimp$ = String(16 - Len(LTrim(Str(linimpte))), "0") + LTrim(Str(linimpte))
            plastico = ""
        For i = 1 To Len(Clbnx.Q1)
            If Mid(Clbnx.Q1, i, 1) = "-" Then
                plastico = "01"
                Punto = i - 1
                Exit For
            End If
        Next i
      
    If plastico <> "01" Then
        plastico = "03"
        claveban = Clbnx.Q1
        claveban = String(20 - Len(Trim(claveban)), "0") + claveban
    Else
        numsuc = Left(Clbnx.Q1, Punto)
        numsuc = String(13 - Len(LTrim(numsuc)), "0") + numsuc
        claveban = Mid(Clbnx.Q1, (Punto + 2))
        claveban = String(7 - Len(Trim(claveban)), "0") + claveban
    End If
    
    LINARCH$ = "30001" + linimp$ + linca$ + plastico + claveban + String(30, " ") + referencia$
    nomban$ = Trim(personal.nom) & Chr(9) & Trim(personal.ape1) & Chr(9) & Trim(personal.ape2)
    nomban$ = Mid$(nomban$, 1, 55)
    
    If Len(nomban$) < 55 Then
        nomban$ = nomban$ + String(55 - Len(nomban$), " ")
    End If
    If plastico = "01" Then
        LINARCH$ = LINARCH$ + nomban$ + "NOMINA" + String(34, " ") + "NOMINA" + String(18, " ") + String(4, "0") + String(6, "0") + "1" + "00"
    Else
        LINARCH$ = LINARCH$ + nomban$ + "NOMINA" + String(58, " ") + String(10, "0") + "1" + "00"
    End If
      
    Print #11, LINARCH$
    Siguiente = Siguiente + 1
        TREXC.Ex.AddItem _
            Clbnx.Q1 & Chr(9) & _
            Trim(personal.nom) & Chr(9) & _
            Trim(personal.ape1) & Chr(9) & _
            Trim(personal.ape2) & Chr(9) & _
            Format(Impte_Tr, "#,##0.00") & Chr(9) & _
            Format(rgtro, "####0") & Chr(9) & _
            " " & Chr(9) & _
            Mid(Label7.Caption, 1, 7) & Chr(9) & _
            "Mismo dia" & Chr(9) & _
            Format(Siguiente, "####0")
           
nuevo:
     
    Next r1
    
    slinca$ = "":
    LINARCH$ = "4001"
    Slincam = Int((Slinimpte - Int(Slinimpte)) * 100) ' Se determina la fraccion
    slinca$ = Trim(Str(Slincam)) ' Se considera el simbolo
    
    If Slincam <= 0 Then slinca$ = "00"
    
    sabon$ = Mid(Str(Sabono), 2)
    psabon$ = String(6 - Len(sabon$), "0") + sabon$
    Slinimpte = Int(Slinimpte)
    slinimp$ = String(16 - Len(LTrim(Str(Slinimpte))), "0") + LTrim(Str(Slinimpte))
    LINARCH$ = LINARCH$ + psabon$ + slinimp$ + slinca$ + "000001" + slinimp$ + slinca$
    
    Print #11, LINARCH$
    
    LINARCH$ = "": Sabono = 0
    
terminuevo:
    Close 12, 13, 11
End Sub
Sub TituloCompl()
  Printer.CurrentX = Printer.Width / 2 - (Printer.TextWidth(RTrim(empresa.name)) / 2)
   Printer.Print empresa.name
   encabezado = "Detalle Calculo de Impuestos correspondiente a la " + Label7.Caption
   Printer.CurrentX = Printer.Width / 2 - (Printer.TextWidth(RTrim(encabezado)) / 2)
   Printer.Print encabezado
   Printer.Print
   Printer.Print Tab(8); String(230, "-")
   Printer.Print
   Printer.Print Tab(8); "Num.";
   Printer.Print Tab(30); "N O M B R E";
   Printer.Print Tab(58); "INGRESO";
   Printer.Print Tab(73); "Impuesto";
   Printer.Print Tab(88); "Subsidio";
   If empresa.ao < 2008 Then
        Printer.Print Tab(103); "Cr.Salario";
        Else
        Printer.Print Tab(103); "Sbdio.p/empleo";
   End If
   Printer.Print Tab(118); "Impuesto";
   If empresa.ao < 2008 Then
        Printer.Print Tab(131); "Cr.Pagado"
        Else
        Printer.Print Tab(131); "Subdio.Pagado"
   End If
   Printer.Print Tab(75); "Total";
   Printer.Print Tab(87); "Acreditable";
   Printer.Print Tab(103); "Calculado";
   Printer.Print Tab(118); "Retenido";

   Printer.Print
   Printer.Print Tab(8); String(230, "-")
   Printer.Print

End Sub

Private Sub Capcf_Click()
    NOMCF2.Show
End Sub

Private Sub CapDetImp_Click()
    For i = 2 To 7: sumv(i) = 0: Next i
      Printer.FontBold = False
      nomb_e$ = Printer.FontName
      tama_o = Printer.FontSize
      Printer.FontName = "Ms sans serif"
      Printer.FontSize = 8
      
      TituloCompl
      r1 = 1
      For r = 1 To ConNom1.Rows - 2
       If ConNom1.TextMatrix(r, 0) <> "" Then
            rgtro = ConNom1.TextMatrix(r, 0)
            If rgtro > 0 Then
              Get 14, rgtro, nom_com
              pone = 0: colocar pone, Format(rgtro, "####0"), "####0"
              Printer.Print Tab(8);
              Printer.CurrentX = Printer.CurrentX + pone
              Printer.Print Format(rgtro, "####0");
              Printer.Print Tab(15); Left(ConNom1.TextMatrix(r, 1), 28);
              pone = 0: colocar pone, ConNom1.TextMatrix(r, 11), z1$
              sumv(2) = sumv(2) + ConNom1.TextMatrix(r, 11)
              Printer.Print Tab(55);
              Printer.CurrentX = Printer.CurrentX + pone
              Printer.Print Format(ConNom1.TextMatrix(r, 11), z1$);
              pone = 0: colocar pone, Format(nom_com.ImpTot, z1), z1$
              sumv(3) = sumv(3) + nom_com.ImpTot
              Printer.Print Tab(70);
              Printer.CurrentX = Printer.CurrentX + pone
              Printer.Print Format(nom_com.ImpTot, z1$);
              pone = 0: colocar pone, Format(nom_com.subapl, z1$), z1$
              sumv(4) = sumv(4) + nom_com.subapl
              Printer.Print Tab(85);
              Printer.CurrentX = Printer.CurrentX + pone
              Printer.Print Format(nom_com.subapl, z1$);
              pone = 0: colocar pone, Format(nom_com.CreTot, z1$), z1$
              sumv(5) = sumv(5) + nom_com.CreTot
              Printer.Print Tab(100);
              Printer.CurrentX = Printer.CurrentX + pone
              Printer.Print Format(nom_com.CreTot, z1$);
                  If SalidaDesdeVisor Then
                    'Impuesto retenido almacenado en la NOM
                    DescuentoIsr = ImporteVisor(ConNom1.TextMatrix(r, 12))
        
                    pone = 0
            
                    colocar pone, Format(DescuentoIsr, z1$), z1$
            
                    Printer.Print Tab(115);
                    Printer.CurrentX = Printer.CurrentX + pone
                    Printer.Print Format(DescuentoIsr, z1$);
            
                    sumv(6) = sumv(6) + DescuentoIsr
            
                    'Subsidio almacenado en la NOM
                    DescuentoIsr = ImporteVisor(ConNom1.TextMatrix(r, 13))
                    pone = 0
                    colocar pone, Format(DescuentoIsr, z1$), z1$
                    Printer.Print Tab(130);
                    Printer.CurrentX = Printer.CurrentX + pone
                    Printer.Print Format(DescuentoIsr, z1$)
                    sumv(7) = sumv(7) + DescuentoIsr
                Else
                    DescuentoIsr = nom_com.ImpTot - nom_com.subapl - nom_com.CreTot
                    pone = 0
                    colocar pone, Format(DescuentoIsr, z1$), z1$
                    Printer.Print Tab(115);
                    If DescuentoIsr > 0 Then
                        Printer.CurrentX = Printer.CurrentX + pone
                        Printer.Print Format(DescuentoIsr, z1$)
                        sumv(6) = sumv(6) + DescuentoIsr
                    Else
                        Printer.Print Tab(130);
                        Printer.CurrentX = Printer.CurrentX + pone
                        Printer.Print Format(DescuentoIsr, z1$)
                        sumv(7) = sumv(7) + DescuentoIsr
                    End If
                End If
              r1 = r1 + 1
            End If
       End If
     If r1 > 58 Then
        Printer.Print Tab(55); String(170, "-")
        Printer.Print Tab(30); "S U B - T O T A L E S";
        SumasCompl
        Printer.NewPage
        TituloCompl
        r1 = 1
     End If
   Next r
    Printer.Print Tab(55); String(170, "-")
    Printer.Print Tab(30); "T O T A L E S";
    SumasCompl
    Printer.EndDoc
End Sub
Sub SumasCompl()
   For g = 2 To 7
        pone = 0: colocar pone, Format(sumv(g), z1$), z1$
        Printer.Print Tab(25 + (15 * g));
        Printer.CurrentX = Printer.CurrentX + pone
        Printer.Print Format(sumv(g), z1$);
    Next g
    
    Printer.Print
    Printer.Print Tab(55); String(100, "=")
    Printer.CurrentY = Printer.Height - 1600
    Printer.CurrentX = Printer.Width / 2  '
    Printer.Print "-  " & Printer.Page & "  -"   ' Imprimir.

End Sub
Private Sub CapDis_Click()
    final = limite
    Poliza.Show
End Sub

Private Sub CapInrt_Click()
    CapArch_Click 2
                'If IsNumeric(ConNom1.TextMatrix(1, 0)) Then
                    'CnvNom.Show
                    'Else
                    'MsgBox "SELECCIONE LA NOMINA QUE SE CAPTURA"
                'End If
End Sub

Private Sub capturaGeneral_Click()
    IniciarCapturaControlada True
End Sub

Private Sub CFDI2_Click()
    NOMCF2.Show
End Sub

Private Sub cheajte_Click(Index As Integer)
   Load AJTECH
   AJTECH.Show 1
   
End Sub

Private Sub cheind_Click(Index As Integer)
    colanti = ConNom1.Col
    renati = ConNom1.Row
    If ConNom1.Text <> "" Then rgtro = ConNom1.Text Else rgtro = 0
    If rgtro > 0 Then
        lin_che ConNom1.Row, ConNom1.RowSel
        ConNom1.SelectionMode = flexSelectionFree
        ConNom1.Col = colanti
        ConNom1.Row = renati
        ConNom1.SetFocus
    Else
        MsgBox "Necesita Capturar Nomina para Imprimirla"
    End If

End Sub

Private Sub cheobra_Click(Index As Integer)
    
    If SalidaDesdeVisor Then
        SeleccionarDirectorioObraVisor
        Exit Sub
    End If
        
    CommonDialog1.CancelError = True
    On Error GoTo ErrHandler
     CommonDialog1.FileName = "CATAUX*.*"
     CommonDialog1.ShowOpen
     Direc_torio = Mid(CommonDialog1.FileName, 1, Len(CommonDialog1.FileName) - Len(CommonDialog1.FileTitle))
     Open "C:\GconTA\perma.dno" For Random As #7 Len = Len(basico)
     fin_basico = LOF(7) / Len(basico)
     basico.datoarch = Direc_torio
     Put #7, 2, basico
     Close #7
    Exit Sub
ErrHandler:
    ' El usuario ha hecho clic en el botón Cancelar
    Exit Sub

End Sub

Private Sub chetot_Click(Index As Integer)
   colanti = ConNom1.Col
   renati = ConNom1.Row
   ConNom1.Row = 1
    ConNom1.Col = 0
   If ConNom1.Text <> "" Then rgtro = ConNom1.Text Else rgtro = 0
   If rgtro > 0 Then
            
            lin_che 1, limite
            ConNom1.Col = colanti
            ConNom1.Row = renati
            ConNom1.SetFocus
     Else
        MsgBox "Necesita Capturar Nomina para Imprimirla"
    End If

End Sub

Private Sub edicionPersonalCaptura_Click()
    Form4.Show
End Sub

Private Sub EdiNomSel_Click()
    Clipboard.Clear
    ConNom1.Row = 0
    ConNom1.Col = 0
    ConNom1.RowSel = ConNom1.Rows - 1
    ConNom1.ColSel = ConNom1.Cols - 1
End Sub

Private Sub EdNomCopiar_Click()
    Dim textoSeleccionado As String
    Dim i As Integer, j As Integer

    ' Limpiar el portapapeles
    Clipboard.Clear

    ' Inicializar la cadena que contendrá el texto seleccionado
    textoSeleccionado = ""

    ' Iterar sobre las filas seleccionadas
    For i = ConNom1.Row To ConNom1.RowSel
        ' Iterar sobre las columnas seleccionadas
        For j = ConNom1.Col To ConNom1.ColSel
            ' Añadir el texto de la celda a la cadena
            textoSeleccionado = textoSeleccionado & ConNom1.TextMatrix(i, j)
            
            ' Añadir un tabulador si no es la última columna seleccionada
            If j < ConNom1.ColSel Then
                textoSeleccionado = textoSeleccionado & vbTab
            End If
        Next j
        
        ' Añadir una nueva línea si no es la última fila seleccionada
        If i < ConNom1.RowSel Then
            textoSeleccionado = textoSeleccionado & vbCrLf
        End If
    Next i

    ' Colocar el texto seleccionado en el portapapeles
    Clipboard.SetText textoSeleccionado
    
End Sub

Private Sub exportar_Click(Index As Integer)
    FlexGrid_To_Excel ConNom1
End Sub

Public Sub FlexGrid_To_Excel(TheFlexgrid As MSFlexGrid, Optional GridStyle As Integer = 1, Optional WorkSheetName As String)

    Dim objXL As Object
    Dim wbXL As Object
    Dim wsXL As Object
    Dim intRow As Long
    Dim intCol As Long
    Dim j As Long

    On Error GoTo ErrHandler

    'Crear la instancia de Excel
    Set objXL = CreateObject("Excel.Application")

    objXL.Visible = True

    Set wbXL = objXL.Workbooks.Add
    Set wsXL = objXL.ActiveSheet

    'Nombre de la hoja
    If WorkSheetName <> "" Then
        wsXL.name = WorkSheetName
    End If

    'Exportar datos
    For intRow = 1 To TheFlexgrid.Rows - 1
        j = 1
        For intCol = 0 To 1
            wsXL.Cells(intRow, j).Value = TheFlexgrid.TextMatrix(intRow, intCol)
            j = j + 1
        Next intCol
    Next intRow

    Exit Sub

ErrHandler:
    MsgBox "Necesitas tener instalado Microsoft Excel en tu equipo." & vbCrLf & _
           "Detalle: " & Err.Description, _
           vbExclamation, _
           "Exportar a Excel"

    Set wsXL = Nothing
    Set wbXL = Nothing

    If Not objXL Is Nothing Then
        objXL.Quit
    End If

    Set objXL = Nothing

End Sub
Private Sub Form_Resize()
    ConNom1.Height = Form8.Height * 0.645
    ConNom1.Width = Form8.Width * 0.975
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If SalidaDesdeVisor Then Exit Sub
    On Error Resume Next
    Clipboard.Clear
    Close 2, 3, 4, 5, 6, 8, 12, 14, 95
    mRutaNominaActiva = ""
    Set mRegistrosOmitidos = Nothing
    Form1.Show
    On Error GoTo 0
End Sub

Private Sub GenBan_Click(Index As Integer)
    Form9.Show
End Sub

Private Sub funcionPegar_Click()
    If Not PuedeEditarNominaActiva() Then Exit Sub
    Dim DeAqui As Integer
    Dim RetornoCarro As Long
    Dim InicioCopia As Long
    Dim Temporal1 As String
    Dim temporal As String

    Temporal1 = ""
    temporal = Clipboard.GetText()

    RetornoCarro = ConNom1.Col
    InicioCopia = ConNom1.Row
    DeAqui = InicioCopia
    InIPGr = InicioCopia
    InIPGc = RetornoCarro

    'Impedir pegado fuera de los empleados
    If Not FilaCapturaValida() Then Exit Sub

    If temporal <> "" Then
        Clipboard.Clear
        DeAqui = 1

        For i = 1 To Len(temporal)
            If Not FilaCapturaValida() Then Exit For
            Select Case Mid(temporal, i, 1)
                Case Chr(13)
                    ' Verificar si el texto es un número antes de asignarlo
                    If IsNumeric(Mid(temporal, DeAqui, (i - DeAqui))) Then
                        Temporal1 = Temporal1 + ConNom1.TextMatrix(ConNom1.Row, ConNom1.Col) & Chr(13)
                        ConNom1.Text = Mid(temporal, DeAqui, (i - DeAqui))
                        Text2.Text = Mid(temporal, DeAqui, (i - DeAqui))
                        Text2_KeyPress (13)
                        ConNom1.Row = ConNom1.Row + 1
                        
                        If ConNom1.Row >= ConNom1.Rows - 3 Then
                            ConNom1.Row = ConNom1.Rows - 3
                        End If
                        ConNom1.TopRow = 1
                    Else
                        ' Si no es un número, pegar espacio vacío
                        Temporal1 = Temporal1 & vbCrLf
                        ConNom1.Row = ConNom1.Row + 1
                        If ConNom1.Row >= ConNom1.Rows - 3 Then
                            ConNom1.Row = ConNom1.Rows - 3
                        End If
                        ConNom1.TopRow = 1
                    End If
                    DeAqui = i + 1
            End Select
        Next i
        ' Restaurar posición del cursor
        ConNom1.Col = RetornoCarro
    End If

    Clipboard.Clear
    ConNom1.SetFocus

End Sub

Private Sub Importar_Click()
Dim oRS As New ADODB.Recordset
Dim oConn As New ADODB.Connection

    excel.CancelError = True
    On Error GoTo ErrHandler
    excel.ShowOpen
    
    If (excel.FileName <> "") Then
        oConn.Open "Provider=Microsoft.ACE.OLEDB.12.0;" & "data source=  '" + excel.FileName + "' ; " & "Extended Properties= ""Excel 8.0;HDR=Yes"""
        Set oRS = New ADODB.Recordset
            oRS.CursorLocation = adUseClient
            oRS.CursorType = adOpenStatic
            oRS.LockType = adLockOptimistic
            oRS.Open "SELECT * FROM [Hoja1$]", oConn, , , adCmdText
        Call Llenar_FlexGrid(oConn, oRS)
    End If
    
ErrHandler:
End Sub

Private Sub Llenar_FlexGrid(cn As Connection, rs As Recordset)
  
On Error GoTo ErrSub
  
    Screen.MousePointer = vbHourglass
    ' Deshabilita el repintado del Flexgrid
    ConNom1.Redraw = False
    ' Mueve el recordset al primer registro
    rs.MoveFirst
    ' Agrega las filas necesarias en el FlexGRid
    ConNom1.Rows = rs.RecordCount + 1
    ' Agrega las columnas necesarias
    ConNom1.Cols = rs.Fields.Count
      
    Dim c As Integer
    ' Selecciona
    ConNom1.Row = 1
    ConNom1.Col = 0
      
    ConNom1.RowSel = ConNom1.Rows - 1
    ConNom1.ColSel = ConNom1.Cols - 1
      
    'Devuelve o establece el contenido de las celdas en _
     una región de FlexGrid seleccionada. No está disponible en tiempo de diseño. _
     ( Esta linea de código es la que carga los registros )
    ConNom1.Clip = rs.GetString(adClipString, -1, Chr(9), Chr(13), vbNullString)
    ConNom1.Row = 1
      
    ' habilita nuevamente el Redraw en el control
    ConNom1.Redraw = True
      
    ' Cierra y elimina las referencias ( recordset y la conexión )
    rs.Close
    Set rs = Nothing
    cn.Close
    Set cn = Nothing
  
    Screen.MousePointer = vbDefault
  
Exit Sub
  
ErrSub:
' Mensaje de error
MsgBox Err.Description, vbCritical
Screen.MousePointer = vbDefault
End Sub

Private Sub minToMax_Click()
    colanti = ConNom1.Col
    renati = ConNom1.Row
    ConNom1.Row = 1
    ConNom1.Col = 3
    ConNom1.RowSel = limite
    ConNom1.Sort = 3
    ConNom1.Col = colanti
    ConNom1.Row = renati
    ConNom1.SetFocus
End Sub

Sub Mnunomobr_Click(Index As Integer)
    Select Case Index
         Case 0
            requisito = 10001
            comp_ti = " "
            impr_nomina requisito
         Case 1
            requisito = 10002
            comp_ti = "de todas las Obras "
            impr_nomina requisito
         Case 2
            requisito = 9000
            comp_ti = "de Oficina Central"
            impr_nomina requisito
         Case 4 To 46
                       
            requisito = Val(Mid(Mnunomobr.Item(Index).Caption, 1, 5))
            Entrada = Mid(Mnunomobr.Item(Index).Caption, 7)
            If RTrim(Entrada) = "Capturar" Then
                    
                    comp_ti = InputBox("Teclee el nombre de la obra " + Str(requisito), "Impresion nomina obra")
                    Else
                    comp_ti = (Mnunomobr.Item(Index).Caption)
            End If
            impr_nomina requisito
     End Select
End Sub
Sub impr_nomina(Clave As Integer)
    For i = 1 To 10
        sum(i) = 0
    Next i
        
        hoja = 0: conta = 0: conta3 = 0: conta1 = 0: conta2 = 0
        nomb_e$ = Printer.FontName
        tama_o = Printer.FontSize
        Printer.FontName = "arial"
        Printer.FontSize = 7
        Printer.FontBold = True
        
        If si_hay = 1 Then
            Printer.Orientation = 2
            lim_conta = Printer.ScaleHeight - 3000
            Aumento1 = 2000
        Else
            Printer.Orientation = 1
            lim_conta = Printer.ScaleHeight - 3000
            Aumento1 = 0
        End If
        
        If ConNom1.TextMatrix(1, 0) <> "" Then rgtro = ConNom1.TextMatrix(1, 0) Else rgtro = 0
        
        If rgtro > 0 Then
            impr_tit
            For r = 1 To limite
                li = r
                rgtro = ConNom1.TextMatrix(li, 0)
                If Not SalidaDesdeVisor Or Clave <> 10001 Then
                    Get #8, rgtro, maestro
                End If
                Select Case Clave
                    Case 10001
                        GoSub imprim_e
                    Case 10002
                        If maestro.O_1 > 0 Then
                            If maestro.O_1 <> 9000 Then
                                GoSub imprim_e
                            End If
                        End If
                    Case 9000
                        ya_estuvo = 0
                        If maestro.O_2 > 0 Then
                            GoSub imprim_e
                            ya_estuvo = 1
                        End If
                        If maestro.O_1 = 9000 Then
                            If ya_estuvo = 0 Then
                                GoSub imprim_e
                            End If
                        End If
                    Case Else
                        If maestro.O_2 > 0 Then
                        Else
                            If maestro.O_1 = Clave Then
                                If maestro.por_1 = 100 Then
                                    GoSub imprim_e
                                End If
                            End If
                        End If
                End Select
            GoTo salid_a
imprim_e:
            If Printer.CurrentY >= lim_conta Then
                Printer.Print
                tot_sub 0
                Printer.NewPage
                conta = 0
                Printer.CurrentX = 0
                Printer.CurrentY = 0
                actual = 0
                impr_tit
            End If
                  
            valor = rgtro
            uso$ = "####0."
            ancho2 = 0
            colocar ancho2, valor, uso$
            Printer.CurrentX = 0 + ancho2 + Aumento1
            Printer.Print rgtro;
            M_aximo = Printer.CurrentY
            lin_nom
            Return
salid_a:
        
        Next r
        
        Printer.Print: Printer.Print
        tot_sub 1
        Printer.EndDoc
        Printer.Orientation = 1
    Else
        MsgBox "Necesita Capturar Nomina para Imprimirla"
    End If
    
    Printer.FontName = nomb_e$
    Printer.FontSize = tama_o
End Sub
Sub locobra()
    ya = 0
    
    For i = 4 To cuentaobra
        If i > 46 Then maestro.O_1 = 9000
        If maestro.O_1 > 0 Then
            If maestro.O_1 = Val(Mid$(Mnunomobr(i).Caption, 1, 5)) Then ya = 1
            Exit Sub
        Else
            maestro.O_1 = 9000
        End If
    Next i
        
    If maestro.O_1 <> 9000 Then
        If maestro.O_1 > 0 Then
            If (ya = 0) And (maestro.por_1 = 100) Then
                cuentaobra = cuentaobra + 1
                aa = String(5 - Len(LTrim(maestro.O_1)), " ")
                Mnunomobr.Item(cuentaobra).Visible = True
                leer_cat
                Mnunomobr.Item(cuentaobra).Caption = aa + LTrim(Str(maestro.O_1)) + " " + Entrada
            End If
        End If
    End If
    
End Sub

Sub checa_fecha(MiFecha, MiDía, Resta)
   MiDía = Weekday(MiFecha)
   If MiDía = 7 Then dia_pago = dia_pago - 1
   If MiDía = 1 Then dia_pago = dia_pago - 2
End Sub

Sub lin_che(empieza, termina)
    antes = Printer.FontSize
    anntes$ = Printer.FontName
    anchopapel = Printer.Height
    largopapel = Printer.Width
    Printer.Height = 10118.57
    Printer.Width = 12247.2
    Printer.Orientation = 1
    Printer.Font = "sans serif"
    Printer.FontSize = 10
    respuesta = MsgBox("Desea hacer pausa despues de imprimir cada cheque?", vbCritical + vbYesNo, "Impresion Cheques")
   
    If respuesta = vbYes Then pausa = 1 Else pausa = 0
        If SalidaDesdeVisor Then
            Close #8
            AbrirArchivoSalida "cheque.ajt", 8, Len(formajte)
            ExigirRegistroSalida 8, 1, Len(formajte), "cheque.ajt"
    Else
        apeajte
    End If

    Get #8, 1, formajte
   
    For r = empieza To termina
        If ConNom1.TextMatrix(r, 0) > "" Then
            numerillo = ConNom1.TextMatrix(r, 0)
            Get 2, numerillo, personal
            nombrecillo = RTrim(personal.nom) + " " + RTrim(personal.ape1) + " " + RTrim(personal.ape2)
        Else
            nombrecillo = ConNom1.TextMatrix(r, 1)
        End If
    
        For ppe = 1 To formajte.totr
            Select Case (ppe)
                Case formajte.fechar
                    Printer.Print Tab(formajte.fechac);
                    Printer.Print dia_pago; " DE "; RTrim$(mm(meselegido)); " de "; empresa.ao;
                Case formajte.benefr
                    Printer.Print Tab(formajte.benefc);
                    Printer.Print nombrecillo;
                    If ConNom1.TextMatrix(r, 10) <> "" Then sacale = ConNom1.TextMatrix(r, 10) Else sacale = 0
                        If SalidaDesdeVisor Then
                            operacion = ImporteVisor(ConNom1.TextMatrix(r, 20))
                            If operacion <= 0 Then
                                Err.Raise vbObjectError + 926, , "El empleado no tiene un importe positivo para cheque."
                            End If
                        Else
                            operacion = ConNom1.TextMatrix(r, 20) - sacale
                        End If
                    Printer.Print Tab(formajte.impnumc); Format(operacion, z2$)
                Case formajte.impletr
                    Printer.Print Tab(formajte.impletc);
                    gt_bi# = operacion
                    Dinero
                    Printer.Print Feria;
                Case formajte.concepr
                    Printer.Print Tab(formajte.concepc);
                    Printer.Print Label7.Caption; " "; comp_ti;
                Case formajte.inicopr
                    Printer.Print Tab(formajte.name);
                    Printer.Print "GASTOS A COMPROBAR";
                    Printer.Print Tab(formajte.debec);
                    Printer.Print Format(operacion, z2$)
                    Printer.Print Tab(formajte.name);
                    Printer.Print ConNom1.TextMatrix(r, 1)
                    Printer.Print Tab(formajte.name);
                    Printer.Print "BANCOS";
                    Printer.Print Tab(formajte.haberc); Format(operacion, z2$)
                    Printer.Print Tab(formajte.name); "CITIBANK"
                Case formajte.sumasr
                    Printer.Print Tab(formajte.debec);
                    Printer.Print Format(operacion, z2$);
                    Printer.Print Tab(formajte.haberc); Format(operacion, z2$);
                End Select
                    Printer.Print
        Next ppe
       
        If r < termina Then
            Rem Printer.NewPage
            If pausa = 1 Then
                     respuesta = MsgBox("Acomode papel antes de continuar", vbOKCancel + vbCritical + vbDefaultButton2, "Impresion cheques")
                If respuesta = vbOK Then
                        Rem nada
                    Else
                        r = termina
                        GoTo saltoimpre
            
                 End If
              End If
         End If
    Next r
     
saltoimpre:
   
   Close 8
   Printer.EndDoc
   Printer.Height = anchopapel
   Printer.Width = largopapel
   Printer.FontSize = antes
   Printer.FontName = anntes$
   Printer.FontBold = False
End Sub
Sub lin_rbo(empieza, termina)
On Error GoTo manejadorError:
    nomb_e$ = Printer.FontName
    tama_o = Printer.FontSize

    For r = empieza To termina
        li = r
        Printer.Orientation = 1
        For g = 1 To 2
            If ConNom1.TextMatrix(li, 0) <> "" Then regtro = ConNom1.TextMatrix(li, 0) Else regtro = 0
            If regtro > 0 Then
            recibo
            Printer.CurrentX = 0
            Printer.CurrentY = 0
            Get #2, regtro, personal
            Printer.ForeColor = 0
            Printer.FontName = "Arial"
            Printer.FontSize = 9
            Printer.FontBold = True
            ConNom1.Col = 1
            Printer.CurrentY = 380 + aumento(g)
            Printer.CurrentX = 30
            Printer.Print personal.RFC;
            Printer.CurrentX = 1900
            Printer.Print regtro; " "; ConNom1.TextMatrix(li, 1);
            Printer.CurrentX = 9820
            Printer.Print personal.imss
            Printer.CurrentY = 950 + aumento(g)
        
    For i = 2 To 20
        If i = 12 Then Printer.CurrentY = 950 + aumento(g): Printer.Print: Printer.Print
        ii = i
        If ConNom1.TextMatrix(li, ii) <> "" Then
            Select Case i
               Case 2
                    Printer.CurrentX = 200
                    If Not SalidaDesdeVisor Then
                        Printer.Print "Sueldo diario $"; Format(personal.ingr, z1$)
                    End If
                    Printer.CurrentX = 200
                    Printer.Print "Dias trabajados "; ConNom1.TextMatrix(li, ii)
               Case 3
                    Printer.CurrentX = 200
                    Printer.Print "Salario ";:
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 4250
                    Printer.Print "$";
                    Printer.CurrentX = 4300 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 4
                    Printer.CurrentX = 200
                    Printer.Print "Hs.Extras Normales ";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 4300 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 5
                    Printer.CurrentX = 200
                    If SalidaDesdeVisor Then
                        Printer.Print ConNom1.TextMatrix(0, 5); " ";
                    Else
                        Printer.Print "Aguinaldo ";
                    End If
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 4300 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 6
                    Printer.CurrentX = 200
                    If SalidaDesdeVisor Then
                        Printer.Print ConNom1.TextMatrix(0, 6); " ";
                    Else
                        Printer.Print "Participacion de utilidades ";
                    End If
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 4300 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 7
                    Printer.CurrentX = 200
                    If SalidaDesdeVisor Then
                        Printer.Print ConNom1.TextMatrix(0, 7); " ";
                    Else
                        Printer.Print "O.F. ";
                    End If
                    'Printer.Print "Compensacion ";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 4300 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 8
                    Printer.CurrentX = 200
                    Printer.Print "Prima vacacional ";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 4300 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 9
                    Printer.CurrentX = 200
                    Printer.Print "Otras ";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 4300 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 10
                    Printer.CurrentX = 200
                    Rem Printer.Print "Vales Desp.";
                    Printer.Print "Perc.exenta.";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 4300 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 11
                    Printer.CurrentY = 4400 + aumento(g)
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 4290
                    Printer.Print "$";
                    Printer.CurrentX = 4300 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 12
                    Printer.CurrentX = 5650
                    Printer.Print "I.S.P.T. ";:
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 9940
                    Printer.Print "$";
                    Printer.CurrentX = 9950 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 13
               
               Printer.CurrentX = 5650
               If empresa.ao < 2008 Then
                    Printer.Print "Cr. al salario ";
                    Else
                    Printer.Print "Sbdio.al Empleo ";
               End If
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 9940
                    Printer.Print "$";
                    Printer.CurrentX = 9950 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 14
                    Printer.CurrentX = 5650
                    Printer.Print "I.M.S.S.";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 9950 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 15
                    Printer.CurrentX = 5650
                    Printer.Print "Prestamos ";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 9950 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 16
                    Printer.CurrentX = 5650
                    Printer.Print "Fonacot ";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 9950 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 17
                    Printer.CurrentX = 5650
                    Printer.Print "Pension Alimenticia ";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 9950 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 18
                    Printer.CurrentX = 5650
                    Printer.Print "Otras(infonavit) ";
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 9950 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 19
                    Printer.CurrentX = 5650
                    Printer.CurrentY = 4400 + aumento(g)
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 9940
                    Printer.Print "$";
                    Printer.CurrentX = 9950 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
               Case 20
                    Printer.CurrentY = 4750 + aumento(g)
                    Printer.CurrentX = 10
                    Printer.Print LTrim$(Mid$(Label7.Caption, 1, 20));
                    Printer.CurrentX = 5500
                    If SalidaDesdeVisor Then
                        Printer.Print MiFecha;
                    Else
                            If SalidaDesdeVisor Then
                                Printer.Print MiFecha;
                            Else
                                Printer.Print dia_pago; " DE "; RTrim$(mm(meselegido)); " de "; empresa.ao;
                            End If
                    End If
                    Printer.CurrentX = 5650
                    colocar ancho2, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = 9940
                    Printer.Print "$";
                    Printer.CurrentX = 9950 + ancho2
                    Printer.Print ConNom1.TextMatrix(li, ii)
            End Select
        End If
    Next i
    
    End If
    Printer.CurrentY = 4400 + aumento(g) - 1500
    Printer.FontUnderline = True
    Printer.CurrentX = 5650
    If SalidaDesdeVisor Then
        If Not ExisteCMPVisor(regtro) Then
            Printer.Print "Sin complemento fiscal archivado."
            Printer.FontUnderline = False
            GoTo FinInformacionRecibo
        End If
    End If

    Get #14, regtro, nom_com

    Printer.Print "Datos Informativos : "
    Printer.FontUnderline = False
    Printer.CurrentX = 5650
    Printer.Print "ISR Retenido..";
    If SalidaDesdeVisor Then
        valor$ = Format$(ImporteVisor(ConNom1.TextMatrix(li, 12)), z1$)
    Else
        valor$ = Format((nom_com.ImpTot - nom_com.subapl), z1$)
    End If
    colocar ancho2, valor$, z1$
    Printer.CurrentX = 5650
    Printer.CurrentX = 8550 + ancho2
    Printer.Print valor$
    Printer.CurrentX = 5650
    If empresa.ao < 2008 Then
        Printer.Print "Cr.Sal.Aplic..";
        Else
        Printer.Print "Subdio E.Aplic..";
    End If
    valor$ = Format(nom_com.CreTot, z1$)
    colocar ancho2, valor$, z1$
    Printer.CurrentX = 8550 + ancho2
    Printer.Print Format(nom_com.CreTot, z1$)
    Printer.CurrentX = 5650
    If empresa.ao < 2008 Then
        Printer.Print "Cr.Sal.Pagado.";
        Else
        Printer.Print "Subdio.Pagado.";
    End If
    valor$ = Format(nom_com.CredNe, z1$)
    colocar ancho2, valor$, z1$
    Printer.CurrentX = 8550 + ancho2
    Printer.Print Format(nom_com.CredNe, z1$)
FinInformacionRecibo:
  Next g
    Printer.EndDoc

  Next r
   Printer.FontName = nomb_e
   Printer.FontSize = tama_o

Exit Sub
manejadorError:
    MsgBox (Err.Number & " " & Err.Description)

End Sub
Sub recibo()
On Error GoTo manejadorError
    nomb_e$ = Printer.FontName
    tama_o = Printer.FontSize
    Printer.FontName = "bodoni black"
    aumento(1) = 1000
    aumento(2) = 8500
 For i = 1 To 2
    Printer.ForeColor = 8421376
    Printer.FontTransparent = True
    Printer.FontSize = 10
    Printer.FontBold = True
    Printer.DrawWidth = 10
    Printer.Line (0, 0 + aumento(i))-(11200, 5000 + aumento(i)), , B: Rem cuadro general
    Printer.Line (0, 0 + aumento(i))-(11200, 314 + aumento(i)), , B: Rem cuadro rfc,nombre,imss
    Printer.Line (0, 315 + aumento(i))-(11200, 628 + aumento(i)), , B: Rem cuadro espacio rfc,nombre,imss
    Printer.Line (2300, 0 + aumento(i))-(2310, 628 + aumento(i)), , BF: Rem cuadro titulos percepciones, deducciones
    Printer.Line (9800, 0 + aumento(i))-(9810, 628 + aumento(i)), , BF:
    Printer.Line (0, 629 + aumento(i))-(11200, 942 + aumento(i)), , B:
    Printer.Line (4200, 630 + aumento(i))-(4210, 4685 + aumento(i)), , BF: Rem importe percepciones
    Printer.Line (5600, 630 + aumento(i))-(5610, 4685 + aumento(i)), , BF: Rem mitad
    Printer.Line (9800, 630 + aumento(i))-(9810, 5000 + aumento(i)), , BF: Rem importe deducciones
    Printer.Line (0, 4372 + aumento(i))-(11200, 4685 + aumento(i)), , B
    Printer.Line (0, 4686 + aumento(i))-(11200, 5000 + aumento(i)), , B
    Printer.CurrentX = 100
    Printer.CurrentY = 80 + aumento(i)
    Printer.Print " ";
    Rem Printer.ForeColor = 8421376
    Printer.ForeColor = 32896
    Printer.Print "Reg.Fed.Caus/CURP";
    Printer.CurrentX = 4000
    Printer.Print "N  o  m  b  r  e";
    Printer.CurrentX = 10000
    Printer.Print "Reg.IMSS"
    Printer.CurrentY = 650 + aumento(i)
    Printer.CurrentX = 1200
    Printer.Print "P e r c e p c i o n e s";
    Printer.CurrentX = 4500
    Printer.Print "Importe";
    Printer.CurrentX = 6600
    Printer.Print "D e d u c c i o n e s";
    Printer.CurrentX = 10000
    Printer.Print "Importe"
    Printer.CurrentY = 4700 + aumento(i)
    Printer.CurrentX = 3500
    Printer.Print "Fecha de pago: ";
    Printer.CurrentX = 8500
    Printer.Print "N  e  t  o"
    Printer.CurrentY = 5050 + aumento(i)
    antes = Printer.FontSize
    anntes$ = Printer.FontName
    Printer.ForeColor = 32896
    Printer.FontTransparent = True
    Printer.CurrentY = 2000 + aumento(i)
    Printer.FontBold = False
    Printer.FontSize = 40
    MideLetrero = Printer.TextWidth(RTrim(empresa.name))
    MaximoEspacio = Printer.ScaleWidth - 400
    If MideLetrero > (MaximoEspacio) Then Printer.FontSize = Int(MaximoEspacio * 40 / MideLetrero)
    Printer.CurrentX = 1
    pone = (MaximoEspacio) / 2 - (Printer.TextWidth(RTrim(empresa.name)) / 2)
    Printer.CurrentX = pone
    Printer.Print ; RTrim$(empresa.name);
    Printer.FontBold = True
    Printer.FontSize = 8
    Printer.CurrentY = 5050 + aumento(i)
    Printer.CurrentX = 50
    Printer.ForeColor = 8421376
    Printer.FontName = "Arial"
    Printer.FontSize = 8
    Printer.CurrentX = 50
    Printer.Print "Recibi de :"; empresa.name
    Printer.CurrentX = 50
    Printer.Print "la  cantidad  indicada  que  cubre  a  la   fecha el importe  de  mi  salario"
    Printer.CurrentX = 50
    Printer.Print "tiempo extra septimo dia y todas las percepciones a que tengo derecho"
    Printer.CurrentX = 50
    Printer.Print "sin que se me adeude alguna cantidad por otro concepto.";
    Printer.CurrentX = 7800
    Printer.FontSize = 10: Printer.Print "F i r m a"
    Printer.Line (4200, 630 + aumento(i))-(4210, 4685 + aumento(i)), , BF: Rem importe percepciones
    Printer.Line (5600, 630 + aumento(i))-(5610, 4685 + aumento(i)), , BF: Rem mitad
    Printer.Line (0, 5000 + aumento(i))-(11200, 5800 + aumento(i)), , B
    Printer.FontSize = antes
    Printer.FontName = anntes$
Next i
    GoTo Salida
Salida:
  Printer.FontName = nomb_e
   Printer.FontSize = tama_o

Exit Sub
manejadorError:
   
   MsgBox (Err.Number & Err.Description)
End Sub

Sub verifica(yavas)
' verifica si existe un monto en los ingresos
    If nomina.dias <> 0 Then yavas = 1
    If nomina.hs_nor <> 0 Then yavas = 1
    If nomina.hs_dbl <> 0 Then yavas = 1
    If nomina.hs_tri <> 0 Then yavas = 1
    If nomina.ispt <> 0 Then yavas = 1
    If nomina.crdsal <> 0 Then yavas = 1
    If nomina.imss <> 0 Then yavas = 1
    If nomina.sueldo <> 0 Then yavas = 1
    If nomina.hs_nor <> 0 Then yavas = 1
    If nomina.hs_dbl <> 0 Then yavas = 1
    If nomina.hs_tri <> 0 Then yavas = 1
    If nomina.viaticos <> 0 Then yavas = 1
    If nomina.pvac <> 0 Then yavas = 1
    If nomina.otras <> 0 Then yavas = 1
    If nomina.aguin <> 0 Then yavas = 1
    If nomina.ptu <> 0 Then yavas = 1
    If nomina.exentos <> 0 Then yavas = 1
    If nomina.prestamos <> 0 Then yavas = 1
    If nomina.fonacot <> 0 Then yavas = 1
    If nomina.telefono <> 0 Then yavas = 1
    If nomina.otraded <> 0 Then yavas = 1
  
End Sub

Sub eliminacion()
    antecol = ConNom1.Col
    anteren = ConNom1.Row
    conta1 = 0
    re = 0
        
    Do Until re = (limite)
        re = re + 1
        If (Trim(ConNom1.TextMatrix(re, 11)) = "") Then
            ConNom1.RemoveItem re
            re = re - 1
            limite = limite - 1
        End If
    Loop
        
    If anteren <= limite Then ConNom1.Row = anteren Else ConNom1.Row = limite
    If anteren < 1 Then ConNom1.Row = 1
    ConNom1.Col = antecol
    sumavert
End Sub
Sub tot_sub(fin)
     
     actual = Printer.CurrentY + 220
    If si_hay = 1 Then
            Printer.Line (0 + Aumento1, valtit)-(12200 + Aumento1, actual + 220), , B
            Printer.Line (0 + Aumento1, actual - 80)-(12200 + Aumento1, actual + 220), , B
    Else
            Printer.Line (0 + Aumento1, valtit)-(11400 + Aumento1, actual + 220), , B
            Printer.Line (0 + Aumento1, actual - 80)-(11400 + Aumento1, actual + 220), , B
    End If
     
     Printer.CurrentY = actual
     Printer.CurrentX = (120 * 5) + Aumento1
     Printer.Print Format(conta3, "###0");
     Printer.CurrentX = (120 * 10) + Aumento1
    
    If fin = 1 Then
        Printer.Print "Totales ";
    Else
        Printer.Print "Sub-totales ";
    End If
     retorno = 2040
     If si_hay = 1 Then
           fin_A = 10
           Else
           fin_A = 9
     End If
     For i1 = 1 To fin_A
      If (i1 = 4) Or (i1 = 9) Then retorno = retorno + 360
      Printer.CurrentX = retorno + (i1 * 7 * 120) + Aumento1
      If i1 > 1 Then
      If sum(i1) <> 0 Then
         valor$ = Format(Str$(sum(i1)), z1$)
         pone = 0: colocar pone, valor$, z1$
         Printer.CurrentX = Printer.CurrentX + pone
         Printer.Print valor$;
      End If
      End If
      Next i1
      Printer.Print: Printer.Print: Printer.Print
      If fin = 1 Then
        Printer.CurrentX = 420 * 5
        If Option2 = False Then
            Printer.Print "Percepciones : 1.Hs.Extras 2.O.F. 3.P.vacacional 4.Otras 5.Perc.exenta."
        Else
            Printer.Print "Percepciones :"; RTrim(Label7.Caption); " 2.O.F. 3.P.vacacional 4.Otras 5.Perc.exenta."
        End If
        Printer.CurrentX = 420 * 5
        Printer.Print "Deducciones  : 1.Prestamos 2.Fonacot 3.Pension Alimenticia 4.Otras "
      End If
End Sub
Sub hsextras()
    dato_ent = 0
    For he = 4 To 6:
        ii1 = he
        If ConNom1.TextMatrix(li, ii1) <> "" Then
            dato_ent = dato_ent + ConNom1.TextMatrix(li, ii1)
        End If
    Next he
    
    If dato_ent > 0 Then
        valor$ = Format(Str$(dato_ent), z1$)
        pone = 0: colocar pone, valor$, z1$
        Printer.CurrentX = 4560 + pone + Aumento1
        Printer.Print valor$; "(1)";
        sum(3) = sum(3) + dato_ent
        Detener = 1
    End If
       
End Sub
Sub lin_nom()
        
    sec(1) = 2: sec(2) = 3
    sec(3) = 4: sec(4) = 11
    sec(5) = 12: sec(6) = 13
    sec(7) = 14: sec(8) = 15
    sec(9) = 20
        
    Printer.CurrentX = (120 * 7) + Aumento1
    Printer.Print RTrim$(Mid$(ConNom1.TextMatrix(li, 1), 1, 27));
        
    conta3 = conta3 + 1
    conta = conta + 1
    retorno = 2040: gi = 1
    Detener = 0: PrincIngr = Printer.CurrentY
    Detener1 = 0: PrincDesc = Printer.CurrentY
      
    For i = 1 To 9
        ii = sec(i)
        If (i = 4) Or (i = 9) Then retorno = retorno + 360
            Printer.CurrentX = retorno + (i * 7 * 120) + Aumento1
            If i = 3 Then
                hsextras
            Else
                If ConNom1.TextMatrix(li, ii) <> "" Then
                    pone = 0: colocar pone, ConNom1.TextMatrix(li, ii), z1$
                    Printer.CurrentX = Printer.CurrentX + pone: Rem
                    Printer.Print ConNom1.TextMatrix(li, ii);
                    If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY
                    If i = 8 Then Printer.Print "(1)";: Detener1 = 1
                    If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY
                    If i = 9 Then
                        If si_hay = 1 Then
                          If IsNumeric(ConNom1.TextMatrix(li, 10)) Then
                             operacion = ConNom1.TextMatrix(li, ii) - ConNom1.TextMatrix(li, 10)
                             sum(10) = sum(10) + operacion
                             opera$ = Format(operacion, z2$)
                             pone = 0: colocar pone, opera$, z1$
                             Printer.CurrentX = Printer.CurrentX + pone
                             Printer.Print Format(operacion, z1$);
                             If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY
                             Else
                             operacion = ConNom1.TextMatrix(li, ii)
                             sum(10) = sum(10) + operacion
                             opera$ = Format(operacion, z2$)
                             pone = 0: colocar pone, opera$, z1$
                             Printer.CurrentX = Printer.CurrentX + pone
                             Printer.Print Format(operacion, z1$);
                             If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY

                           End If
                        End If
                    End If
                    sum(i) = sum(i) + ConNom1.TextMatrix(li, ii)
                End If
         End If
      Next i
        
        If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY
        If ((Detener = 1) And (Detener1 = 1)) Then
                Printer.Print: Detener1 = 0:
                If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY
                Detener = 0: PrincIngr = Printer.CurrentY
                PrincDesc = Printer.CurrentY
        End If
           
        If ((Detener = 1) And (Detener1 = 0)) Then
                Detener = 0: PrincDesc = Printer.CurrentY
                Printer.Print: PrincIngr = Printer.CurrentY
            
                If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY

        End If
        If ((Detener = 0) And (Detener1 = 1)) Then
                Detener1 = 0: PrincIngr = Printer.CurrentY
                Printer.Print: PrincDesc = Printer.CurrentY
                
                If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY
        End If
        
        retorno = PrincIngr
        Printer.CurrentY = retorno
        
        conta1 = 0: Detener = 1
      For i = 7 To 10
         ii = i
         If ConNom1.TextMatrix(li, ii) <> "" Then
            Detener = 0
            Printer.CurrentX = 4560 + Aumento1
            pone = 0: colocar pone, ConNom1.TextMatrix(li, ii), z1$
            Printer.CurrentX = Printer.CurrentX + pone
            Printer.Print ConNom1.TextMatrix(li, ii); "("; LTrim$(Str$(i - 5)); ")"
            
            If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY
            sum(3) = sum(3) + ConNom1.TextMatrix(li, ii)
            conta1 = conta1 + 1
        End If
       Next i
       actual = Printer.CurrentY
       If actual > M_aximo Then M_aximo = actual
       Printer.CurrentY = PrincDesc
       conta2 = 0: gi = 0
       
       For i = 16 To 18
         ii = gi + i
         
         If ConNom1.TextMatrix(li, ii) <> "" Then
            Detener = 0
            Printer.CurrentX = 9120 + Aumento1
            pone = 0: colocar pone, ConNom1.TextMatrix(li, ii), z1$
            Printer.CurrentX = Printer.CurrentX + pone
            Printer.Print ConNom1.TextMatrix(li, ii); "("; LTrim$(Str$(i - 14)); ")"
            
            If M_aximo < Printer.CurrentY Then M_aximo = Printer.CurrentY
            
            sum(8) = sum(8) + ConNom1.TextMatrix(li, ii)
            conta2 = conta2 + 1
        End If
        
        If conta2 > conta1 Then
                conta = conta + conta2
                conta1 = 0: conta2 = 0
                Else
                conta = conta + conta1
                conta1 = 0: conta2 = 0
        End If
        
        If M_aximo > Printer.CurrentY Then Printer.CurrentY = M_aximo
        
       Next i
       If Detener = 1 Then Detener = 0: Printer.Print
       If actual > Printer.CurrentY Then Printer.CurrentY = actual Else actual = Printer.CurrentY
       
End Sub
Sub impr_tit()
    fontviejo = Printer.FontSize
    Printer.FontSize = 10
    Printer.Print
    Printer.Print
    Printer.Print
    ancho1 = Int(Printer.TextWidth(RTrim$(empresa.name)) / 2)
    Printer.CurrentX = (45 * 120) - ancho1 + Aumento1
    Printer.Print empresa.name;
    Printer.Print
    ancho1 = Int(Printer.TextWidth(LTrim$(Label7.Caption) + comp_ti) / 2)
    ancho2 = (45 * 120) - ancho1
    Printer.CurrentX = ancho2 + Aumento1
    Printer.Print Label7.Caption; " "; comp_ti;
    Printer.CurrentX = (120 * 78) + Aumento1: hoja = hoja + 1
    Printer.Print "Hoja .... "; Format(hoja, "####0")
    
    If si_hay = 1 Then
        Printer.Line (0 + Aumento1, Printer.CurrentY)-(12200 + Aumento1, Printer.CurrentY + 50), , BF
        Else
        Printer.Line (0 + Aumento1, Printer.CurrentY)-(11400 + Aumento1, Printer.CurrentY + 50), , BF
    End If
    retorno = Printer.CurrentY
    valtit = Printer.CurrentY
    Printer.CurrentY = retorno
    Printer.FontSize = fontviejo
    Printer.Print
    Printer.CurrentX = (120 * 3) + Aumento1
    Printer.Print "No.";
    Printer.CurrentX = (120 * 10) + Aumento1
    Printer.Print " N o m b r e";
    Printer.CurrentX = (120 * 30) + Aumento1
    Printer.Print "P  E  R  C  E  P  C  I  O  N  E  S";
    Printer.CurrentX = (120 * 58) + Aumento1
    Printer.Print "D  E  D  U  C  C  I  O  N  E S"
    retorno = Printer.CurrentY
    Printer.CurrentY = retorno
    Printer.Print
    Printer.CurrentX = (120 * 28) + Aumento1
    Printer.Print "Dias T.";
    Printer.CurrentX = (120 * 34) + Aumento1
    Printer.Print " Sueldo";
    Printer.CurrentX = (120 * 42) + Aumento1
    Printer.Print "Otras Cl.";
    Printer.CurrentX = (120 * 51) + Aumento1
    Printer.Print "Total";
    Printer.CurrentX = (120 * 58) + Aumento1
    Printer.Print "I.S.P.T.";
    Printer.CurrentX = (120 * 66) + Aumento1
    If empresa.ao < 2008 Then
        Printer.Print "Cr.Sal.";
        Else
        Printer.Print "Subdio.";
    End If
    Printer.CurrentX = (120 * 73) + Aumento1
    Printer.Print "I.M.S.S.";
    Printer.CurrentX = (120 * 80) + Aumento1
    Printer.Print "Otras Cl.";
    Printer.CurrentX = (120 * 86) + Aumento1
    Printer.Print "Pago Neto";
    If si_hay = 1 Then
       Printer.CurrentX = (120 * 94) + Aumento1
       Printer.Print "  Cheque";
    End If
    Printer.Print
    If si_hay = 1 Then
        Printer.Line (0 + Aumento1, Printer.CurrentY)-(12200 + Aumento1, Printer.CurrentY + 50), , BF
        Else
        Printer.Line (0 + Aumento1, Printer.CurrentY)-(11400 + Aumento1, Printer.CurrentY + 50), , BF
    End If
    Printer.Print
End Sub

Sub ida()
    For i = 2 To 22
        ConNom1.Col = i
        If ConNom1.Text <> "" Then
            sum(i) = ConNom1.Text
        Else
            sum(i) = 0
        End If
    Next i
    
    ConNom1.Col = 0
    sum(0) = ConNom1.Text

End Sub
Sub ida_1()
    For i = 2 To 22: ConNom1.Col = i
        If ConNom1.Text <> "" Then
            sumv(i) = ConNom1.Text
        Else
            sumv(i) = 0
        End If
    Next i
    
ConNom1.Col = 0
sumv(0) = ConNom1.Text
End Sub
Sub regre()
         ConNom1.Col = 0
         ConNom1.Text = Format(sumv(0), "###0")
         ConNom1.Col = 1
         ConNom1.Text = compa$
         For i = 2 To 20: ConNom1.Col = i
            If sumv(i) <> 0 Then
              ConNom1.Text = Format(sumv(i), z1$)
              Else
              ConNom1.Text = ""
              End If
         Next i
         For i = 21 To 22: ConNom1.Col = i
            If sumv(i) <> 0 Then
              ConNom1.Text = sumv(i)
              Else
              ConNom1.Text = ""
            End If
         Next i
End Sub
Sub regre_1()
    ConNom1.Col = 0
    ConNom1.Text = Format(sum(0), "###0")
         For i = 2 To 20: ConNom1.Col = i
              If sum(i) <> 0 Then
              ConNom1.Text = Format(sum(i), z1$)
              Else
              ConNom1.Text = ""
              End If
         Next i
         For i = 21 To 22: ConNom1.Col = i
              If sum(i) <> 0 Then
              ConNom1.Text = Format(sum(i), z1$)
              Else
              ConNom1.Text = ""
              End If
         Next i

End Sub
Sub datoper()
On Error GoTo handler
      ruta = ConNom1.Col
      
    If ConNom1.Text = "" Then
        dato_ent = 0
    Else
        dato_ent = ConNom1.Text
    End If
    
      ConNom1.Col = 21: If ConNom1.Text <> "" Then si_impto = ConNom1.Text Else si_impto = 0
      ConNom1.Col = 22: If ConNom1.Text <> "" Then si_imss = ConNom1.Text Else si_imss = 0
      dato_sal = 0: rgtro = 0
      ConNom1.Col = 0
      
      If ConNom1.Text <> "" Then
          regtro = ConNom1.Text
          Get 2, regtro, personal
          Get 8, regtro, maestro
      End If
      ConNom1.Col = ruta

Exit Sub

handler:
Close 2: Close 8
    Open "personal.dno" For Random As 2 Len = Len(personal)
    Dm = LOF(2) / Len(personal)
    Open "maestro.dno" For Random As 8 Len = Len(maestro)
    ddm = LOF(8) / Len(maestro)
End Sub
Sub checanum(camcol, datoret As Currency)
   
   antecol = ConNom1.Col
   ConNom1.Col = camcol
   If ConNom1.Text = "" Then
      datoret = 0
   Else: datoret = ConNom1.Text
   End If
   
   ConNom1.Col = antecol
End Sub

Sub checar()
    If Not FilaCapturaValida() Then Exit Sub
    If Not PuedeEditarNominaActiva() Then Exit Sub
    datoper
    If regtro > 0 Then
    Select Case ConNom1.Col
         Case 2
              diat = dato_ent
              If diat > 0 Then
              ConNom1.Text = Format(diat, "##0.00")
              ConNom1.Col = 3
              ConNom1.Text = Format(diat * personal.ingr, z1$)
              Else
              ConNom1.Text = ""
              ConNom1.Col = 3
              ConNom1.Text = ""
              ConNom1.Col = 7
              ConNom1.Text = ""
              ConNom1.Col = 8
              ConNom1.Text = ""
              End If
           If personal.viat > 0 Then
              ConNom1.Col = 7
              ConNom1.Text = Format(diat * personal.viat, z1$)
           End If
           If personal.otras > 0 Then
              ConNom1.Col = 9
              ConNom1.Text = Format(diat * personal.otras, z1$)
           End If
           ConNom1.Col = ruta
         Case 3
              MsgBox "El sueldo se modifica editando su archivo de personal", vbCritical, "Captura de Nomina"
              Text2.Text = valcelant
         Case 4 To 6
              hs_ext = personal.ingr / 8
              
            If N_ormal = 0 Then
              Select Case ruta
                 Case 4 To 6
                    dato_sal = dato_ent * hs_ext
                    ConNom1.Col = ruta
                    ConNom1.Text = Format(dato_sal, z1$)
              End Select
            Else
              Select Case ruta
                 Case 4
                    dato_sal = dato_ent
                    ConNom1.Col = ruta
                    ConNom1.Text = Format(dato_sal, z1$)
                 Case 5
                    If N_ormal = 1 And ConNom1.Col = 5 Then
                        If dato_ent > exento Then
                            dato_sal = dato_ent - exento
                            ConNom1.TextMatrix(ConNom1.Row, 10) = Format(exento, z1)
                            Text2.Text = dato_sal
                            ConNom1.TextMatrix(ConNom1.Row, 5) = Format(dato_sal, z1)
                        Else
                            ConNom1.TextMatrix(ConNom1.Row, 10) = Format(dato_ent, z1)
                            Text2.Text = 0
                            ConNom1.TextMatrix(ConNom1.Row, 5) = Format(0, z1)
                        End If
                     End If
                 Case 6
                    Dim utilidad As Currency
                    
                    dato_sal = dato_ent
                    ConNom1.Col = ruta
                    ConNom1.Text = Format(dato_sal, z1$)
                    
                    utilidad = ConNom1.TextMatrix(ConNom1.Row, 6)
                    utilidad = utilidad - exento
                    ConNom1.TextMatrix(ConNom1.Row, 6) = Format(utilidad, z1)
                    ConNom1.TextMatrix(ConNom1.Row, 10) = Format(exento, z1)
                    
                    If utilidad < 0 Then
                        ConNom1.TextMatrix(ConNom1.Row, 6) = Format(0.01, z1)
                        ConNom1.TextMatrix(ConNom1.Row, 10) = Format(dato_sal, z1)
                    End If
                 End Select
           End If
         
         Case 7, 9
              aoingr = Val(Mid$(personal.fal, 7, 4))
              If aoingr < 1900 Then
                  antig = 1
                  Else
                  antig = CalcularAntiguedad(personal.fal)
              End If
               facto = 0
               factor antig, facto
               
               dato_sal = 0
               checanum 2, dato_sal
               Select Case ruta
                  Case 7
                     If dato_ent = 0 Or dato_sal = 0 Then
                        personal.viat = 0
                        Else
                        personal.viat = dato_ent / dato_sal
                      End If
                  Case 9
                     If dato_ent = 0 Or dato_sal = 0 Then
                        personal.otras = 0
                        Else
                        personal.otras = dato_ent / dato_sal
                      End If
               End Select
               
               personal.integrado = (personal.ingr * facto) + personal.viat + personal.otras
               If personal.integrado > (empresa.sm * 25) Then personal.integrado = (empresa.sm * 25)
               MsgBox "El salario integrado en el archivo de personal fue cambiado", vbexclamacion
               Put 2, regtro, personal
               ConNom1.Col = ruta: ConNom1.Text = Format(dato_ent, z1$)
               Case 12
               respuesta = MsgBox("Si modifica esta celda ya no se efectuara el calculo de la retencion", vbYesNo + vbExclamation + vbDefaultButton2, "Mensaje de Nomina")
               If respuesta = vbYes Then
                        si_impto = 1
                        ConNom1.Text = Format(dato_ent, z1$)
                        ConNom1.Col = 21: ConNom1.Text = 1
                        ConNom1.Col = 13: ConNom1.Text = ""
                        ConNom1.Col = ruta
                        Else
                        si_impto = 0
                        ConNom1.Col = 21: ConNom1.Text = 1
                        ConNom1.Col = ruta
                        ConNom1.Text = Format(valcelant, z1$)
               End If
               Case 13
               respuesta = MsgBox("Si modifica esta celda ya no se efectuara el calculo de la retencion", vbYesNo + vbExclamation + vbDefaultButton2, "Mensaje de Nomina")
               If respuesta = vbYes Then
                        si_impto = 1
                        ConNom1.Text = Format(dato_ent, z1$)
                        ConNom1.Col = 21: ConNom1.Text = 1
                        ConNom1.Col = 12: ConNom1.Text = ""
                        ConNom1.Col = ruta
                        Else
                        si_impto = 0
                        ConNom1.Col = 21: ConNom1.Text = 0
                        ConNom1.Col = ruta
                        ConNom1.Text = Format(valcelant, z1$)
               End If
               Case 14
               respuesta = MsgBox("Si modifica esta celda ya no se efectuara el calculo de la retencion", vbYesNo + vbExclamation + vbDefaultButton2, "Mensaje de Nomina")
               If respuesta = vbYes Then
                        si_imss = 1
                        ConNom1.Text = Format(dato_ent, z1$)
                        ConNom1.Col = 22: ConNom1.Text = 1
                        ConNom1.Col = ruta
                        Else
                        si_imss = 0
                        ConNom1.Col = 22: ConNom1.Text = 0
                        ConNom1.Col = ruta
                        ConNom1.Text = Format(valcelant, z1$)
               End If
               Case 24
                    Close 12
                    
                    Open "bnxcla.dno" For Random As 12 Len = Len(Clbnx)
                    fincl = LOF(12) / Len(Clbnx)
                    If fincl < 1 Then
                    
                        For W = 1 To Dm: Get 12, W, Clbnx
                            Clbnx.Q1 = "0"
                            Put 12, W, Clbnx
                        Next W
                    End If
                     If ConNom1.Text = "" Then
                        Clbnx.Q1 = 0
                        Else
                        Clbnx.Q1 = LTrim(ConNom1.Text)
                    End If
                    regtro = ConNom1.TextMatrix(ConNom1.Row, 0)
                    Put 12, regtro, Clbnx
                    Close 12
               Case Else
               ConNom1.Col = ruta
               If dato_ent <> 0 Then
                    ConNom1.Text = Format(dato_ent, z1$)
                    Else
                    ConNom1.Text = ""
               End If
               End Select
        If ConNom1.TextMatrix(ConNom1.Row, 23) = "1" Then si_imss = 1
        li = ConNom1.Row
        
        sumah si_impto, si_imss
        
   End If
   
   Exit Sub
Rem manejador:
    Rem MsgBox (Err.Description)
End Sub

Sub sumavert()
Dim Vw As Integer
    ProgressBar1.Min = 0: ProgressBar1.Max = ConNom1.Rows: ProgressBar1.Value = 0: ProgressBar1.Visible = True
    colanti = ConNom1.Col: renati = ConNom1.Row
    sum(1) = 0: sum(2) = 0: sum(3) = 0: Vw = 0
    
    For late = 3 To 20
        sumv(late) = 0
    Next late
        
    For li = 1 To limite: Vw = Vw + 1
        ProgressBar1.Value = li
        ConNom1.Row = li
        For late = 3 To 20
            ii = late
            If ConNom1.TextMatrix(li, ii) <> "" Then
                sumv(late) = sumv(late) + ConNom1.TextMatrix(li, ii)
            End If
        Next late
    Next li
    
    li = limite + 1
    ConNom1.TextMatrix(li, 1) = "Empleados... " + Str(Vw) + " S u m a s ....."
    
    For late = 3 To 20
        ii = late
        If sumv(late) <> 0 Then
            ConNom1.TextMatrix(li, ii) = Format(sumv(late), z1$)
        Else
            ConNom1.TextMatrix(li, ii) = ""
        End If
    Next late
    
    ConNom1.Col = colanti: ConNom1.Row = renati
    ProgressBar1.Visible = False
End Sub

Sub sumah(si_impto1 As Integer, si_imss1 As Integer)
    sum(1) = 0
    sum(2) = 0
    sum(3) = 0
    colanti = ConNom1.Col
    
    For late = 3 To 9
        If ConNom1.TextMatrix(li, late) <> "" Then
            sum(1) = sum(1) + ConNom1.TextMatrix(li, late)
        End If
    Next late
    
    rgtro = ConNom1.TextMatrix(li, 0)
    
    Acum_Doble
    
    If si_impto1 = 0 Then
        impto = 0
        cr_sal = 0
        If cal_anual = 0 Then
            If sum(1) > 0 Then
                impto = 0
                calculoRetencion sum(1), impto, 1, regtro
            End If
        Else
            aoalta = Val(Mid(personal.fal, 7, 4))
            If (aoalta = empresa.ao) And (Tot_dias < 330) Then
                impto = 0
                calculoRetencion sum(1), impto, 1, regtro
            Else
                rgtro = ConNom1.TextMatrix(li, 0)
                aoalta = Val(Mid(personal.fal, 7, 4))
                If (aoalta = empresa.ao) And (Tot_dias < 330) Then
                    impto = 0
                    calculoRetencion sum(1), impto, 1, regtro
                Else
                    impto = 0
                    calc_anual sum(1), impto, 1
                    If impto < 0 And ArAcum.DImpret > 0 Then GoTo BRTodo
                End If
            End If
        End If
        
BRTodo:
        If impto <> 0 And Option3 = True Then
            ConNom1.TextMatrix(li, 12) = Format(impto, z1$)
        Else
            ConNom1.TextMatrix(li, 12) = Format(impto, z1$)
            If Tot_dias > 330 And cal_anual = 1 Then
            GoTo saltaAnual:
        End If
            
            If impto <> 0 And Option4 = True Then
                mesNomina1 = Trim(Left(Combo1.Text, 3))
                AñoNomina1 = Right(Trim(Label7.Caption), 4)
                Close 39
                Open CStr(Trim(Form1.Dir1)) + "\" + mesNomina1 + "1" + AñoNomina1 + ".NOM" For Random As 39 Len = Len(nomina)
                Get 39, regtro, nomina
                ImpuestoAnteriorRetenido = nomina.ispt
                ConNom1.TextMatrix(li, 12) = Format((impto - ImpuestoAnteriorRetenido), z1$)
                Close 39
            End If
saltaAnual:
        End If
        If impto = 0 Then ConNom1.TextMatrix(li, 12) = ""
    
    End If
    
    If si_imss1 = 0 Then
        checanum 2, dato_sal
        If IsNumeric(ConNom1.TextMatrix(li, 2)) Then
            diaseg = ConNom1.TextMatrix(li, 2)
        End If
        seguro = 0
        If IsNumeric(ConNom1.TextMatrix(li, 8)) Then
            p_vacacional = ConNom1.TextMatrix(li, 8)
        Else
            p_vacacional = 0
        End If
        
        inte_grar
        
        personal.integrado = integrado
        ' calcula el imss
        imss personal.integrado, seguro, diaseg
        
        ConNom1.TextMatrix(li, 14) = Format(seguro, z1$)
        If seguro = 0 Then ConNom1.TextMatrix(li, 14) = ""
    End If
    
    ' CALCULO ESPECIAL ****************************************************
    ' *********************************************************************
    If ConNom1.TextMatrix(li, 23) = "1" Then
        normal_1 = (sum(1) / 365 * 30.4)
        If (normal_1 > 0) And (ConNom1.TextMatrix(li, 21) = "0") Then
            rgtro = ConNom1.TextMatrix(li, 0)
            Get #2, regtro, personal
            Normal = personal.ingr * 30
            DifImptos.CalcDoble = 0
            
            ' Funcion calcula mensual
            calculo_compl2 Normal, impto, 1
            
            DifImptos.ImpTIni = nom_com.ImpTot
            DifImptos.SubAIni = nom_com.subapl
            DifImptos.SubNIni = nom_com.subNap
            impto_1 = impto
            normal_2 = normal_1 + Normal
            impto = 0
            calculo_compl2 normal_2, impto, 1
            impto_2 = impto
            
            If (impto_1 = 0) And (impto_2 > 0) Then
                DifImptos.CalcDoble = 1
                ' Funcion que hace el calculo anual dos
                calculo_compl2 Normal, impto, 1
                DifImptos.CalcDoble = 0
                impto_1 = impto + creere
                DifImptos.ImpTIni = nom_com.ImpTot
                DifImptos.SubAIni = nom_com.subapl
                DifImptos.SubNIni = nom_com.subNap
            End If
            
            DifImptos.ImpTFin = nom_com.ImpTot
            DifImptos.SubAFin = nom_com.subapl
            DifImptos.SubNFin = nom_com.subNap
            DifImptos.ImpTIni = 0
            DifImptos.SubAIni = 0
            DifImptos.SubNIni = 0
            impto_3 = impto_2 - impto_1
            
            porc_apli = CCur((impto_3 / normal_1))
            impto = sum(1) * porc_apli
            
            If impto < 0 Then impto = 0
            nom_com.ImpTot = impto
            nom_com.subapl = 0
            nom_com.subNap = 0
            Put 14, regtro, nom_com
            ConNom1.TextMatrix(li, 12) = Format(impto, z1$)
        Else
            
            If impto < 0 Then impto = 0
            nom_com.ImpTot = impto
            nom_com.subapl = 0
            nom_com.subNap = 0
            Put 14, regtro, nom_com

        End If
        ConNom1.TextMatrix(li, 13) = ""
        ConNom1.TextMatrix(li, 14) = ""
    End If
    ConNom1.Col = 10

    'Integrar percepcion exenta
    If IsNumeric(ConNom1.TextMatrix(li, 10)) Then
        sum(1) = sum(1) + CCur(ConNom1.TextMatrix(li, 10))
    End If
    If sum(1) Then
        ConNom1.TextMatrix(li, 11) = Format(sum(1), z1$)
    Else
        ConNom1.TextMatrix(li, 11) = ""
    End If
    For late = 12 To 18
        If ConNom1.TextMatrix(li, late) <> "" Then
            sum(2) = sum(2) + ConNom1.TextMatrix(li, late)
        End If
    Next late
    If sum(2) <> 0 Then
        ConNom1.TextMatrix(li, 19) = Format(sum(2), z1$)
    Else
        ConNom1.TextMatrix(li, 19) = ""
    End If
    sum(3) = sum(1) - sum(2)
    If sum(3) <> 0 Then
        ConNom1.TextMatrix(li, 20) = Format(sum(3), z1$)
    Else
        ConNom1.TextMatrix(li, 20) = ""
    End If
    ConNom1.Col = colanti
End Sub

Sub inte_grar()
     aoingr = Val(Mid$(personal.fal, 7, 4))
     If aoingr < 1900 Then
        Select Case aoingr
           Case Is > 50
           aoingr = aoingr + 1900
           Case Else
           aoingr = aoingr + 2000
        End Select
        antig = CalcularAntiguedad(personal.fal)
        Else
        antig = CalcularAntiguedad(personal.fal)
     End If
     
     facto = 0
     factor antig, facto
     
      exe_nto = 0
     If IsNumeric(ConNom1.TextMatrix(li, 10)) Then
            exe_nto = ConNom1.TextMatrix(li, 10) - (empresa.sm * diaseg * 0.4)
            If exe_nto < 0 Then exe_nto = 0
                    
     End If
     If diaseg > 0 Then
        Dim viat_per As Currency
        Dim otras_per As Currency
        
        viat_per = 0
        otras_per = 0
        If IsNumeric(ConNom1.TextMatrix(li, 7)) Then viat_per = ConNom1.TextMatrix(li, 7)
        If IsNumeric(ConNom1.TextMatrix(li, 9)) Then otras_per = ConNom1.TextMatrix(li, 9)
        
        Dim base_integ As Currency
        base_integ = sum(1) - viat_per - otras_per - p_vacacional + exe_nto
        
        integrado = (base_integ / diaseg * facto) + (viat_per / diaseg) + (otras_per / diaseg)
        If personal.integrado > (empresa.sm * 25) Then personal.integrado = (empresa.sm * 25)
        personal.integrado = integrado
        Put 2, regtro, personal
     End If
     
End Sub

Private Sub LeerCuentaBanamex(ByVal idEmpleado As Long)

    Dim totalRegistros As Long

    'Limpiar informacion del empleado anterior
    Clbnx.Q1 = ""
    
    If idEmpleado < 1 Then Exit Sub
    totalRegistros = LOF(12) \ Len(Clbnx)

    'Recuperar solamente posiciones existentes
    If idEmpleado <= totalRegistros Then

        Get #12, idEmpleado, Clbnx

        'Limpiar posiciones completamente vacias
        If Trim$(Replace(Clbnx.Q1, vbNullChar, "")) = "" Then
            Clbnx.Q1 = ""
        End If

    End If

End Sub

Sub carganom()
    ingresos = 0
    deducciones = 0
    neto = 0

    ' Nombre completo del empleado
    ConNom1.TextMatrix(ConNom1.Row, 1) = RTrim$(personal.ape1) + " " + RTrim$(personal.ape2) + " " + RTrim$(personal.nom)
    li = ConNom1.Row: ii = 2
    If nomina.dias <> 0 Then ConNom1.TextMatrix(li, 2) = Format(nomina.dias, "##0.00") Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 2 Dias
    If nomina.sueldo <> 0 Then ConNom1.TextMatrix(li, 3) = Format(nomina.sueldo, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 3 Sueldo
    If nomina.hs_nor <> 0 Then ConNom1.TextMatrix(li, 4) = Format(nomina.hs_nor, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 4 Horas Normales
    
    If N_ormal = 1 Then
        If nomina.aguin <> 0 Then ConNom1.TextMatrix(li, 5) = Format(nomina.aguin, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    Else
        If nomina.hs_dbl <> 0 Then ConNom1.TextMatrix(li, 5) = Format(nomina.hs_dbl, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    End If
    ii = ii + 1: Rem 5 Horas dobles
   
    If N_ormal = 1 Then ' **********************  AQUI VA EL PTU EN LUGAR DE HORAS EXTRAS TRIPLES  *****************
       If nomina.ptu <> 0 Then ConNom1.TextMatrix(li, 6) = Format(nomina.ptu, z1$) Else ConNom1.TextMatrix(li, ii) = ""
       Else
       If nomina.hs_tri <> 0 Then ConNom1.TextMatrix(li, 6) = Format(nomina.hs_tri, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    End If
    ii = ii + 1: Rem 6 Horas Triples / si es especial van las utilidades
    
    If nomina.viaticos <> 0 Then ConNom1.TextMatrix(li, 7) = Format(nomina.viaticos, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 7 Viaticos
     
    If nomina.pvac <> 0 Then ConNom1.TextMatrix(li, 8) = Format(nomina.pvac, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 8 prima vacacional
    
    If nomina.otras <> 0 Then ConNom1.TextMatrix(li, 9) = Format(nomina.otras, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 9 Otras percepciones
    
    If nomina.exentos <> 0 Then ConNom1.TextMatrix(li, 10) = Format(nomina.exentos, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 10 Percepción exenta
    
    ingresos = nomina.sueldo + nomina.hs_nor + nomina.hs_dbl + nomina.hs_tri + nomina.aguin + nomina.ptu + nomina.viaticos + nomina.pvac + nomina.otras + nomina.exentos
    
    If ingresos <> 0 Then
        ConNom1.TextMatrix(li, 11) = Format(ingresos, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If
    ii = ii + 1: Rem 11 Suma de los ingresos
    
    If nomina.ispt <> 0 Then ConNom1.TextMatrix(li, 12) = Format(nomina.ispt, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 12 Impuesto
    
    If nomina.crdsal <> 0 Then ConNom1.TextMatrix(li, 13) = Format(nomina.crdsal, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 13 Subsidio para el empleo
    
    If nomina.imss <> 0 Then ConNom1.TextMatrix(li, 14) = Format(nomina.imss, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 14 Seguro social
    
    If nomina.prestamos <> 0 Then ConNom1.TextMatrix(li, 15) = Format(nomina.prestamos, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 15 Prestamos infonavit, etc
    
    If nomina.fonacot <> 0 Then ConNom1.TextMatrix(li, 16) = Format(nomina.fonacot, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 16 Fonacot
    
    If nomina.telefono <> 0 Then ConNom1.TextMatrix(li, 17) = Format(nomina.telefono, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 17 Pension alimenticia
    
    If nomina.otraded <> 0 Then ConNom1.TextMatrix(li, 18) = Format(nomina.otraded, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    ii = ii + 1: Rem 18 Infonavit
    
    deducciones = nomina.crdsal + nomina.ispt + nomina.imss + nomina.prestamos + nomina.fonacot + nomina.telefono + nomina.otraded
    If deducciones <> 0 Then ConNom1.TextMatrix(li, 19) = Format(deducciones, z1$) Else ConNom1.TextMatrix(li, ii) = ""
     ii = ii + 1: Rem 19 Total deducciones
     
    neto = ingresos - deducciones
    If neto <> 0 Then ConNom1.TextMatrix(li, 20) = Format(neto, z1$) Else ConNom1.TextMatrix(li, ii) = ""
    Rem 20 Neto
    
    ' _____________________________________ No visibles
    ConNom1.TextMatrix(li, 21) = 0
    ConNom1.TextMatrix(li, 22) = 0
    ConNom1.TextMatrix(li, 23) = 0
    
    If N_ormal = 1 Then ConNom1.TextMatrix(ConNom1.Row, 23) = "1":
    
    ' _____________________________________ No visibles
    
    locobra
    LeerCuentaBanamex regtro

    If Trim$(Clbnx.Q1) <> "" Then
        ConNom1.TextMatrix(li, 24) = " " & Clbnx.Q1
    Else
        ConNom1.TextMatrix(li, 24) = ""
    End If

    Rem 24 Cuenta de banco
End Sub
Sub define()
   
   ConNom1.Font = "Arial": ConNom1.Font.Size = 8: ConNom1.Font.Bold = True
   
   ConNom1.Row = 0
   ConNom1.Col = 0: ConNom1.CellAlignment = 4: ConNom1.ColWidth(0) = 600: ConNom1.Text = "No."
   ConNom1.Col = 1: ConNom1.CellAlignment = 4: ConNom1.ColWidth(1) = 3500: ConNom1.Text = "Nombre"
   ConNom1.Col = 2: ConNom1.CellAlignment = 4: ConNom1.ColWidth(2) = 1200: ConNom1.Text = "dias T."
   ConNom1.Col = 3: ConNom1.CellAlignment = 4: ConNom1.ColWidth(3) = 1200: ConNom1.Text = "Sueldo"
   ConNom1.Col = 4: ConNom1.CellAlignment = 4: ConNom1.ColWidth(4) = 1200: ConNom1.Text = "hs.Norm."
   ConNom1.Col = 5: ConNom1.CellAlignment = 4: ConNom1.ColWidth(5) = 1200
    
    If N_ormal = 0 Then
        ConNom1.Text = "hs.Dobles"
    Else
        ConNom1.Text = "Aguinaldo"
    End If
    
    ConNom1.Col = 6: ConNom1.CellAlignment = 4: ConNom1.ColWidth(6) = 1200
    
    If N_ormal = 0 Then
        ConNom1.Text = "hs.Triples"
    Else
        ConNom1.Text = "Ptu"
    End If
    
    If N_ormal = 0 Then
        ConNom1.Col = 7: ConNom1.CellAlignment = 4: ConNom1.ColWidth(7) = 1200: ConNom1.Text = "O.F."
    Else
        ConNom1.Col = 7: ConNom1.CellAlignment = 4: ConNom1.ColWidth(7) = 1200: ConNom1.Text = "Premio punt."
    End If
   
    ConNom1.Col = 8: ConNom1.CellAlignment = 4: ConNom1.ColWidth(8) = 1200: ConNom1.Text = "P.Vacac."
    ConNom1.Col = 9: ConNom1.CellAlignment = 4: ConNom1.ColWidth(9) = 1200: ConNom1.Text = "Otras"
    ConNom1.Col = 10: ConNom1.CellAlignment = 4: ConNom1.ColWidth(10) = 1200: ConNom1.Text = "Perc.exenta."
    ConNom1.Col = 11: ConNom1.CellAlignment = 4: ConNom1.ColWidth(11) = 1200: ConNom1.Text = "Tot.Ingr."
    ConNom1.Col = 12: ConNom1.CellAlignment = 4: ConNom1.ColWidth(12) = 1200: ConNom1.Text = "Ispt"
    ConNom1.Col = 13: ConNom1.CellAlignment = 4: ConNom1.ColWidth(13) = 1200: ConNom1.Text = "Sub.P/Empl."
    ConNom1.Col = 14: ConNom1.CellAlignment = 4: ConNom1.ColWidth(14) = 1200: ConNom1.Text = "Imss"
    ConNom1.Col = 15: ConNom1.CellAlignment = 4: ConNom1.ColWidth(15) = 1200: ConNom1.Text = "Prestamos"
    ConNom1.Col = 16: ConNom1.CellAlignment = 4: ConNom1.ColWidth(16) = 1200: ConNom1.Text = "Fonacot"
    ConNom1.Col = 17: ConNom1.CellAlignment = 4: ConNom1.ColWidth(17) = 1200: ConNom1.Text = "Pension Alimenticia"
    ConNom1.Col = 18: ConNom1.CellAlignment = 4: ConNom1.ColWidth(18) = 1200: ConNom1.Text = "Infonavit"
    ConNom1.Col = 19: ConNom1.CellAlignment = 4: ConNom1.ColWidth(19) = 1200: ConNom1.Text = "Tot.Deduc"
    ConNom1.Col = 20: ConNom1.CellAlignment = 4: ConNom1.ColWidth(20) = 1200: ConNom1.Text = "Neto"
    ConNom1.Col = 21: ConNom1.ColWidth(21) = 0: Rem  ConNom1.Text = "Neto"
    ConNom1.Col = 22: ConNom1.ColWidth(22) = 0: Rem  ConNom1.Text = "Neto"
    ConNom1.Col = 23: ConNom1.ColWidth(23) = 0: Rem  ConNom1.Text = "Neto"
    ConNom1.Col = 24: ConNom1.CellAlignment = 4: ConNom1.ColWidth(24) = 2400: ConNom1.Text = "Banamex"
End Sub
Sub genenom(gg)
    sum(1) = 0
    sum(2) = 0
    ConNom1.Font.Size = 8
    ConNom1.Font.Bold = True
    li = ConNom1.Row
    ii = 0
    
    ConNom1.TextMatrix(li, 0) = Format(gg, "###0")
    ConNom1.TextMatrix(li, 1) = RTrim$(personal.ape1) + " " + RTrim$(personal.ape2) + " " + RTrim$(personal.nom)
    ConNom1.TextMatrix(li, 2) = Format(diat, "###0.00")
    ConNom1.TextMatrix(li, 3) = Format((personal.ingr * diat), z1$): sum(1) = sum(1) + (personal.ingr * diat)
       
    If personal.viat > 0 Then
        ConNom1.TextMatrix(li, 7) = Format((personal.viat * diat), z1$)
        sum(1) = sum(1) + (personal.viat * diat)
    End If
    
    If personal.otras > 0 Then
        ConNom1.TextMatrix(li, 9) = Format((personal.otras * diat), z1$)
        sum(1) = sum(1) + (personal.otras * diat)
    End If
    
    ConNom1.TextMatrix(li, 11) = Format(sum(1), z1$)
    
    Acum_Doble
    
    If cal_anual = 0 Then
        impto = 0
        calculoRetencion sum(1), impto, 1, regtro
    Else
        rgtro = ConNom1.TextMatrix(li, 0)
        aoalta = Val(Mid(personal.fal, 7, 4))
        If (aoalta = empresa.ao) And (Tot_dias < 330) Then
            impto = 0
            calculoRetencion sum(1), impto, 1, regtro
        Else
            impto = 0: calc_anual sum(1), impto, 1
        End If
    End If
        
    If ArAcum.DImpret > 0 And impto < 0 Then
        crd_sal = 0
    Else
        If impto < 0 Then
            crd_sal = impto: impto = 0
        Else
            crd_sal = 0
        End If
    End If
       
    diaseg = diat: integrado = personal.integrado
    seguro = 0
        
    If ConNom1.TextMatrix(li, 8) > "" Then
        p_vacacional = ConNom1.TextMatrix(li, 8)
    Else
        p_vacacional = 0
    End If
    
    imss integrado, seguro, diaseg
       
    If impto <> 0 Then
        ConNom1.TextMatrix(li, 12) = Format(impto, z1$)
        sum(2) = sum(2) + impto
    Else
        ConNom1.TextMatrix(ConNom1.Row, 12) = ""
    End If
    
    If crd_sal <> 0 Then
        ConNom1.TextMatrix(li, 13) = Format(crd_sal, z1$)
        sum(2) = sum(2) + crd_sal
    Else
        ConNom1.TextMatrix(ConNom1.Row, 13) = ""
    End If
    
    If seguro > 0 Then
        ConNom1.TextMatrix(li, 14) = Format(seguro, z1$)
        sum(2) = sum(2) + seguro
    Else
        ConNom1.TextMatrix(ConNom1.Row, 14) = ""
    End If
    
    sum(3) = sum(1) - sum(2)
    ConNom1.TextMatrix(li, 19) = Format(sum(2), z1$)
    ConNom1.TextMatrix(li, 20) = Format(sum(3), z1$)
    ConNom1.TextMatrix(li, 21) = 0
    ConNom1.TextMatrix(li, 22) = 0
       
    If diat = 0 Then
        ConNom1.TextMatrix(li, 23) = 1
    Else
        ConNom1.TextMatrix(li, 23) = 0
    End If
       
    LeerCuentaBanamex regtro

    If Trim$(Clbnx.Q1) <> "" Then
        ConNom1.TextMatrix(li, 24) = " " & Clbnx.Q1
    Else
        ConNom1.TextMatrix(li, 24) = ""
    End If

    locobra

End Sub

Private Function AvisoExentosCFDI() As String

    Dim fila As Long
    Dim columna As Long
    Dim conceptos As Integer
    Dim importe As Currency

    AvisoExentosCFDI = ""

    If N_ormal <> 0 Then Exit Function

    For fila = 1 To limite
        If Val(ConNom1.TextMatrix(fila, 0)) > 0 Then
            If IsNumeric(ConNom1.TextMatrix(fila, 10)) Then
                If CCur(ConNom1.TextMatrix(fila, 10)) > 0 Then
                    conceptos = 0
                    For columna = 7 To 9
                        If IsNumeric(ConNom1.TextMatrix(fila, columna)) Then
                            importe = CCur(ConNom1.TextMatrix(fila, columna))
                            If importe > 0 Then
                                conceptos = conceptos + 1
                            End If
                        End If
                    Next columna
                    If conceptos > 1 Then
                        AvisoExentosCFDI = "Existen empleados con mas de un concepto de percepcion." & vbCrLf & "Realice manualmente la distribucion de las percepciones exentas en la plantilla de CFDI."
                        Exit Function
                    End If
                End If
            End If
        End If
    Next fila
End Function
Private Sub archnom_Click(Index As Integer)
    Dim avisoCFDI As String
    Dim mensajeArchivo As String
    Dim plazo As String
    Dim datosControl As ControlFechaNomina
    Dim registrosArchivo As Long
    Dim filaValidacion As Long
    Dim registroValidacion As Long

    If Not PuedeEditarNominaActiva() Then
        MsgBox "La nomina ya no permite modificaciones.", vbInformation, "Captura de Nomina"
        Exit Sub
    End If

    If LeerControlNomina(mRutaNominaActiva, datosControl) <> 1 Then
        Exit Sub
    End If

    Text4.Text = ""

    Close #6

    Dm = LOF(2) / Len(personal)

    Open mRutaNominaActiva For Random Access Read Write As #6 Len = Len(nomina)

    nm = LOF(6) / Len(nomina)
    
        'Conservar registros de la nomina existente
    If nm > 0 Then
        registrosArchivo = nm
    Else
        registrosArchivo = Dm
    End If

    'Validar registros antes de escribir
    For filaValidacion = 1 To limite
        If IsNumeric(ConNom1.TextMatrix(filaValidacion, 0)) Then
            registroValidacion = CLng(ConNom1.TextMatrix(filaValidacion, 0))
            If registroValidacion < 1 Or registroValidacion > registrosArchivo Then
                MsgBox "Existen registros que no pertenecen a esta nomina.", vbExclamation, "Captura de Nomina"
                Exit Sub
            End If
        End If
    Next filaValidacion
    
    colanti = ConNom1.Col
    renati = ConNom1.Row
    ConNom1.Col = 0
    ConNom1.Row = 1
    
    For f = 1 To registrosArchivo
        'No modificar registros omitidos durante la reapertura
        If Not mRegistrosOmitidos Is Nothing Then
            If mRegistrosOmitidos.Exists(CStr(f)) Then
                GoTo SiguienteRegistroInicial
            End If
        End If
     nomina.dias = 0: nomina.hsnor = 0: nomina.hs_no = 0
     nomina.hs_nor = 0: nomina.hs_dbl = 0: nomina.hs_tri = 0
     nomina.hsdbl = 0: nomina.hs_db = 0: nomina.hstri = 0
     nomina.hs_tr = 0: nomina.ispt = 0: nomina.crdsal = 0
     nomina.imss = 0: nomina.sueldo = 0: nomina.hs_nor = 0
     nomina.hs_dbl = 0: nomina.hs_tri = 0: nomina.viaticos = 0
     nomina.pvac = 0: nomina.otras = 0: nomina.aguin = 0
     nomina.ptu = 0: nomina.exentos = 0
     nomina.prestamos = 0: nomina.fonacot = 0: nomina.telefono = 0
     nomina.otraded = 0
     Put 6, f, nomina
     
SiguienteRegistroInicial:

    Next f
For f = 1 To limite
   If ConNom1.TextMatrix(f, 0) <> "" Then regtro = ConNom1.TextMatrix(f, 0) Else regtro = 0
   If regtro > 0 Then
   Get #6, regtro, nomina
   If ConNom1.TextMatrix(f, 2) <> "" Then nomina.dias = ConNom1.TextMatrix(f, 2) Else nomina.dias = 0
   If ConNom1.TextMatrix(f, 3) <> "" Then nomina.sueldo = ConNom1.TextMatrix(f, 3) Else nomina.sueldo = 0
   If ConNom1.TextMatrix(f, 4) <> "" Then nomina.hs_nor = ConNom1.TextMatrix(f, 4) Else nomina.hs_nor = 0
   If N_ormal = 1 Then
        If ConNom1.TextMatrix(f, 5) <> "" Then nomina.aguin = ConNom1.TextMatrix(f, 5) Else nomina.aguin = 0
        Else
        If ConNom1.TextMatrix(f, 5) <> "" Then nomina.hs_dbl = ConNom1.TextMatrix(f, 5) Else nomina.hs_dbl = 0
   End If
   If N_ormal = 1 Then
        If ConNom1.TextMatrix(f, 6) <> "" Then nomina.ptu = ConNom1.TextMatrix(f, 6) Else nomina.ptu = 0
        Else
        If ConNom1.TextMatrix(f, 6) <> "" Then nomina.hs_tri = ConNom1.TextMatrix(f, 6) Else nomina.hs_tri = 0
   End If
   If ConNom1.TextMatrix(f, 7) <> "" Then nomina.viaticos = ConNom1.TextMatrix(f, 7) Else nomina.viaticos = 0
   If ConNom1.TextMatrix(f, 8) <> "" Then nomina.pvac = ConNom1.TextMatrix(f, 8) Else nomina.pvac = 0
   If ConNom1.TextMatrix(f, 9) <> "" Then nomina.otras = ConNom1.TextMatrix(f, 9) Else nomina.otras = 0
   If ConNom1.TextMatrix(f, 10) <> "" Then nomina.exentos = ConNom1.TextMatrix(f, 10) Else nomina.exentos = 0

   If ConNom1.TextMatrix(f, 12) <> "" Then nomina.ispt = ConNom1.TextMatrix(f, 12) Else nomina.ispt = 0
   If ConNom1.TextMatrix(f, 13) <> "" Then nomina.crdsal = ConNom1.TextMatrix(f, 13) Else nomina.crdsal = 0
   If ConNom1.TextMatrix(f, 14) <> "" Then nomina.imss = ConNom1.TextMatrix(f, 14) Else nomina.imss = 0
   If ConNom1.TextMatrix(f, 15) <> "" Then nomina.prestamos = ConNom1.TextMatrix(f, 15) Else nomina.prestamos = 0
   If ConNom1.TextMatrix(f, 16) <> "" Then nomina.fonacot = ConNom1.TextMatrix(f, 16) Else nomina.fonacot = 0
   If ConNom1.TextMatrix(f, 17) <> "" Then nomina.telefono = ConNom1.TextMatrix(f, 17) Else nomina.telefono = 0
   If ConNom1.TextMatrix(f, 18) <> "" Then nomina.otraded = ConNom1.TextMatrix(f, 18) Else nomina.otraded = 0
   Put 6, regtro, nomina
  End If
 Next f
    archiva_o = 0
    ConNom1.Col = colanti
    ConNom1.Row = renati
    ConNom1.SetFocus

    If datosControl.Tipo = 0 Then
        plazo = "15 dias naturales."
    Else
        plazo = "1 año calendario."
    End If

    mensajeArchivo = "Archivada con éxito!" & vbCrLf & "Fecha limite: " & Format$(datosControl.FechaLimite, "dd/mm/yyyy hh:nn:ss") & vbCrLf & "Plazo: " & plazo
    avisoCFDI = AvisoExentosCFDI()

    If avisoCFDI <> "" Then
        mensajeArchivo = mensajeArchivo & vbCrLf & vbCrLf & avisoCFDI
        MsgBox mensajeArchivo, vbExclamation, "Captura de Nomina"
    Else
        MsgBox mensajeArchivo, vbInformation, "Captura de Nomina"
    End If
End Sub
Private Sub cap_act_Click(Index As Integer)
    sumavert
End Sub

Private Sub capacimp_Click(Index As Integer)
    FuncionImpuesto
End Sub

Private Sub FuncionImpuesto()
    If Not PuedeEditarNominaActiva() Then Exit Sub
    rrenat = ConNom1.Row
    rcolant = ConNom1.Col
     
    For li = 1 To ConNom1.Rows - 3
      ProgressBar1.Min = 0
      ProgressBar1.Max = ConNom1.Rows
      ProgressBar1.Value = 0
      ProgressBar1.Visible = True
      ProgressBar1.Value = li
          
        If IsNumeric(ConNom1.TextMatrix(li, 0)) Then
            regtro = ConNom1.TextMatrix(li, 0)
            Get #2, regtro, personal
        End If
    
        If IsNumeric(ConNom1.TextMatrix(li, 21)) Then
            impto1 = ConNom1.TextMatrix(li, 21)
        Else
            impto1 = 0
        End If
      
        ' Se fuerza la actualizacion del IMSS ignorando el bloqueo
        imss1 = 0
         
        If regtro > 0 Then
            sumah impto1, imss1
        End If
    Next li
     
    ProgressBar1.Visible = False
    ConNom1.Row = rrenat
    ConNom1.Col = rcolant
    archiva_o = 1

End Sub

Private Sub capimpno_Click(Index As Integer)
    For i = 1 To 9: sum(i) = 0: Next i
    hoja = 0: conta = 0: conta3 = 0: conta1 = 0: conta2 = 0
    GoTo Sale
    nomb_e$ = Printer.FontName
    tama_o = Printer.FontSize
    Printer.FontName = "courier new"
    Printer.FontSize = 7
    Printer.FontBold = True
    Printer.Orientation = 1
    If ConNom1.TextMatrix(1, 0) <> "" Then rgtro = ConNom1.TextMatrix(1, 0) Else rgtro = 0
If rgtro > 0 Then
    impr_tit
    For r = 1 To limite
      li = r
      rgtro = ConNom1.TextMatrix(li, 0)
      Printer.Line (0 + Aumento1, Printer.CurrentY)-(12200 + Aumento1, Printer.CurrentY), , BF
      valor = rgtro: uso$ = "####0.": ancho2 = 0
      colocar ancho2, valor, uso$
      Printer.CurrentX = 0 + ancho2 + Aumento1
      Printer.Print rgtro;
      lin_nom
    Next r
    Printer.Print: Printer.Print
    tot_sub 1
    Printer.EndDoc
   Else
     MsgBox "Necesita Capturar Nomina para Imprimirla"
  End If
  Printer.FontName = nomb_e$
  Printer.FontSize = tama_o
Sale:
End Sub

Private Sub capnoalf_Click(Index As Integer)
    colanti = ConNom1.Col
    renati = ConNom1.Row
    ConNom1.Row = 1
    ConNom1.Col = 1
    ConNom1.RowSel = limite
    ConNom1.Sort = 1
    ConNom1.Col = colanti
    ConNom1.Row = renati
    ConNom1.SetFocus
    End Sub

Private Sub capnomnum_Click(Index As Integer)
    colanti = ConNom1.Col
    renati = ConNom1.Row
    ConNom1.Row = 1
    ConNom1.Col = 0
    ConNom1.RowSel = limite
    ConNom1.Sort = 3
    ConNom1.Col = colanti
    ConNom1.Row = renati
    ConNom1.SetFocus
End Sub

Private Sub capnosal_Click(Index As Integer)
    Unload Me
End Sub

Private Sub caprecind_Click(Index As Integer)
    colanti = ConNom1.Col
    renati = ConNom1.Row
    
    If ConNom1.Text <> "" Then
        rgtro = ConNom1.Text
    Else
        rgtro = 0
    End If
    
    If rgtro > 0 Then
        regtro = ConNom1.TextMatrix(ConNom1.Row, 0)
        Get 14, rgtro, nom_com
        lin_rbo ConNom1.Row, ConNom1.RowSel
        ConNom1.SelectionMode = flexSelectionFree
        ConNom1.Col = colanti
        ConNom1.Row = renati
        ConNom1.SetFocus
    Else
        MsgBox "Necesita Capturar Nomina para Imprimirla"
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim respuesta As Integer
    
    If SalidaDesdeVisor Then Exit Sub
    If archiva_o <> 0 Then
        respuesta = MsgBox("Desea salir sin Archivar", vbYesNoCancel + vbQuestion + vbDefaultButton2, "Captura de Nomina")
        Select Case respuesta
            Case vbYes
                archiva_o = 0
            Case vbNo
                archnom_Click 2
                If archiva_o <> 0 Then
                    Cancel = 1
                End If
            Case vbCancel
                Cancel = 1
        End Select
    End If
End Sub

Private Sub caprectd_Click(Index As Integer)
   colanti = ConNom1.Col
   renati = ConNom1.Row
   ConNom1.Row = 1
    ConNom1.Col = 0
   If ConNom1.Text <> "" Then rgtro = ConNom1.Text Else rgtro = 0
   If rgtro > 0 Then
            regtro = ConNom1.TextMatrix(ConNom1.Row, 0)
            Get 14, rgtro, nom_com
            lin_rbo 1, limite
            ConNom1.Col = colanti
            ConNom1.Row = renati
            ConNom1.SetFocus
     Else
        MsgBox "Necesita Capturar Nomina para Imprimirla"
    End If
End Sub

Private Sub Combo1_Click()
   Combo1_Change
End Sub

Private Sub Combo1_Change()
    If mRestaurandoNomina Then Exit Sub
    If mRutaNominaActiva <> "" Then Exit Sub

    meselegido = Combo1.ListIndex + 1
    
    If Option3 = True Then
        Label7.Caption = "Nomina de la 1a.quincena de " + Combo1.Text + " de " + Str$(empresa.ao)
        dia_pago = 15 - 1
    ElseIf Option4 = True Then
        Label7.Caption = "Nomina de la 2a.quincena de " + Combo1.Text + " de " + Str$(empresa.ao)
        dia_pago = dd(meselegido) - 1
        If meselegido = 12 Then
            respuesta = MsgBox("Desea hacer Calculo Anual", vbCritical + vbYesNo, "Captura Ultima Nomina")
            If respuesta = vbYes Then
                cal_anual = 1
            Else
                cal_anual = 0
            End If
        End If
    End If
End Sub

Private Sub Combo1_dblClick()
   Combo1_Change
   ConNom1.SetFocus
   ConNom1.Row = 1
   ConNom1.Col = 2
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Combo1_Change
       ConNom1.SetFocus
       ConNom1.Row = 1
       ConNom1.Col = 2
    End If
End Sub

Private Function FilaCapturaValida() As Boolean
    FilaCapturaValida = False
    If SalidaDesdeVisor Then Exit Function

    'Excluir encabezados, sumas y filas vacias
    If ConNom1.Row < 1 Then Exit Function
    If ConNom1.Row > limite Then Exit Function

    'Verificar registro de empleado
    If Not IsNumeric(ConNom1.TextMatrix(ConNom1.Row, 0)) Then
        Exit Function
    End If
    If Val(ConNom1.TextMatrix(ConNom1.Row, 0)) <= 0 Then
        Exit Function
    End If
    FilaCapturaValida = True
End Function

Private Sub ConNom1_EnterCell()
    If ConNom1.Col > 1 And ConNom1.Row > 0 Then
        ConNom1.CellBackColor = &H80FF80
    End If
End Sub

Private Sub ConNom1_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyDelete, vbKeyF2
            If Not FilaCapturaValida() Then
                KeyCode = 0
                Exit Sub
            End If
            If Not PuedeEditarNominaActiva() Then
                KeyCode = 0
                Exit Sub
            End If
    End Select

    Select Case KeyCode
        Case vbKeyDelete
            ConNom1.Text = ""
            checar
        Case vbKeyF2
            'Guardar valor anterior
            valcelant = ConNom1.Text
            Text2.SetFocus
            Text2.Text = CStr(valcelant)

            'Posicionar cursor al final
            Text2.SelStart = Len(Text2.Text)
            Text2.SelLength = 0
    End Select
End Sub

Private Sub ConNom1_KeyPress(KeyAscii As Integer)
    If Not FilaCapturaValida() Then
        KeyAscii = 0
        Exit Sub
    End If
    If Not PuedeEditarNominaActiva() Then
        KeyAscii = 0
        Exit Sub
    End If
    'Permitir solamente numeros y punto decimal
    Select Case KeyAscii
        Case 48 To 57, 46
        Case Else
            KeyAscii = 0
            Exit Sub
    End Select

    'Guardar valor anterior
    If IsNumeric(ConNom1.Text) Then
        Nu_mero = ConNom1.Text
        valcelant = Nu_mero
    Else
        valcelant = ConNom1.Text
    End If

    Text2.SetFocus

    'Iniciar captura
    If KeyAscii = 46 Then
        Text2.Text = "0."
    Else
        Text2.Text = Chr$(KeyAscii)
    End If

    Text2.SelStart = Len(Text2.Text)
    Text2.SelLength = 0

    KeyAscii = 0

End Sub

Private Sub ConNom1_LeaveCell()
   If ConNom1.Col > 1 And ConNom1.Row > 0 Then
         ConNom1.CellBackColor = vbWhite
   End If
End Sub

Private Sub ConNom1_RowColChange()
    Text2.Locked = Not FilaCapturaValida()
    Text2.Text = ConNom1.Text
End Sub

Public Sub main()
    IniciarCapturaControlada False, False
End Sub

Private Sub generarNominas()
    ProgressBar1.Visible = True
    QUIN = 0
  
  ' Si es una Nomina normal
    If Option1 = True Then
        ' Si es Primera quincena
        If Option3 = True Then
            QUIN = 1
            Arch$ = UCase(Mid$(Combo1.Text, 1, 3)) + "1" + LTrim$(Str$(empresa.ao)) + ".NOM"
            Arch1 = UCase(Mid$(Combo1.Text, 1, 3)) + "1" + LTrim$(Str$(empresa.ao)) + ".cmp"
            ReferOper.Mes = (Combo1.ListIndex + 1)
            ReferOper.dia = 15
        Else
        ' si es Segunda Quincena
            QUIN = 2
            Arch$ = UCase(Mid$(Combo1.Text, 1, 3)) + "2" + LTrim$(Str$(empresa.ao)) + ".NOM"
            Arch1 = UCase(Mid$(Combo1.Text, 1, 3)) + "2" + LTrim$(Str$(empresa.ao)) + ".cmp"
            ArchAnterior = UCase(Mid$(Combo1.Text, 1, 3)) + "1" + LTrim$(Str$(empresa.ao)) + ".NOM"
            Arch1Anterior = UCase(Mid$(Combo1.Text, 1, 3)) + "1" + LTrim$(Str$(empresa.ao)) + ".cmp"
            ReferOper.Mes = (Combo1.ListIndex + 1)
            ReferOper.dia = dd(ReferOper.Mes)
            
            Close 95
    
            Open ArchAnterior For Random As 95 Len = Len(nominaAnterior)
            largoNomina = LOF(95) / Len(nominaAnterior)
    
       End If
    Else ' Si es una nomina especial
        Arch$ = Trim(Text1.Text) + ".NOM"
        Arch1 = Trim(Text1.Text) + ".cmp"
        diat = 0
    End If

    Rem *******     NOMBRE DEL ARCHIVO   ********
    ' Modifica el mes para que nunca sea cero
    If meselegido < 0 Then meselegido = 1
    ' Agrega cero a los numeros inferiores a 10
    If meselegido < 10 Then mif$ = LTrim$(Str$(dia_pago)) + "/0" + LTrim$(Str$(meselegido)) + "/" + LTrim$(Str$(empresa.ao))
    ' Emite el nombre de las nomnas antes del mes de octubre
    If meselegido > 9 Then mif$ = LTrim$(Str$(dia_pago)) + "/" + LTrim$(Str$(meselegido)) + "/" + LTrim$(Str$(empresa.ao))
    
    MiFecha = mif$
    checa_fecha MiFecha, 0, 0
    RegistrarInicioNomina
    
    ' Abre archivos necesarios para Nomina
    Close 6
    Close 12
    Close 14

    Open Arch$ For Random As 6 Len = Len(nomina)
    nm = LOF(6) / Len(nomina)
    
    Open Arch1 For Random As 14 Len = Len(nom_com)
    Open "bnxcla.dno" For Random As 12 Len = Len(Clbnx)
    
    ProgressBar1.Min = 0
    ProgressBar1.Max = Dm
    ProgressBar1.Value = 0
            
    If nm > 0 Then
        If nm < Dm Then
            fi_nm = (Dm)
        Else
            fi_nm = (nm)
        End If
        
        ConNom1.Clear
        
        define

        ConNom1.Rows = fi_nm + 2
        limite = 0
        renglon = 0
        
        For r = 1 To fi_nm
            Get #6, r, nomina
            Get #2, r, personal
            Get #8, r, maestro
            Get #14, r, nom_com
    
            regtro = r
            yavas = 0
            
            verifica yavas
            
            aobaja = Val(Mid$(personal.fab, 7, 4))
            mesbaja = Val(Mid$(personal.fab, 4, 2))
            diabaja = Val(Mid$(personal.fab, 1, 2))
            
            verifica yavas
                
            If yavas > 0 Then ' Aplica para primera quincena y nomina especial
                renglon = renglon + 1
                ConNom1.Row = renglon
                ConNom1.Col = 0
                ConNom1.Text = Format(r, "#####")
                limite = limite + 1
                ' Solo imprime primera quincena
                carganom
            Else
                ' Que si la nomina es especial y no es primera quincena
            End If
                
            If Option2 = True Then ' Especial
                If ((aobaja > 0) And (aobaja < (empresa.ao) - 1) And (yavas = 0)) Then
                    GoTo sigueLE
                End If
            Else
                If ((aobaja > 0) And (aobaja < empresa.ao) And (yavas = 0)) Then
                    GoTo sigueLE
                End If
            End If
                 
            If Option2 = True Then ' Aplica para nomina especial y bajas
                'If ((mesbaja > 0) And (mesbaja <= meselegido)) And (aobaja = (empresa.ao)) Then
                 '   renglon = renglon + 1
                 '   ConNom1.Row = renglon
                 '   ConNom1.Col = 0
                 '   ConNom1.Text = Format(r, "#####")
                 '   limite = limite + 1
                 '   ConNom1.CellBackColor = vbRed
                 '   ConNom1.CellForeColor = vbWhite
                    ' ___________________________________2
                    'carganom
                'End If
            Else
                If ((mesbaja > 0) And (mesbaja < meselegido)) And (aobaja = (empresa.ao)) Then
                    GoTo sigueLE
                End If
            End If
sigueLE:
            
        Next r
          
    Else
            ConNom1.Clear
            define
            ConNom1.Rows = Dm + 2
            limite = 0
            Close 13
            Open "Empcomp.dno" For Random As 13 Len = Len(Dat_ide)
            Get 13, 1, Dat_ide
            ceroscompl
            
            For r = 1 To Dm: Get #2, r, personal
                rgtro = r
                regtro = r
                
                    
                Get #8, r, maestro
                aobaja = Val(Mid$(personal.fab, 7, 4))
                mesbaja = Val(Mid$(personal.fab, 4, 2))
                diabaja = Val(Mid$(personal.fab, 1, 2))
                diat = 0
                If Option2 = True Then ' Especial
                    If ((aobaja > 0) And (aobaja < (empresa.ao) - 1) And (yavas = 0)) Then
                        GoTo SIGUE
                    End If
                Else
                    If ((aobaja > 0) And (aobaja < empresa.ao) - 1) Then
                        GoTo SIGUE
                    End If
                End If
                
                If Option2 = False Then ' Segunda quincena
                    If ((mesbaja > 0) And (mesbaja < meselegido)) And (aobaja = (empresa.ao)) Then GoTo sigueLE
                End If
                
                If Mid$(personal.nom, 1, 3) <= "   " Then GoTo SIGUE
                
                If (Option3 = True) Then diat = 15 ' Primera
                
                If (Option4 = True) And (Dat_ide.dias = 1) Then ' Segunda
                    diat = (dd(meselegido) - 15)
                Else
                    diat = 15
                End If
                
                If Option2 = True Then diat = 0 ' Segunda quincena
                
                renglon = renglon + 1: ConNom1.Row = renglon
                limite = limite + 1
                genenom r
SIGUE:
                ProgressBar1.Value = r
            Next r
        End If
        
    sumavert
        
    Close 10
    
    ConNom1.SetFocus
    ConNom1.Row = 1
    ConNom1.Col = 2
    ConNom1.Rows = limite + 3
    nomordeli_Click (Index)
    ProgressBar1.Visible = False

End Sub
Private Sub generarNominaGeneral()
    ProgressBar1.Visible = True
    QUIN = 0
  ' Si es una Nomina normal
    If Option1 = True Then
        ' Si es Primera quincena
        If Option3 = True Then
            QUIN = 1
            Arch$ = UCase(Mid$(Combo1.Text, 1, 3)) + "1" + LTrim$(Str$(empresa.ao)) + ".NOM"
            Arch1 = UCase(Mid$(Combo1.Text, 1, 3)) + "1" + LTrim$(Str$(empresa.ao)) + ".cmp"
            ReferOper.Mes = (Combo1.ListIndex + 1)
            ReferOper.dia = 15
        Else
        ' si es Segunda Quincena
            QUIN = 2
            Arch$ = UCase(Mid$(Combo1.Text, 1, 3)) + "2" + LTrim$(Str$(empresa.ao)) + ".NOM"
            Arch1 = UCase(Mid$(Combo1.Text, 1, 3)) + "2" + LTrim$(Str$(empresa.ao)) + ".cmp"
            ArchAnterior = UCase(Mid$(Combo1.Text, 1, 3)) + "1" + LTrim$(Str$(empresa.ao)) + ".NOM"
            Arch1Anterior = UCase(Mid$(Combo1.Text, 1, 3)) + "1" + LTrim$(Str$(empresa.ao)) + ".cmp"
            ReferOper.Mes = (Combo1.ListIndex + 1)
            ReferOper.dia = dd(ReferOper.Mes)
       End If
    Else
           
        ' Instrucciones validas para SACMAG
        Arch$ = Trim(Text1.Text) + ".NOM"
        Arch1 = Trim(Text1.Text) + ".cmp"
        
        diat = 0
    End If

  Rem *******     NOMBRE DEL ARCHIVO   ********
    ' Modifica el mes para que nunca sea cero
    If meselegido = 0 Then meselegido = 1
    
    ' Agrega cero a los numeros inferiores a 10
    If meselegido < 10 Then mif$ = LTrim$(Str$(dia_pago)) + "/0" + LTrim$(Str$(meselegido)) + "/" + LTrim$(Str$(empresa.ao))
    
    ' Le da el formato a la fecha en que se captura la nomina
    If meselegido > 9 Then mif$ = LTrim$(Str$(dia_pago)) + "/" + LTrim$(Str$(meselegido)) + "/" + LTrim$(Str$(empresa.ao))
    
    MiFecha = mif$
    checa_fecha MiFecha, 0, 0
    RegistrarInicioNomina
    
    ' Abre archivos necesarios para Nomina
    Close 6: Open Arch$ For Random As 6 Len = Len(nomina): nm = LOF(6) / Len(nomina)
    Close 14: Open Arch1 For Random As 14 Len = Len(nom_com)
    Close 12: Open "bnxcla.dno" For Random As 12 Len = Len(Clbnx)
            
    ProgressBar1.Min = 0
    ProgressBar1.Max = Dm
    ProgressBar1.Value = 0
            
    If nm > 0 Then
        If nm < Dm Then
            fi_nm = (Dm)
        Else
            fi_nm = (nm)
        End If
        
        ConNom1.Clear
        define ' funcion que define los encabezados
        ConNom1.Rows = fi_nm + 2
        limite = 0
        renglon = 0
        
        For r = 1 To fi_nm
            Get #6, r, nomina
            Get #2, r, personal
            Get #8, r, maestro
            Get #14, r, nom_com
    
            regtro = r
            yavas = 0
            
            verifica yavas
            
            aobaja = Val(Mid$(personal.fab, 7, 4))
            mesbaja = Val(Mid$(personal.fab, 4, 2))
            diabaja = Val(Mid$(personal.fab, 1, 2))
            
            verifica yavas
                
            renglon = renglon + 1
            ConNom1.Row = renglon
            ConNom1.Col = 0
            ConNom1.Text = Format(r, "#####")
            limite = limite + 1
            carganom
                
            If Option2 = True Then
                If ((aobaja > 0) And (aobaja < (empresa.ao) - 1) And (yavas = 0)) Then
                    GoTo sigueLE
                End If
            Else
                If ((aobaja > 0) And (aobaja < empresa.ao) And (yavas = 0)) Then
                    GoTo sigueLE
                End If
            End If
                 
            If Option2 = True Then
                If ((mesbaja > 0) And (mesbaja <= meselegido)) And (aobaja = (empresa.ao)) Then
                    renglon = renglon + 1
                    ConNom1.Row = renglon
                    ConNom1.Col = 0
                    ConNom1.Text = Format(r, "#####")
                    limite = limite + 1
                    carganom
                End If
            Else
                If ((mesbaja > 0) And (mesbaja < meselegido)) And (aobaja = (empresa.ao)) Then
                    GoTo sigueLE
                End If
            End If
sigueLE:
            ProgressBar1.Value = r
        Next r
          
    Else
            ConNom1.Clear
            define
            ConNom1.Rows = Dm + 2
            limite = 0
            Close 13
            Open "Empcomp.dno" For Random As 13 Len = Len(Dat_ide)
            Get 13, 1, Dat_ide
            ceroscompl
            
            For r = 1 To Dm: Get #2, r, personal
                rgtro = r
                regtro = r
                Get #8, r, maestro
                aobaja = Val(Mid$(personal.fab, 7, 4))
                mesbaja = Val(Mid$(personal.fab, 4, 2))
                diabaja = Val(Mid$(personal.fab, 1, 2))
                diat = 0
                If Option2 = True Then
                    If ((aobaja > 0) And (aobaja < (empresa.ao) - 1) And (yavas = 0)) Then
                        GoTo SIGUE
                    End If
                End If
                
                If Option2 = False Then
                    If ((mesbaja > 0) And (mesbaja < meselegido)) And (aobaja = (empresa.ao)) Then GoTo sigueLE
                End If
                
                renglon = renglon + 1: ConNom1.Row = renglon
                limite = limite + 1
                genenom r
SIGUE:
                ProgressBar1.Value = r
            Next r
        End If
        Close 10
        ConNom1.SetFocus
        ConNom1.Row = 1
        ConNom1.Col = 2
        ConNom1.Rows = limite + 3
        ProgressBar1.Visible = False

End Sub
 
Sub ceroscompl()
    For g = 1 To fi_nm: Get 14, g, nom_com
        nom_com.ArchImp = " ": nom_com.CredNe = 0: nom_com.CreTot = 0
        nom_com.ImpTot = 0: nom_com.PSubDi = 0: nom_com.subapl = 0
        nom_com.subdio = 0: nom_com.subNap = 0
        Put 14, g, nom_com
    Next g
End Sub

Private Sub nomordeli_Click(Index As Integer)
    If ConNom1.Rows < 5 Then
        Exit Sub
    End If
        
    eliminacion
    If (ConNom1.Rows <> 4) Then
        colanti = ConNom1.Col
        renati = ConNom1.Row
        ConNom1.Row = 1
        ConNom1.Col = 1
        ConNom1.RowSel = limite
        
        ConNom1.Sort = 1
        ConNom1.Col = colanti
        ConNom1.Row = renati
        ConNom1.SetFocus
    End If
    
    If (ConNom1.TextMatrix(1, 0) = "") Then
        ConNom1.RemoveItem 1
        ConNom1.Rows = ConNom1.Rows + 1
        
    End If
End Sub


Private Sub Option1_GotFocus()
    If mRestaurandoNomina Then Exit Sub
    If mRutaNominaActiva <> "" Then Exit Sub
    If Option1 = True Then
        N_ormal = 0
        Option3.SetFocus
    End If
End Sub

Private Sub Option1_Click()
    If mRestaurandoNomina Then Exit Sub
    If mRutaNominaActiva <> "" Then Exit Sub
    Combo1.Locked = False
    Combo1.Visible = True
End Sub

Private Sub Option2_Click()
    If mRestaurandoNomina Then Exit Sub
    If mRutaNominaActiva <> "" Then Exit Sub
    
On Error GoTo errorManejador
    If Option2 = True Then
        Option3 = False
        Option4 = False
        Text1.SetFocus
        N_ormal = 1
        dia_pago = 15 - 1
        Combo1.Locked = True
        Combo1.Visible = False
    End If
Exit Sub

errorManejador:
    MsgBox (Err.Number & " " & Err.Description)
    
End Sub

Public Sub presionarOption2()
    Option2_Click
End Sub

Private Sub Option3_Click()
    If mRestaurandoNomina Then Exit Sub
    If mRutaNominaActiva <> "" Then Exit Sub
    If meselegido = 0 Then meselegido = 1
    If Option3 = True Then
          Label7.Caption = "Nomina de la 1a.quincena " + Combo1.Text + Str$(empresa.ao)
          dia_pago = 15 - 1
          Combo1.Visible = True
          Combo1.Locked = False
          Combo1.SetFocus
     End If
End Sub

Private Sub Option4_Click()
    If mRestaurandoNomina Then Exit Sub
    If mRutaNominaActiva <> "" Then Exit Sub
     If meselegido = 0 Then meselegido = 1
     If Option4 = True Then
        Label7.Caption = "Nomina de la 2a.quincena " + Combo1.Text + Str$(empresa.ao)
        dia_pago = dd(meselegido) - 1
        
        If meselegido = 12 Then
              respuesta = MsgBox("Desea hacer Calculo Anual", vbCritical + vbYesNo, "Captura Ultima Nomina")
              If respuesta = vbYes Then
                 cal_anual = 1
                 Else
                 cal_anual = 0
              End If
         End If
        Combo1.Visible = True
        Combo1.SetFocus
     End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If mRutaNominaActiva <> "" Then
        KeyAscii = 0
        Exit Sub
    End If
    If KeyAscii = 13 Then
      Text1.Text = UCase(Text1.Text)
      If Len(Text1.Text) > 1 Then
          Label7.Caption = Text1.Text + " " + Str$(empresa.ao)
          Option1 = False
          Rem Option2 = False
          Option3 = False
          Option4 = False
          Text3.SetFocus
          ConNom1.Row = 1
          ConNom1.Col = 2
      End If
      
      If Text1.Text = "PTU" Then
        Text3.Text = empresa.sm * 15
      End If
   End If
End Sub

Public Sub presionarEnterForm8()
    Text1_KeyPress 13
End Sub

Private Sub Text2_Change()
    If Not FilaCapturaValida() Then Exit Sub
    ConNom1.Text = Text2.Text
End Sub

Private Sub Text2_GotFocus()
    On Error Resume Next

    Text2.Locked = Not FilaCapturaValida()

    If Text2.Locked Then Exit Sub

    antiguo = ConNom1.Col
    ConNom1.Col = 1
    ConNom1.CellBackColor = &H80FF80
    ConNom1.Col = antiguo

    'Posicionar cursor al final
    Text2.SelStart = Len(Text2.Text)
    Text2.SelLength = 0
End Sub

Private Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)
    If Not FilaCapturaValida() Then
        If KeyCode = vbKeyEscape Or KeyCode = vbKeyDelete Then
            KeyCode = 0
        End If
        Exit Sub
    End If
    If Not PuedeEditarNominaActiva() Then
        KeyCode = 0
        Exit Sub
    End If
      Select Case KeyCode
         Case vbKeyEscape
           Text2.Text = ""
           Text2.Text = valcelant
           ConNom1.Text = Format(valcelant, z1$)
           ConNom1.SetFocus
      End Select
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    Dim textoRestante As String
    
    If Not FilaCapturaValida() Then
        KeyAscii = 0
        Exit Sub
    End If
    
    If Not PuedeEditarNominaActiva() Then
        KeyAscii = 0
        Exit Sub
    End If
    Select Case KeyAscii

        Case 13
            'Confirmar captura
            KeyAscii = 0

            If Text2.Text = "." Then
                Text2.Text = "0"
            End If

            ConNom1.Text = Text2.Text
            checar
            archiva_o = 1
            ConNom1.SetFocus

        Case 8, 9, 27
            'Permitir Backspace, Tab y Escape

        Case 48 To 57
            'Permitir numeros

        Case 46
            'Excluir texto seleccionado
            textoRestante = Left$(Text2.Text, Text2.SelStart) & Mid$(Text2.Text, Text2.SelStart + Text2.SelLength + 1)

            'Permitir un solo punto decimal
            If InStr(1, textoRestante, ".") > 0 Then
                KeyAscii = 0

            ElseIf Len(textoRestante) = 0 Then
                Text2.Text = "0."
                Text2.SelStart = Len(Text2.Text)
                Text2.SelLength = 0
                KeyAscii = 0
            End If

        Case Else
            'Bloquear caracteres no permitidos
            KeyAscii = 0
    End Select
End Sub

Private Sub Text2_LostFocus()
   antiguo = ConNom1.Col
   ConNom1.Col = 1: ConNom1.CellBackColor = Color_gris
   ConNom1.Col = antiguo
   
   ' Buscar la siguiente fila visible resultante del filtro
   Dim nextRow As Long
   nextRow = ConNom1.Row + 1
   Do While nextRow < ConNom1.Rows
       If ConNom1.RowHeight(nextRow) > 0 Then
           ConNom1.Row = nextRow
           Exit Do
       End If
       nextRow = nextRow + 1
   Loop
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    If mRutaNominaActiva <> "" Then
        KeyAscii = 0
        Exit Sub
    End If
   If KeyAscii = 13 Then
      exento = Val(Text3.Text)
      Text3.FontBold = True
      Text3.Text = Format(exento, z1$)
      ConNom1.SetFocus
   End If
   
End Sub

Public Sub calculoRetencion(ingresoBruto, impuesto, porcentajeSubsidio, idEmpleado As Integer)
    Dim subsidioDiario As Currency
    Dim salarioMinimoDiario As Currency
    Dim limiteInferior As Currency
    Dim limiteSuperior As Currency
    Dim diasTrabajadosBrutos  As Integer
    
    ' Hace el calculo de la retencion quincenal
    
    If Form8.Option3.Value = True Then
        ' Abre los archivos de tarifas
        Close 3: Open (Trim(Dir_imptos) + "Tab08Kin.ISR") For Random As #3 Len = Len(articulo): largoArticulo = LOF(3) / Len(articulo)
        Close 4: Open (Trim(Dir_imptos) + "Tab08Kin.SUB") For Random As #4 Len = Len(subsidio): largoSubsidio = LOF(4) / Len(subsidio)
                For i = 1 To largoArticulo
            Get 4, 1, subsidio
    
            Get 3, i, articulo
            If ingresoBruto > (articulo.liminf) And ingresoBruto < (articulo.limsup) Then
                excedente = ingresoBruto - articulo.liminf
                impuestoSobreExcedente = excedente * (articulo.porcsl / 100)
                impto = articulo.cuotaf + impuestoSobreExcedente
                nom_com.ImpTot = impto
                Exit For
            End If
        Next i
            diasTrabajadosBrutos = CInt(ConNom1.TextMatrix(li, 2))
        
        ' Verifica que los dias sean mayores que cero
        If diasTrabajadosBrutos <> 0 Then
            ingresoDiarioTotal = ingresoBruto / diasTrabajadosBrutos
            subsidioDiario = subsidio.cuotafs / 15
            salarioMinimoDiario = empresa.psub
            limiteSuperior = subsidio.limsups / 15
            Rem limiteInferior = 0.01
        End If
        
            If ingresoDiarioTotal <= limiteSuperior Then
                subdio = (-subsidioDiario) * diasTrabajadosBrutos
                ElseIf ingresoDiarioTotal >= limiteSuperior Then
                subdio = 0
            Rem Elseif ingresoDiarioTotal <= limiteInferior then
            Rem subdio = -196.06
            End If
            
        impto = impto - subdio
        ConNom1.TextMatrix(li, 13) = subdio
        
        If impto < 0 Then
            impto = 0
        End If
        
        nom_com.CredNe = 0
        
        Put 14, regtro, nom_com
    End If
     
' Hace el calculo de la retencion mensual
    If Form8.Option4.Value = True Then
        mesNomina = Trim(Left(Combo1.Text, 3))
        AñoNomina = Right(Trim(Label7.Caption), 4)
        
        Close 35: Open CStr(Trim(Form1.Dir1)) + "\" + mesNomina + "1" + AñoNomina + ".NOM" For Random As 35 Len = Len(nomina)
        Close 36: Open CStr(Trim(Form1.Dir1)) + "\" + mesNomina + "1" + AñoNomina + ".cmp" For Random As 36 Len = Len(nom_com)
        
        Get 35, regtro, nomina: Get 36, regtro, nom_com
        
        IngresosAnteriores = nomina.sueldo + nomina.hs_nor + nomina.hs_dbl + nomina.hs_tri + nomina.aguin + nomina.ptu + nomina.viaticos + nomina.pvac + nomina.otras
        ImpuestoAnteriorRetenido = nomina.ispt
        ImpuestoAnteriorTotal = nom_com.ImpTot
        subsidioCausado = nom_com.subapl
        diasTrabajados = ConNom1.TextMatrix(ConNom1.Row, 2)
        
        ' Tarifa mensual
        Close 3: Open (Trim(Dir_imptos) + "Tab08Mes.ISR") For Random As #3 Len = Len(articulo): largoArticulo = LOF(3) / Len(articulo)
        Close 4: Open (Trim(Dir_imptos) + "Tab08Mes.SUB") For Random As #4 Len = Len(subsidio): largoSubsidio = LOF(4) / Len(subsidio)
         
        ingresoMensual = ingresoBruto + IngresosAnteriores
        
        For i = 1 To largoArticulo
            Get 3, i, articulo
            If ingresoMensual > (articulo.liminf) And ingresoMensual < (articulo.limsup) Then
                excedente = ingresoMensual - articulo.liminf
                impuestoSobreExcedente = excedente * (articulo.porcsl / 100)
                impto = articulo.cuotaf + impuestoSobreExcedente
                nom_com.ImpTot = impto - ImpuestoAnteriorTotal
              Exit For
                            End If
                        Next

    End If
End Sub

Private Sub Text4_Change()
    Dim txt As String
    Dim i As Long
    Dim rowHt As Long
    Static origHt As Long
    
    ' Inicializar la altura original de fila
    If origHt = 0 Then
        If ConNom1.Rows > 1 Then
            If ConNom1.RowHeight(1) > 0 Then
                origHt = ConNom1.RowHeight(1)
            Else
                origHt = 240
            End If
        Else
            origHt = 240
        End If
    End If
    rowHt = origHt
    
    ' Obtener texto de bÃºsqueda sin espacios
    txt = Trim(Text4.Text)
    
    ' Mostrar u ocultar botÃ³n de restaurar
    If txt <> "" Then
        CmdRestoreFilter.Visible = True
    Else
        CmdRestoreFilter.Visible = False
    End If
    
    ' Ocultar/mostrar filas coincidentes
    ConNom1.Redraw = False
    For i = 1 To limite
        If txt = "" Then
            ConNom1.RowHeight(i) = rowHt
        Else
            If InStr(1, ConNom1.TextMatrix(i, 1), txt, vbTextCompare) > 0 Then
                ConNom1.RowHeight(i) = rowHt
            Else
                ConNom1.RowHeight(i) = 0
            End If
        End If
    Next i
    ConNom1.Redraw = True
End Sub

Private Sub CmdRestoreFilter_Click()
    Text4.Text = """"
    Text4.SetFocus
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
    Dim i As Long
    If KeyAscii = 13 Then
        ' Al presionar Enter, enfocar el primer empleado visible
        For i = 1 To limite
            If ConNom1.RowHeight(i) > 0 Then
                ConNom1.Row = i
                ConNom1.Col = 1
                ConNom1.SetFocus
                Exit For
            End If
        Next i
        KeyAscii = 0
    End If
End Sub

Public Property Get TieneCapturaPendiente() As Boolean
    TieneCapturaPendiente = (archiva_o <> 0)
End Property

Private Function TieneImportesArchivados() As Boolean

    TieneImportesArchivados = False

    'Percepciones almacenadas en la nomina
    If nomina.sueldo <> 0 Then GoTo TieneMovimientos
    If nomina.hs_nor <> 0 Then GoTo TieneMovimientos
    If nomina.hs_dbl <> 0 Then GoTo TieneMovimientos
    If nomina.hs_tri <> 0 Then GoTo TieneMovimientos
    If nomina.viaticos <> 0 Then GoTo TieneMovimientos
    If nomina.pvac <> 0 Then GoTo TieneMovimientos
    If nomina.otras <> 0 Then GoTo TieneMovimientos
    If nomina.aguin <> 0 Then GoTo TieneMovimientos
    If nomina.ptu <> 0 Then GoTo TieneMovimientos
    If nomina.exentos <> 0 Then GoTo TieneMovimientos

    'Deducciones almacenadas en la nomina
    If nomina.ispt <> 0 Then GoTo TieneMovimientos
    If nomina.crdsal <> 0 Then GoTo TieneMovimientos
    If nomina.imss <> 0 Then GoTo TieneMovimientos
    If nomina.prestamos <> 0 Then GoTo TieneMovimientos
    If nomina.fonacot <> 0 Then GoTo TieneMovimientos
    If nomina.telefono <> 0 Then GoTo TieneMovimientos
    If nomina.otraded <> 0 Then GoTo TieneMovimientos

    Exit Function

TieneMovimientos:
    TieneImportesArchivados = True
End Function

Public Function CargarEdicionArchivada(ByVal rutaNomina As String) As Boolean

    Dim datosControl As ControlFechaNomina
    Dim fso As Object
    Dim rutaEmpresa As String
    Dim rutaComplemento As String
    Dim nombreArchivo As String
    Dim registros As Long
    Dim registro As Long
    Dim descripcionError As String
    Dim totalMaestro As Long
    Dim totalCmp As Long
    On Error GoTo ErrorCarga

    CargarEdicionArchivada = False

    archiva_o = 0
    mRutaNominaActiva = ""
    mRestaurandoNomina = True
    Set mRegistrosOmitidos = Nothing

    If Not NominaPuedeModificarse(rutaNomina) Then
        GoTo SinPermiso
    End If
    If LeerControlNomina(rutaNomina, datosControl) <> 1 Then
        GoTo SinPermiso
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")

    rutaEmpresa = fso.GetParentFolderName(rutaNomina)
    nombreArchivo = fso.GetFileName(rutaNomina)

    If StrComp(rutaEmpresa, Form1.Dir1.Path, vbTextCompare) <> 0 Then
        GoTo SinPermiso
    End If
    If datosControl.anio <> empresa.ao Then
        Err.Raise vbObjectError + 704, "Captura de Nomina", "La nomina corresponde a otro ejercicio."
    End If

    If datosControl.Mes < 1 Or datosControl.Mes > 12 Then
        GoTo SinPermiso
    End If

    ChDir rutaEmpresa

    'Restaurar datos originales de captura
    N_ormal = datosControl.Tipo
    Option1.Value = (N_ormal = 0)
    Option2.Value = (N_ormal = 1)
    Combo1.ListIndex = datosControl.Mes - 1
    Option3.Value = False
    Option4.Value = False

    If N_ormal = 0 Then
        Option3.Value = (datosControl.Quincena = 1)
        Option4.Value = (datosControl.Quincena = 2)
        Combo1.Visible = True
        Text1.Text = ""
        diat = 15
    Else
        Text1.Text = Left$(nombreArchivo, Len(nombreArchivo) - 4)
        Combo1.Visible = False
        diat = 0
    End If

    meselegido = datosControl.Mes
    dia_pago = datosControl.DiaPago
    QUIN = datosControl.Quincena
    cal_anual = datosControl.CalculoAnual
    MiFecha = Trim$(datosControl.fechaPago)
    exento = datosControl.ExentoInicial
    Text3.Text = Format$(exento, z1$)
    Label7.Caption = Trim$(datosControl.titulo)
    ReferOper.Mes = meselegido

    If QUIN = 1 Then
        ReferOper.dia = 15
    ElseIf QUIN = 2 Then
        ReferOper.dia = dd(meselegido)
    Else
        ReferOper.dia = 0
    End If

    Arch$ = nombreArchivo
    Arch1 = Left$(nombreArchivo, Len(nombreArchivo) - 4) & ".cmp"
    rutaComplemento = fso.BuildPath(rutaEmpresa, Arch1)

    'Verificar archivos necesarios para Form8
    If Not fso.FileExists(rutaComplemento) Then
        Err.Raise vbObjectError + 705, , "No existe el archivo CMP."
    End If
    If Not fso.FileExists("personal.dno") Then
        Err.Raise vbObjectError + 706, , "No existe personal.dno."
    End If
    If Not fso.FileExists("maestro.dno") Then
        Err.Raise vbObjectError + 707, , "No existe maestro.dno."
    End If
    If Not fso.FileExists("bnxcla.dno") Then
        Err.Raise vbObjectError + 708, , "No existe bnxcla.dno."
    End If

    Close 2, 6, 8, 12, 14

    Open "personal.dno" For Random As #2 Len = Len(personal)
    Open "maestro.dno" For Random As #8 Len = Len(maestro)
    Open rutaNomina For Random Access Read As #6 Len = Len(nomina)
    Open rutaComplemento For Random As #14 Len = Len(nom_com)
    Open "bnxcla.dno" For Random As #12 Len = Len(Clbnx)

    If LOF(6) Mod Len(nomina) <> 0 Then
        Err.Raise vbObjectError + 709, , "Archivo NOM incompleto."
    End If

    registros = LOF(6) \ Len(nomina)
    Dm = LOF(2) \ Len(personal)

    If registros <= 0 Or registros > Dm Then
        Err.Raise vbObjectError + 710, , "Los registros de nomina y personal no coinciden."
    End If

    'Validar estructura de archivos auxiliares
    If LOF(8) Mod Len(maestro) <> 0 Then
        Err.Raise vbObjectError + 711, , "Archivo maestro incompleto."
    End If

    If LOF(14) Mod Len(nom_com) <> 0 Then
        Err.Raise vbObjectError + 712, , "Archivo CMP incompleto."
    End If

    If LOF(12) Mod Len(Clbnx) <> 0 Then
        Err.Raise vbObjectError + 713, , "Archivo Banamex incompleto."
    End If

    'Obtener cantidad real de registros
    totalMaestro = LOF(8) \ Len(maestro)
    totalCmp = LOF(14) \ Len(nom_com)

    ConNom1.Redraw = False
    ConNom1.Clear
    ConNom1.Cols = 25
    ConNom1.Rows = registros + 3
    ConNom1.Row = 0
    ConNom1.Col = 0
    define
    limite = 0
    
    Set mRegistrosOmitidos = CreateObject("Scripting.Dictionary")

    'Recuperar exclusivamente los movimientos archivados
    For registro = 1 To registros

        Get #6, registro, nomina

        If TieneImportesArchivados() Then
            'Validar solamente registros con movimientos
            If registro > totalMaestro Then
                Err.Raise vbObjectError + 711, , "Archivo maestro incompleto. Registro: " & registro
            End If

            If registro > totalCmp Then
                Err.Raise vbObjectError + 712, , "Archivo CMP incompleto. Registro: " & registro
            End If

            Get #2, registro, personal
            Get #8, registro, maestro

            regtro = registro

            limite = limite + 1

            ConNom1.Row = limite
            ConNom1.Col = 0
            ConNom1.Text = Format$(registro, "#####")
            carganom
        Else
            'Conservar los registros que no se muestran
            mRegistrosOmitidos.Add CStr(registro), True
        End If
    Next registro

    If limite = 0 Then
        Err.Raise vbObjectError + 714, , "La nomina no contiene registros."
    End If

    ConNom1.Row = 0
    ConNom1.RowSel = 0
    ConNom1.Col = 0
    ConNom1.ColSel = 0
    ConNom1.Rows = limite + 3
    sumavert
    ConNom1.Row = 1
    ConNom1.Col = 2
    ConNom1.Redraw = True
    mRutaNominaActiva = rutaNomina
    mRestaurandoNomina = False
    archiva_o = 0
    FijarDatosCaptura
    CargarEdicionArchivada = True
    Exit Function

SinPermiso:
    mRestaurandoNomina = False
    MsgBox "La nomina no permite modificaciones.", vbInformation, "Captura de Nomina"
    Exit Function

ErrorCarga:
    descripcionError = Err.Description
    On Error Resume Next
    Close 2, 6, 8, 12, 14
    mRutaNominaActiva = ""
    mRestaurandoNomina = False
    archiva_o = 0
    ConNom1.Redraw = True
    On Error GoTo 0
    MsgBox "No fue posible recuperar la nomina para modificacion." & vbCrLf & descripcionError, vbExclamation, "Captura de Nomina"
End Function

Private Sub AbrirArchivoSalida(ByVal Archivo As String, ByVal canal As Integer, ByVal ancho As Long)

    If Dir$(Archivo) = "" Then
        Err.Raise vbObjectError + 902, , "No existe el archivo " & Archivo
    End If

    Open Archivo For Random Access Read As #canal Len = ancho

    If LOF(canal) Mod ancho <> 0 Then
        Err.Raise vbObjectError + 903, , "Archivo incompleto: " & Archivo
    End If
End Sub

Public Sub EjecutarSalidaVisor(ByVal Origen As MSFlexGrid, ByVal totalEmpleados As Long, ByVal rutaNomina As String, ByVal accion As String, ByVal claveObra As Long, ByVal fechaPago As Date, ByVal mesPeriodo As Integer, _
    ByVal quincenaPeriodo As Integer, ByVal anioPeriodo As Integer, ByVal tituloNomina As String)

    Dim fso As Object
    Dim rutaEmpresa As String
    Dim rutaCmp As String

    Dim filaOrigen As Long
    Dim columna As Long
    Dim filaDestino As Long
    Dim id As Long

    Dim inicio As Long
    Dim fin As Long
    Dim auxiliar As Long
    Dim individual As Boolean

    Dim descripcionError As String
    
    On Error GoTo ErrorSalida
    If Not SalidaDesdeVisor Then Exit Sub
    
    'Comprobar que existe una fila final de sumas.
    If totalEmpleados < 1 Then Exit Sub
    If Origen.Rows <> totalEmpleados + 2 Then
        Err.Raise vbObjectError + 947, , "La estructura de la nomina consultada no es valida."
    End If
    
    'La ultima fila no debe corresponder a un empleado.
    If IdRegistroValido(Origen.TextMatrix(totalEmpleados + 1, 0), id) Then
        Err.Raise vbObjectError + 948, , "La fila de sumas no se encuentra al final."
    End If
    
    Set idsSalida = CreateObject("Scripting.Dictionary")
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    rutaEmpresa = fso.GetParentFolderName(rutaNomina)
    If StrComp(rutaEmpresa, CurDir$, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 904, , "El directorio de empresa ha cambiado."
    End If

    'Solo restaurar el contexto de salida
    archiva_o = 0
    mRutaNominaActiva = ""
    mRestaurandoNomina = True
    Arch$ = fso.GetFileName(rutaNomina)
    Arch1 = fso.GetBaseName(rutaNomina) & ".cmp"
    rutaCmp = fso.BuildPath(rutaEmpresa, Arch1)

    If EsNombreNominaNormal(Arch$) Then
        N_ormal = 0
        Option1.Value = True
        Text1.Text = ""
    Else
        N_ormal = 1
        Option2.Value = True
        Text1.Text = fso.GetBaseName(rutaNomina)
    End If

    meselegido = mesPeriodo
    dia_pago = Day(fechaPago)
    QUIN = quincenaPeriodo
    empresa.ao = anioPeriodo
    MiFecha = Format$(fechaPago, "dd\/mm\/yyyy")
    Label7.Caption = tituloNomina

    comp_ti = ""
    si_hay = 0

    individual = (accion = "RECIBOS_IND" Or accion = "CHEQUES_IND")
    inicio = 1
    fin = totalEmpleados
    If individual Then
        inicio = Origen.Row
        fin = Origen.RowSel
        If inicio > fin Then
            auxiliar = inicio
            inicio = fin
            fin = auxiliar
        End If
        If inicio < 1 Then inicio = 1
        If fin > totalEmpleados Then fin = totalEmpleados
    End If

    'Copiar exclusivamente la informacion del visor
    ConNom1.Redraw = False

    ConNom1.Clear
    ConNom1.Cols = 25
    ConNom1.Rows = totalEmpleados + 3
    
    For columna = 0 To 24
        ConNom1.TextMatrix(0, columna) = Origen.TextMatrix(0, columna)
    Next columna
    filaDestino = 0
    For filaOrigen = inicio To fin
        If individual Then
            If Origen.RowHeight(filaOrigen) = 0 Then
                GoTo SiguienteFila
            End If
        End If
        If Not IdRegistroValido(Origen.TextMatrix(filaOrigen, 0), id) Then
            Err.Raise vbObjectError + 905, , "Identificador invalido en la fila " & filaOrigen
        End If
        
        'Impedir que un empleado se procese dos veces.
        If idsSalida.Exists(CStr(id)) Then
            Err.Raise vbObjectError + 949, , "El empleado " & id & " se encuentra duplicado en la nomina."
        End If
        
        idsSalida.Add CStr(id), True
        
        filaDestino = filaDestino + 1
        For columna = 0 To 24
            ConNom1.TextMatrix(filaDestino, columna) = Origen.TextMatrix(filaOrigen, columna)
        Next columna

SiguienteFila:
    Next filaOrigen
    limite = filaDestino

    If limite = 0 Then
        MsgBox "No hay empleados seleccionados.", vbInformation
        GoTo Salida
    End If

    'Mantener la estructura esperada por CFDI y Poliza
    ConNom1.Rows = limite + 3
    ConNom1.Redraw = True

    'Abrir exclusivamente los archivos necesarios
    Close #2, #8, #14

    VisorTieneCMP = False
    Select Case accion
        Case "BANAMEX", "DISTRIBUCION", "CFDI", "RECIBOS", "RECIBOS_IND", "CHEQUES", "CHEQUES_IND"
            AbrirArchivoSalida "personal.dno", 2, Len(personal)
    End Select
    If accion = "DISTRIBUCION" Or (accion = "NOMINA" And claveObra <> 10001) Then
        AbrirArchivoSalida "maestro.dno", 8, Len(maestro)
    End If
    If accion = "CFDI" Or accion = "DETALLE" Or accion = "RECIBOS" Or accion = "RECIBOS_IND" Then
        If fso.FileExists(rutaCmp) Then
            AbrirArchivoSalida rutaCmp, 14, Len(nom_com)
            VisorTieneCMP = True
        End If
    End If

    'Validar registros antes de generar una salida
    For filaDestino = 1 To limite
        id = CLng(ConNom1.TextMatrix(filaDestino, 0))
        Select Case accion
            Case "BANAMEX", "DISTRIBUCION", "CFDI", "RECIBOS", "RECIBOS_IND", "CHEQUES", "CHEQUES_IND"
                ExigirRegistroSalida 2, id, Len(personal), "personal.dno"
        End Select
        If accion = "DISTRIBUCION" Or (accion = "NOMINA" And claveObra <> 10001) Then
            ExigirRegistroSalida 8, id, Len(maestro), "maestro.dno"
        End If
        If accion = "CFDI" Or accion = "DETALLE" Then
            If Not ExisteCMPVisor(id) Then
                Err.Raise vbObjectError + 906, , "No existe informacion CMP del empleado " & id
            End If
        End If
    Next filaDestino

    'Ejecutar solamente procedimientos de salida
    Select Case accion
        Case "BANAMEX"
            GenerarBanamexVisor
        Case "DISTRIBUCION"
            final = limite
            Poliza.Show vbModal
        Case "CFDI"
            NOMCF2.Show vbModal
        Case "NOMINA"
        Select Case claveObra
            Case 10001
                comp_ti = ""
            Case 10002
                comp_ti = "de todas las Obras"
            Case 9000
                comp_ti = "de Oficina Central"
            Case Else
                comp_ti = "Obra " & claveObra
        End Select
        impr_nomina CInt(claveObra)
        Case "RECIBOS", "RECIBOS_IND"
            lin_rbo 1, limite
        Case "CHEQUES", "CHEQUES_IND"
            lin_che 1, limite
        Case "DETALLE"
            CapDetImp_Click
        Case "AJUSTAR_CHEQUES"
            AJTECH.Show vbModal
        Case "DIRECTORIO_OBRA"
            cheobra_Click 3
    End Select
    GoTo Salida

ErrorSalida:
    descripcionError = Err.Description
    On Error Resume Next
    Printer.KillDoc
Salida:
    On Error Resume Next
    Dim ventanaSalida As Form

    For Each ventanaSalida In Forms
        Select Case ventanaSalida.name
            Case "TREXC", "Poliza", "NOMCF2", "AJTECH"
                Unload ventanaSalida
        End Select
    Next ventanaSalida

    Close #2, #7, #8, #9, #10, #11, #12, #13, #14
    
    ConNom1.Redraw = True
    VisorTieneCMP = False

    On Error GoTo 0

    If descripcionError <> "" Then
        MsgBox "No fue posible generar la salida." & vbCrLf & descripcionError, vbExclamation, "Visor de nomina"
    End If
End Sub

Private Function CampoNumericoBanamex(ByVal dato As String, ByVal Longitud As Integer) As String

    dato = Trim$(Replace(dato, vbNullChar, ""))

    If dato = "" Or dato Like "*[!0-9]*" Then
        Err.Raise vbObjectError + 910, , "Dato bancario numerico invalido."
    End If

    If Len(dato) > Longitud Then
        Err.Raise vbObjectError + 911, , "Longitud de dato bancario incorrecta."
    End If
    CampoNumericoBanamex = String$(Longitud - Len(dato), "0") & dato
End Function
    
Private Function ImporteBanamexVisor(ByVal importe As Currency) As String

    If importe < 0 Then
        Err.Raise vbObjectError + 912, , "No se permiten importes bancarios negativos."
    End If
    ImporteBanamexVisor = CampoNumericoBanamex(Format$(importe * 100, "0"), 18)

End Function

Private Sub GenerarBanamexVisor()

    Dim Datos As da_id

    Dim Movimientos As Collection
    Dim elemento As Variant

    Dim id As Long
    Dim r As Long
    Dim cantidad As Long
    Dim omitidos As Long
    Dim posicion As Long

    Dim importe As Currency
    Dim total As Currency

    Dim cuenta As String
    Dim claveBanco As String
    Dim tipoCuenta As String

    Dim nombreBanco As String
    Dim nombreEmpresa As String
    Dim referencia As String

    Dim fecha As Date
    Dim numeroQuincena As Integer

    Dim linea As String

    Set Movimientos = New Collection
    AbrirArchivoSalida "Empcomp.dno", 13, Len(Datos)
    ExigirRegistroSalida 13, 1, Len(Datos), "Empcomp.dno"
    
    Get #13, 1, Datos
    Close #13

    If Not FechaSalidaValida(CStr(MiFecha), fecha) Then
        Err.Raise vbObjectError + 913, , "La fecha de pago no es valida."
    End If
    If QUIN = 1 Or QUIN = 2 Then
        numeroQuincena = (meselegido - 1) * 2 + QUIN
    Else
        'Conservar referencia utilizada por nominas especiales
        numeroQuincena = Month(fecha) * 2
        If Day(fecha) <= 20 Then
            numeroQuincena = numeroQuincena - 1
        End If
    End If

    Load TREXC
    TREXC.Ex.Rows = 1

    'No utilizar el archivo de altas bancarias
    TREXC.GenBnx.Visible = False
    TREXC.GenTxt.Visible = False

    For r = 1 To limite
        id = CLng(ConNom1.TextMatrix(r, 0))
        cuenta = Trim$(Replace(ConNom1.TextMatrix(r, 24), vbNullChar, ""))
        importe = ImporteVisor(ConNom1.TextMatrix(r, 20))

        If cuenta = "" Or importe <= 0 Then
            omitidos = omitidos + 1
            GoTo SiguienteEmpleado
        End If
        
        If Val(Replace(cuenta, "-", "")) <= 1 Then
            omitidos = omitidos + 1
            GoTo SiguienteEmpleado
        End If

        Get #2, id, personal
        posicion = InStr(cuenta, "-")

        If posicion > 0 Then
            tipoCuenta = "01"
            claveBanco = CampoNumericoBanamex(Left$(cuenta, posicion - 1), 13) & CampoNumericoBanamex(Mid$(cuenta, posicion + 1), 7)
        Else
            tipoCuenta = "03"
            claveBanco = CampoNumericoBanamex(cuenta, 20)
        End If

        nombreBanco = Trim$(personal.nom) & vbTab & Trim$(personal.ape1) & vbTab & Trim$(personal.ape2)
        nombreBanco = Left$(nombreBanco & Space$(55), 55)
        referencia = Space$(8) & "01"
        linea = "30001" & ImporteBanamexVisor(importe) & tipoCuenta & claveBanco & Space$(30) & referencia & nombreBanco
        If tipoCuenta = "01" Then
            linea = linea & "NOMINA" & Space$(34) & "NOMINA" & Space$(18) & String$(10, "0") & "100"
        Else
            linea = linea & "NOMINA" & Space$(58) & String$(10, "0") & "100"
        End If
        Movimientos.Add linea
        cantidad = cantidad + 1
        total = total + importe
        TREXC.Ex.AddItem cuenta & vbTab & Trim$(personal.nom) & vbTab & Trim$(personal.ape1) & vbTab & Trim$(personal.ape2) & vbTab & Format$(importe, "#,##0.00") & vbTab & CStr(id) & vbTab & " " & vbTab & Left$(Label7.Caption, 7) & vbTab & "Mismo dia" & vbTab & CStr(cantidad)

SiguienteEmpleado:
    Next r
    If cantidad = 0 Then
        MsgBox "No existen pagos con cuenta bancaria e importe positivo.", vbInformation
        Exit Sub
    End If

    nombreEmpresa = Left$(Left$(empresa.name, 35) & Space$(36), 36)

    'Validar encabezado y cuenta de cargo antes de escribir
    Dim encabezado As String
    Dim cargo As String
    Dim cierre As String

    encabezado = "1" & CampoNumericoBanamex(Datos.clte, 12) & Format$(fecha, "ddmmyy") & CampoNumericoBanamex(CStr(numeroQuincena), 4) & nombreEmpresa & "QUIN" & Space$(16) & "05" & Space$(40) & "B00"
    cargo = "21001" & ImporteBanamexVisor(total) & "01" & CampoNumericoBanamex(Datos.suc, 4) & CampoNumericoBanamex(Datos.cta, 20) & Space$(20)
    cierre = "4001" & CampoNumericoBanamex(CStr(cantidad), 6) & ImporteBanamexVisor(total) & "000001" & ImporteBanamexVisor(total)

    If MsgBox("Se generara el archivo quin.txt." & vbCrLf & "Pagos: " & cantidad & vbCrLf & "Total: " & Format$(total, "#,##0.00") & vbCrLf & "Registros sin cuenta o pago positivo: " & omitidos & vbCrLf & vbCrLf & _
        "Verifique que estos pagos no hayan sido dispersados." & vbCrLf & "Desea continuar?", vbYesNo + vbQuestion, "Archivo Banamex") <> vbYes Then
        Exit Sub
    End If

    If Dir$("quin.txt") <> "" Then
        If MsgBox("El archivo quin.txt ya existe. Desea reemplazarlo?", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    End If

    Open "quin.txt" For Output As #11

    Print #11, encabezado
    Print #11, cargo

    For Each elemento In Movimientos
        Print #11, CStr(elemento)
    Next elemento
    Print #11, cierre
    Close #11

    TREXC.Show vbModal

End Sub

Private Sub SeleccionarDirectorioObraVisor()

    Dim fso As Object
    Dim carpeta As String
    Dim rutaAnterior As String

    On Error GoTo Salida

    rutaAnterior = CurDir$

    Set fso = CreateObject("Scripting.FileSystemObject")
    
    CommonDialog1.CancelError = True
    CommonDialog1.Flags = cdlOFNNoChangeDir Or cdlOFNFileMustExist
    CommonDialog1.FileName = "CATAUX"
    CommonDialog1.ShowOpen
    carpeta = fso.GetParentFolderName(CommonDialog1.FileName)

    If Not fso.FileExists(fso.BuildPath(carpeta, "Cataux")) Then
        MsgBox "No existe el catalogo CATAUX.", vbExclamation
        GoTo Salida
    End If
    dir_obras = carpeta & "\"

Salida:
    On Error Resume Next
    If rutaAnterior <> "" Then ChDir rutaAnterior
End Sub

