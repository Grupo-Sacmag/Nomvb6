VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FormViewer 
   Caption         =   "Visualizador de Nomina Hist�rica"
   ClientHeight    =   8220
   ClientLeft      =   60
   ClientTop       =   645
   ClientWidth     =   17490
   LinkTopic       =   "FormViewer"
   ScaleHeight     =   8220
   ScaleWidth      =   17490
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdModificar 
      Caption         =   "Modificar"
      Height          =   375
      Left            =   5040
      TabIndex        =   9
      Top             =   120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton CmdLimpiarFiltro 
      Caption         =   "Limpiar"
      Height          =   375
      Left            =   16320
      TabIndex        =   8
      Top             =   120
      Width           =   1000
   End
   Begin VB.TextBox TxtBuscar 
      Height          =   315
      Left            =   13200
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   120
      Width           =   3000
   End
   Begin VB.CommandButton CmdCopyAll 
      Caption         =   "Copiar Todo"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1335
   End
   Begin VB.CommandButton CmdCopySel 
      Caption         =   "Copiar Selecci�n"
      Height          =   375
      Left            =   1680
      TabIndex        =   2
      Top             =   120
      Width           =   1575
   End
   Begin VB.CommandButton CmdExit 
      Caption         =   "Regresar"
      Height          =   375
      Left            =   3480
      TabIndex        =   3
      Top             =   120
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid ConNom1 
      Height          =   7200
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   17265
      _ExtentX        =   30454
      _ExtentY        =   12700
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   7845
      Visible         =   0   'False
      Width           =   17265
      _ExtentX        =   30454
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label Label1 
      Caption         =   "Buscar:"
      Height          =   255
      Left            =   12480
      TabIndex        =   7
      Top             =   240
      Width           =   495
   End
   Begin VB.Label LblFile 
      Caption         =   "Archivo:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7200
      TabIndex        =   4
      Top             =   120
      Width           =   4995
   End
   Begin VB.Menu mnuOrdenar 
      Caption         =   "Ordenar"
      Begin VB.Menu mnuOrdenarID 
         Caption         =   "Por ID"
         Begin VB.Menu mnuIDDesc 
            Caption         =   "Mayor a Menor"
         End
         Begin VB.Menu mnuIDAsc 
            Caption         =   "Menor a Mayor"
         End
      End
      Begin VB.Menu mnuOrdenarNombre 
         Caption         =   "Por Nombre"
         Begin VB.Menu mnuNombreAsc 
            Caption         =   "A - Z"
         End
         Begin VB.Menu mnuNombreDesc 
            Caption         =   "Z - A"
         End
      End
   End
   Begin VB.Menu mnuExcel 
      Caption         =   "Excel"
      Begin VB.Menu mnuExportarExcel 
         Caption         =   "Exportar a Excel"
      End
   End
   Begin VB.Menu mnuPortapapeles 
      Caption         =   "Portapapeles"
      Begin VB.Menu mnuCopiarTodo 
         Caption         =   "Copiar todo"
      End
      Begin VB.Menu mnuCopiarSeleccion 
         Caption         =   "Copiar selecci�n"
      End
   End
   Begin VB.Menu mnuCapturaVisor 
      Caption         =   "&Captura"
      Enabled         =   0   'False
      Begin VB.Menu mnuBanamexVisor 
         Caption         =   "&Archivo Banamex"
      End
      Begin VB.Menu mnuDistribucionVisor 
         Caption         =   "&Distribucion Nomina"
      End
      Begin VB.Menu mnuCFDIVisor 
         Caption         =   "C&FDI"
         Shortcut        =   {F6}
      End
   End
   Begin VB.Menu mnuImpresionVisor 
      Caption         =   "&Impresion"
      Enabled         =   0   'False
      Begin VB.Menu mnuNominaVisor 
         Caption         =   "&Nomina"
         Begin VB.Menu mnuNominaTotalVisor 
            Caption         =   "Nomina Total"
         End
         Begin VB.Menu mnuTodasObrasVisor 
            Caption         =   "Todas las Obras"
         End
         Begin VB.Menu mnuOficinaVisor 
            Caption         =   "Nomina Oficina"
         End
         Begin VB.Menu mnuObraVisor 
            Caption         =   "Obra"
            Index           =   0
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuRecibosVisor 
         Caption         =   "&Recibos"
         Begin VB.Menu mnuRecibosTodosVisor 
            Caption         =   "&Todos"
         End
         Begin VB.Menu mnuRecibosIndVisor 
            Caption         =   "&Individuales"
         End
      End
      Begin VB.Menu mnuChequesVisor 
         Caption         =   "&Cheques"
         Begin VB.Menu mnuAjustarChequeVisor 
            Caption         =   "&Ajustar impresion"
         End
         Begin VB.Menu mnuChequesIndVisor 
            Caption         =   "&Individuales"
         End
         Begin VB.Menu mnuChequesTodosVisor 
            Caption         =   "&Totales"
         End
         Begin VB.Menu mnuDirectorioObraVisor 
            Caption         =   "&Directorio de obra"
         End
      End
      Begin VB.Menu mnuDetalleVisor 
         Caption         =   "&Detalle Calculo Imptos"
      End
   End
End
Attribute VB_Name = "FormViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim N_ormal As Integer
Dim diat As Double
Dim Arch As String
Dim Arch1 As String

Dim Dm As Long
Dim nm As Long
Dim fi_nm As Long
Dim limite As Long
Dim renglon As Long

Private cargandoNomina As Boolean

Public CargaCorrecta As Boolean

Private mRutaNominaVista As String
Private mEsNuevaVersion As Boolean
Private mTotalBnx As Long

Private Const FILA_INICIO_DATOS As Long = 1
Private Const COL_BUSQUEDA As Long = 1

Private ordenAscendente As Boolean
Private textoFiltro As String

Private Const COL_ID As Long = 0
Private Const COL_NOMBRE As Long = 1

Private mProcesandoSalida As Boolean
Private mDirectorioObrasAnterior As String

Private Sub CmdLimpiarFiltro_Click()

    Dim i As Long
    Dim UltimaFila As Long

    If cargandoNomina Then Exit Sub

    TxtBuscar.Text = ""
    textoFiltro = ""

    If ConNom1.Rows <= 1 Then Exit Sub

    UltimaFila = limite

    If UltimaFila > ConNom1.Rows - 2 Then
        UltimaFila = ConNom1.Rows - 2
    End If

    If UltimaFila >= 1 Then

        For i = FILA_INICIO_DATOS To UltimaFila

            If Trim$(ConNom1.TextMatrix(i, COL_NOMBRE)) <> "" Then

                ConNom1.RowHeight(i) = -1

            Else

                ConNom1.RowHeight(i) = 0

            End If

        Next i

    End If

    If limite + 1 >= 0 And limite + 1 < ConNom1.Rows Then
        ConNom1.RowHeight(limite + 1) = -1
    End If

    If ConNom1.Rows > 1 Then
        ConNom1.Row = 1
        ConNom1.Col = 0
    End If

End Sub

Private Sub Form_Load()
    
    mDirectorioObrasAnterior = dir_obras
    cargandoNomina = True
    CargaCorrecta = False

    If z1$ = "" Then
        z1$ = "###,###,##0.00"
    End If

    limite = 0
    renglon = 0
    nm = 0
    fi_nm = 0
    Dm = 0

    textoFiltro = ""

    TxtBuscar.Text = ""

    ConNom1.SelectionMode = flexSelectionByRange
    ConNom1.AllowUserResizing = flexResizeColumns

    cargandoNomina = False

End Sub

Private Sub Form_Activate()
    Static hVentanaConfigurada As Long
    ConfigurarVentanaTareas Me.hWnd, hVentanaConfigurada
End Sub

Public Sub LoadPayroll(ByVal fName As String)

    On Error GoTo ErrorHandler

    Dim nameOnly As String
    Dim pos As Long
    Dim rutaBase As String

    Dim r As Long
    Dim yavas As Integer

    Dim datosControl As ControlFechaNomina
    Dim estadoControl As Integer
    Dim fso As Object

    Dim numeroError As Long
    Dim descripcionError As String


    '========================================================
    ' INICIO DE CARGA
    '========================================================
    mRutaNominaVista = fName
    mEsNuevaVersion = False
    CargaCorrecta = False
    mnuCapturaVisor.Enabled = False
    mnuImpresionVisor.Enabled = False
    
    mTotalBnx = 0
    CmdModificar.Visible = False

    Set fso = CreateObject("Scripting.FileSystemObject")

    CerrarArchivosVisor
    
    '========================================================
    ' REINICIAR ESTADO DE LA NOMINA ANTERIOR
    '========================================================
    limite = 0
    renglon = 0

    nm = 0
    fi_nm = 0
    Dm = 0

    textoFiltro = ""
    TxtBuscar.Text = ""

    '========================================================
    ' OBTENER NOMBRE Y RUTA
    '========================================================
    nameOnly = fName

    pos = InStrRev(fName, "\")

    If pos > 0 Then
        nameOnly = Mid$(fName, pos + 1)
        rutaBase = Left$(fName, pos)
    Else
        rutaBase = CurDir$
        If Right$(rutaBase, 1) <> "\" Then
            rutaBase = rutaBase & "\"
        End If
    End If
    
    LblFile.Caption = "Archivo: " & nameOnly

    '========================================================
    ' VALIDAR NOMBRE
    '========================================================
    If Len(nameOnly) < 5 Then
        MsgBox "El nombre del archivo de n�mina no es v�lido.", vbExclamation, "Visor de n�mina"
        GoTo Salida
    End If

    '========================================================
    ' ABRIR PERSONAL.DNO
    '========================================================
    Open rutaBase & "personal.dno" For Random Access Read As #2 Len = Len(personal)
    
    If LOF(2) Mod Len(personal) <> 0 Then
        Err.Raise vbObjectError + 702, "Visor de Nomina", "El archivo personal.dno tiene registros incompletos."
    End If
    
    Dm = LOF(2) / Len(personal)

    If Dm <= 0 Then
        MsgBox "No existe informaci�n v�lida en personal.dno." & vbCrLf & "No se puede abrir la n�mina.", vbCritical, "Error"
        GoTo Salida
    End If

    '========================================================
    ' DETERMINAR NOMINA NORMAL / ESPECIAL
    '========================================================

    estadoControl = LeerControlNomina(fName, datosControl)
    mEsNuevaVersion = False

    If estadoControl = 1 Then
        mEsNuevaVersion = (datosControl.Version = 2)
    End If

    'Identificar por el nombre del archivo
    If EsNombreNominaNormal(nameOnly) Then
        N_ormal = 0
    Else
        N_ormal = 1
    End If

    If N_ormal = 0 Then
        diat = 15
    Else
        diat = 0
    End If

    '========================================================
    ' ARCHIVOS
    '========================================================

    Arch = fName

    Arch1 = rutaBase & _
            Left$(nameOnly, Len(nameOnly) - 4) & ".cmp"


    '========================================================
    ' ABRIR NOMINA
    '========================================================

    Open Arch For Random Access Read As #6 Len = Len(nomina)
       
    If LOF(6) Mod Len(nomina) <> 0 Then
        Err.Raise vbObjectError + 703, "Visor de Nomina", "El archivo NOM contiene registros incompletos."
    End If

    nm = LOF(6) / Len(nomina)


    If nm <= 0 Then

        MsgBox "El archivo de n�mina est� vac�o o no contiene registros.", _
               vbInformation, "Visor de N�mina"

        GoTo Salida

    End If


    '========================================================
    ' ABRIR ARCHIVOS AUXILIARES
    '========================================================
    
    'Cuenta bancaria opcional para consulta
    If fso.FileExists(rutaBase & "bnxcla.dno") Then
        Open rutaBase & "bnxcla.dno" For Random Access Read As #12 Len = Len(Clbnx)
        mTotalBnx = LOF(12) \ Len(Clbnx)
    End If
    '========================================================
    ' DETERMINAR NUMERO SEGURO DE REGISTROS
    '========================================================
    '
    ' Solamente NOM y personal.dno son indispensables
    ' para determinar hasta d�nde se puede recorrer.
    '
    ' maestro y cmp se protegen individualmente.
    '
    '========================================================

    If nm < Dm Then
        fi_nm = nm
    Else
        fi_nm = Dm
    End If
    If fi_nm <= 0 Then
        MsgBox "No existen registros compatibles entre la n�mina y personal.dno.", vbInformation, "Visor de N�mina"
        GoTo Salida
    End If

    '========================================================
    ' PREPARAR GRID COMPLETAMENTE DESDE CERO
    '========================================================

    ConNom1.Redraw = False

    ConNom1.Clear

    'Primero las columnas
    ConNom1.Cols = 25

    'Despu�s las filas
    ConNom1.Rows = fi_nm + 2

    'Restablecer selecci�n ANTES de trabajar
    ConNom1.Row = 0
    ConNom1.RowSel = 0

    ConNom1.Col = 0
    ConNom1.ColSel = 0

    define

    limite = 0
    renglon = 0


    '========================================================
    ' PROGRESSBAR
    '========================================================

    ProgressBar1.Visible = True
    ProgressBar1.Min = 0
    ProgressBar1.Max = fi_nm
    ProgressBar1.Value = 0


    '========================================================
    ' LEER REGISTROS
    '========================================================
    For r = 1 To fi_nm
        ProgressBar1.Value = r
        
        '--------------------------------------------
        ' NOMINA
        '--------------------------------------------
        Get #6, r, nomina

        '--------------------------------------------
        ' PERSONAL
        '--------------------------------------------
        Get #2, r, personal

        '--------------------------------------------
        ' VERIFICAR SI TIENE INFORMACION
        '--------------------------------------------
        yavas = 0
        verifica yavas

        If yavas > 0 Then
            renglon = renglon + 1
            If renglon >= ConNom1.Rows Then
                ConNom1.Rows = renglon + 2
            End If
            ConNom1.Row = renglon
            ConNom1.Col = 0
            ConNom1.Text = Format$(r, "#####")
            limite = limite + 1
            regtro = r
            carganom
        End If
    Next r

    '========================================================
    ' ELIMINAR REGISTROS SIN INFORMACION
    '========================================================
    eliminacion
    ConNom1.Row = 0
    ConNom1.RowSel = 0
    ConNom1.Col = 0
    ConNom1.ColSel = 0


    '========================================================
    ' AJUSTAR AL NUMERO REAL DE REGISTROS
    '========================================================
    If limite < 0 Then limite = 0
    ConNom1.Rows = limite + 2

    '========================================================
    ' SUMAS
    '========================================================
    sumavert

    '========================================================
    ' DEJAR SELECCION EN UNA FILA VALIDA
    '========================================================
    If limite > 0 Then
        ConNom1.Row = 1
        ConNom1.RowSel = 1
    Else
        ConNom1.Row = 0
        ConNom1.RowSel = 0
    End If

    ConNom1.Col = 0
    ConNom1.ColSel = 0


    '========================================================
    ' FINALIZAR CORRECTAMENTE
    '========================================================
    ConNom1.Redraw = True
    ProgressBar1.Visible = False
    CargaCorrecta = True
    CmdModificar.Visible = False
    mnuCapturaVisor.Enabled = (limite > 0)
    mnuImpresionVisor.Enabled = (limite > 0)

    CargarMenuObrasVisor

    If nm <= Dm Then
        CmdModificar.Visible = NominaPuedeModificarse(mRutaNominaVista)
    End If
    GoTo Salida
    
    '============================================================
    ' ERROR
    '============================================================
ErrorHandler:

    numeroError = Err.Number
    descripcionError = Err.Description

    CargaCorrecta = False
    CmdModificar.Visible = False

    On Error Resume Next

    ConNom1.Redraw = True
    ProgressBar1.Visible = False

    On Error GoTo 0

    MsgBox "Error al cargar la n�mina." & vbCrLf & "N�mero: " & numeroError & vbCrLf & "Descripci�n: " & descripcionError, vbCritical, "Error"

    '============================================================
    ' SALIDA COMUN
    '============================================================
Salida:
    CerrarArchivosVisor
    cargandoNomina = False
End Sub

Sub carganom()

    Dim ingresos As Currency
    Dim deducciones As Currency
    Dim neto As Currency

    Dim ii As Integer
    Dim li As Long

    ConNom1.TextMatrix(ConNom1.Row, 1) = _
        RTrim$(personal.ape1) & " " & _
        RTrim$(personal.ape2) & " " & _
        RTrim$(personal.nom)

    li = ConNom1.Row
    ii = 2


    If nomina.dias <> 0 Then
        ConNom1.TextMatrix(li, 2) = Format$(nomina.dias, "##0.00")
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.sueldo <> 0 Then
        ConNom1.TextMatrix(li, 3) = Format$(nomina.sueldo, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.hs_nor <> 0 Then
        ConNom1.TextMatrix(li, 4) = Format$(nomina.hs_nor, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If N_ormal = 1 Then

        If nomina.aguin <> 0 Then
            ConNom1.TextMatrix(li, 5) = Format$(nomina.aguin, z1$)
        Else
            ConNom1.TextMatrix(li, ii) = ""
        End If

    Else

        If nomina.hs_dbl <> 0 Then
            ConNom1.TextMatrix(li, 5) = Format$(nomina.hs_dbl, z1$)
        Else
            ConNom1.TextMatrix(li, ii) = ""
        End If

    End If

    ii = ii + 1


    If N_ormal = 1 Then

        If nomina.ptu <> 0 Then
            ConNom1.TextMatrix(li, 6) = Format$(nomina.ptu, z1$)
        Else
            ConNom1.TextMatrix(li, ii) = ""
        End If

    Else

        If nomina.hs_tri <> 0 Then
            ConNom1.TextMatrix(li, 6) = Format$(nomina.hs_tri, z1$)
        Else
            ConNom1.TextMatrix(li, ii) = ""
        End If

    End If

    ii = ii + 1


    If nomina.viaticos <> 0 Then
        ConNom1.TextMatrix(li, 7) = Format$(nomina.viaticos, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.pvac <> 0 Then
        ConNom1.TextMatrix(li, 8) = Format$(nomina.pvac, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.otras <> 0 Then
        ConNom1.TextMatrix(li, 9) = Format$(nomina.otras, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.exentos <> 0 Then
        ConNom1.TextMatrix(li, 10) = Format$(nomina.exentos, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If
    
    ii = ii + 1
    
    ingresos = nomina.sueldo + nomina.hs_nor + nomina.hs_dbl + nomina.hs_tri + nomina.aguin + nomina.ptu + nomina.viaticos + nomina.pvac + nomina.otras + nomina.exentos

    If ingresos <> 0 Then
        ConNom1.TextMatrix(li, 11) = Format$(ingresos, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1

    If nomina.ispt <> 0 Then
        ConNom1.TextMatrix(li, 12) = Format$(nomina.ispt, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1

    If nomina.crdsal <> 0 Then
        ConNom1.TextMatrix(li, 13) = Format$(nomina.crdsal, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.imss <> 0 Then
        ConNom1.TextMatrix(li, 14) = Format$(nomina.imss, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.prestamos <> 0 Then
        ConNom1.TextMatrix(li, 15) = Format$(nomina.prestamos, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.fonacot <> 0 Then
        ConNom1.TextMatrix(li, 16) = Format$(nomina.fonacot, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.telefono <> 0 Then
        ConNom1.TextMatrix(li, 17) = Format$(nomina.telefono, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    If nomina.otraded <> 0 Then
        ConNom1.TextMatrix(li, 18) = Format$(nomina.otraded, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    deducciones = nomina.crdsal + _
                  nomina.ispt + _
                  nomina.imss + _
                  nomina.prestamos + _
                  nomina.fonacot + _
                  nomina.telefono + _
                  nomina.otraded


    If deducciones <> 0 Then
        ConNom1.TextMatrix(li, 19) = Format$(deducciones, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If

    ii = ii + 1


    neto = ingresos - deducciones


    If neto <> 0 Then
        ConNom1.TextMatrix(li, 20) = Format$(neto, z1$)
    Else
        ConNom1.TextMatrix(li, ii) = ""
    End If


    ConNom1.TextMatrix(li, 21) = "0"
    ConNom1.TextMatrix(li, 22) = "0"
    ConNom1.TextMatrix(li, 23) = "0"


    If N_ormal = 1 Then
        ConNom1.TextMatrix(li, 23) = "1"
    End If


    '========================================================
    ' BANAMEX
    '========================================================

    If regtro > 0 Then
        If regtro <= mTotalBnx Then
            Get #12, regtro, Clbnx
            ConNom1.TextMatrix(li, 24) = " " & Clbnx.Q1
        Else
            ConNom1.TextMatrix(li, 24) = ""
        End If
    Else
        ConNom1.TextMatrix(li, 24) = ""
    End If
End Sub

Sub define()
     ConNom1.Cols = 25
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
      ConNom1.Col = 21: ConNom1.ColWidth(21) = 0
      ConNom1.Col = 22: ConNom1.ColWidth(22) = 0
      ConNom1.Col = 23: ConNom1.ColWidth(23) = 0
      ConNom1.Col = 24: ConNom1.CellAlignment = 4: ConNom1.ColWidth(24) = 2400: ConNom1.Text = "Banamex"
End Sub

Sub verifica(yavas)
    If nomina.dias <> 0 Then yavas = 1
    If nomina.hs_nor <> 0 Then yavas = 1
    If nomina.hs_dbl <> 0 Then yavas = 1
    If nomina.hs_tri <> 0 Then yavas = 1
    If nomina.ispt <> 0 Then yavas = 1
    If nomina.crdsal <> 0 Then yavas = 1
    If nomina.imss <> 0 Then yavas = 1
    If nomina.sueldo <> 0 Then yavas = 1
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

    Dim re As Long

    re = 1

    Do While re <= limite

        ' Si no tiene total de ingresos, se considera
        ' un registro sin informaci�n de n�mina.
        If Trim$(ConNom1.TextMatrix(re, 11)) = "" Then

            ConNom1.RemoveItem re

            limite = limite - 1

        Else

            re = re + 1

        End If

    Loop

End Sub

Sub sumavert()
    Dim Vw As Integer
    Dim late As Integer
    Dim li As Long
    Dim ii As Integer
    Dim sumv(20) As Currency
    
    ProgressBar1.Min = 0
    ProgressBar1.Max = ConNom1.Rows
    ProgressBar1.Value = 0
    ProgressBar1.Visible = True
    
    Vw = 0
    For late = 3 To 20
        sumv(late) = 0
    Next late
        
    For li = 1 To limite
        Vw = Vw + 1
        ProgressBar1.Value = li
        For late = 3 To 20
            ii = late
            If ConNom1.TextMatrix(li, ii) <> "" Then
                sumv(late) = sumv(late) + CCur(ConNom1.TextMatrix(li, ii))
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
    
    ProgressBar1.Visible = False
End Sub

Private Sub CmdCopyAll_Click()
 On Error GoTo CopyAllError

    Dim r As Long
    Dim c As Long
    Dim txt As String
    Dim filaTexto As String

    txt = ""

    For r = 0 To limite + 1

        filaTexto = ""

        For c = 0 To ConNom1.Cols - 1

            If c > 0 Then
                filaTexto = filaTexto & vbTab
            End If

            filaTexto = filaTexto & ConNom1.TextMatrix(r, c)

        Next c

        If r > 0 Then
            txt = txt & vbCrLf
        End If

        txt = txt & filaTexto

    Next r

    Clipboard.Clear
    Clipboard.SetText txt, vbCFText

    Exit Sub

CopyAllError:

    MsgBox "Error al copiar: " & Err.Description, _
           vbCritical, "Copiar informaci�n"
End Sub

Private Sub CmdCopySel_Click()
 On Error GoTo CopySelError

    Dim rStart As Long
    Dim rEnd As Long
    Dim cStart As Long
    Dim cEnd As Long
    Dim r As Long
    Dim c As Long

    Dim txt As String
    Dim filaTexto As String

    If ConNom1.Row < ConNom1.RowSel Then
        rStart = ConNom1.Row
        rEnd = ConNom1.RowSel
    Else
        rStart = ConNom1.RowSel
        rEnd = ConNom1.Row
    End If

    If ConNom1.Col < ConNom1.ColSel Then
        cStart = ConNom1.Col
        cEnd = ConNom1.ColSel
    Else
        cStart = ConNom1.ColSel
        cEnd = ConNom1.Col
    End If

    ' Nunca copiar la fila de totales si se seleccion� junto con ella
    If rEnd > limite Then
        rEnd = limite
    End If

    If rStart < 1 Then
        rStart = 1
    End If

    If rStart > rEnd Then Exit Sub

    txt = ""

    For r = rStart To rEnd

        filaTexto = ""

        For c = cStart To cEnd

            If c > cStart Then
                filaTexto = filaTexto & vbTab
            End If

            filaTexto = filaTexto & ConNom1.TextMatrix(r, c)

        Next c

        If r > rStart Then
            txt = txt & vbCrLf
        End If

        txt = txt & filaTexto

    Next r

    Clipboard.Clear
    Clipboard.SetText txt, vbCFText

    Exit Sub

CopySelError:

    MsgBox "Error al copiar selecci�n: " & Err.Description, _
           vbCritical, "Copiar selecci�n"
End Sub

Private Sub CmdExit_Click()

    Unload Me

End Sub
Private Sub Form_Unload(Cancel As Integer)
    
    dir_obras = mDirectorioObrasAnterior
    cargandoNomina = True
    CargaCorrecta = False

    CerrarArchivosVisor

End Sub

Private Sub Form_Resize()

    On Error Resume Next

    If Me.WindowState = vbMinimized Then Exit Sub

    If Me.ScaleWidth > 240 Then

        ConNom1.Width = Me.ScaleWidth - 240
        ProgressBar1.Width = Me.ScaleWidth - 240

    End If

    If Me.ScaleHeight > 1500 Then

        ConNom1.Height = Me.ScaleHeight - 1500

    End If

    If Me.ScaleHeight > 350 Then

        ProgressBar1.Top = Me.ScaleHeight - 350

    End If

End Sub

Private Sub mnuCopiarSeleccion_Click()
    CmdCopySel_Click
End Sub

Private Sub mnuCopiarTodo_Click()
    CmdCopyAll_Click
End Sub

Private Sub mnuExportarExcel_Click()
    ExportarNominaExcel
End Sub

Private Sub ExportarNominaExcel()

    On Error GoTo ErrorExcel

    Dim objXL As Object
    Dim wbXL As Object
    Dim wsXL As Object

    Dim r As Long
    Dim c As Long

    Set objXL = CreateObject("Excel.Application")

    If objXL Is Nothing Then

        MsgBox "Necesitas tener instalado Microsoft Excel.", _
               vbExclamation, "Exportar a Excel"

        Exit Sub

    End If

    Set wbXL = objXL.Workbooks.Add
    Set wsXL = wbXL.Worksheets(1)

    objXL.Visible = True

    '------------------------------------------
    ' ENCABEZADOS
    '------------------------------------------

    For c = 0 To ConNom1.Cols - 1

        If ConNom1.ColWidth(c) > 0 Then

            wsXL.Cells(1, c + 1).Value = _
                ConNom1.TextMatrix(0, c)

        End If

    Next c

    '------------------------------------------
    ' DATOS
    '------------------------------------------

    For r = 1 To limite

        For c = 0 To ConNom1.Cols - 1

            If ConNom1.ColWidth(c) > 0 Then

                wsXL.Cells(r + 1, c + 1).Value = _
                    ConNom1.TextMatrix(r, c)

            End If

        Next c

    Next r

    '------------------------------------------
    ' FILA DE TOTALES
    '------------------------------------------

    For c = 0 To ConNom1.Cols - 1

        If ConNom1.ColWidth(c) > 0 Then

            wsXL.Cells(limite + 2, c + 1).Value = _
                ConNom1.TextMatrix(limite + 1, c)

        End If

    Next c

    '------------------------------------------
    ' FORMATO
    '------------------------------------------

    With wsXL.Range( _
        wsXL.Cells(1, 1), _
        wsXL.Cells(1, ConNom1.Cols))

        .Font.Bold = True

    End With

    With wsXL.Range( _
        wsXL.Cells(limite + 2, 1), _
        wsXL.Cells(limite + 2, ConNom1.Cols))

        .Font.Bold = True

    End With

    wsXL.Columns.AutoFit

    wsXL.Activate

    Set wsXL = Nothing
    Set wbXL = Nothing
    Set objXL = Nothing

    Exit Sub

ErrorExcel:

    On Error Resume Next

    If Not objXL Is Nothing Then
        objXL.Visible = True
    End If

    MsgBox "No fue posible exportar la n�mina a Excel." & vbCrLf & _
           "Error: " & Err.Description, _
           vbCritical, "Exportar a Excel"

End Sub

Private Sub mnuIDAsc_Click()
    OrdenarEmpleadosVisor COL_ID, True
End Sub

Private Sub mnuIDDesc_Click()
    OrdenarEmpleadosVisor COL_ID, False
End Sub

Private Sub mnuNombreAsc_Click()
    OrdenarEmpleadosVisor COL_NOMBRE, True
End Sub

Private Sub mnuNombreDesc_Click()
    OrdenarEmpleadosVisor COL_NOMBRE, False
End Sub

Private Sub OrdenarEmpleadosVisor(ByVal columnaOrden As Long, ByVal ascendente As Boolean)
    Dim Datos() As String
    Dim ids() As Long
    Dim orden() As Long

    Dim fila As Long
    Dim columna As Long

    Dim i As Long
    Dim j As Long
    Dim salto As Long
    Dim temporal As Long
    Dim comparacion As Long

    Dim filaActual As Long
    Dim columnaActual As Long
    Dim nuevaFila As Long

    Dim id As Long
    Dim aplicando As Boolean
    Dim descripcionError As String

    On Error GoTo ErrorOrdenamiento

    If Not CargaCorrecta Then Exit Sub
    If cargandoNomina Then Exit Sub
    If mProcesandoSalida Then Exit Sub
    If limite <= 1 Then Exit Sub

    'Verificar estructura del visor.
    If ConNom1.Rows <> limite + 2 Then
        Err.Raise vbObjectError + 945, , "La estructura de la nomina no es valida."
    End If

    filaActual = ConNom1.Row
    columnaActual = ConNom1.Col

    If filaActual < 1 Or filaActual > limite Then
        filaActual = 1
    End If

    nuevaFila = 1

    'Reservar memoria exclusivamente para empleados.
    ReDim Datos(1 To limite, 0 To ConNom1.Cols - 1)
    ReDim ids(1 To limite)
    ReDim orden(1 To limite)

    'Conservar todas las columnas de cada empleado.
    For fila = 1 To limite
        If Not IdRegistroValido(ConNom1.TextMatrix(fila, COL_ID), id) Then
            Err.Raise vbObjectError + 946, , "Identificador invalido en la fila " & fila
        End If

        ids(fila) = id
        orden(fila) = fila

        For columna = 0 To ConNom1.Cols - 1
            Datos(fila, columna) = ConNom1.TextMatrix(fila, columna)
        Next columna
    Next fila

    'Ordenar las referencias de empleados en memoria.
    salto = limite \ 2

    Do While salto > 0
        For i = salto + 1 To limite
            temporal = orden(i)
            j = i
            Do While j > salto
                If columnaOrden = COL_ID Then
                    comparacion = Sgn(ids(orden(j - salto)) - ids(temporal))
                Else
                    comparacion = StrComp(TextoLocal(Datos(orden(j - salto), COL_NOMBRE)), TextoLocal(Datos(temporal, COL_NOMBRE)), vbTextCompare)

                    'Si coinciden los nombres, ordenar por ID.
                    If comparacion = 0 Then
                        comparacion = Sgn(ids(orden(j - salto)) - ids(temporal))
                    End If
                End If
                If Not ascendente Then
                    comparacion = -comparacion
                End If
                If comparacion <= 0 Then Exit Do
                orden(j) = orden(j - salto)
                j = j - salto
            Loop
            orden(j) = temporal
        Next i
        salto = salto \ 2
    Loop

    ConNom1.Redraw = False
    aplicando = True

    'Actualizar exclusivamente las filas de empleados.
    For fila = 1 To limite
        For columna = 0 To ConNom1.Cols - 1
            ConNom1.TextMatrix(fila, columna) = Datos(orden(fila), columna)
        Next columna

        'Conservar la seleccion del empleado original.
        If orden(fila) = filaActual Then
            nuevaFila = fila
        End If

    Next fila

    'Restablecer el filtro de busqueda, si existe.
    TxtBuscar_Change

    'La fila de sumas siempre permanece visible.
    ConNom1.RowHeight(limite + 1) = -1
    ConNom1.Row = nuevaFila
    ConNom1.RowSel = nuevaFila
    ConNom1.Col = columnaActual
    ConNom1.ColSel = columnaActual
    ConNom1.Redraw = True

    Exit Sub

ErrorOrdenamiento:
    descripcionError = Err.Description
    On Error Resume Next
    ConNom1.Redraw = True
    On Error GoTo 0
    If aplicando Then
        MsgBox "No fue posible ordenar la nomina." & vbCrLf & descripcionError & vbCrLf & "Vuelva a abrir la nomina.", vbExclamation, "Ordenar nomina"
        Unload Me
    Else
        MsgBox "No fue posible ordenar la nomina." & vbCrLf & descripcionError, vbExclamation, "Ordenar nomina"
    End If
End Sub

Private Sub TxtBuscar_Change()

    Dim i As Long
    Dim filtro As String
    Dim nombre As String
    Dim UltimaFila As Long

    'No filtrar mientras se est� cargando otra n�mina
    If cargandoNomina Then Exit Sub

    'El grid debe tener al menos encabezado + una fila
    If ConNom1.Rows <= 1 Then Exit Sub

    filtro = UCase$(Trim$(TxtBuscar.Text))
    textoFiltro = filtro

    'Nunca permitir recorrer m�s filas de las que existen
    UltimaFila = limite

    If UltimaFila > ConNom1.Rows - 2 Then
        UltimaFila = ConNom1.Rows - 2
    End If

    If UltimaFila < 1 Then Exit Sub

    For i = FILA_INICIO_DATOS To UltimaFila

        nombre = Trim$(ConNom1.TextMatrix(i, COL_NOMBRE))

        If nombre = "" Then

            ConNom1.RowHeight(i) = 0

        ElseIf filtro = "" Then

            ConNom1.RowHeight(i) = -1

        ElseIf InStr(1, UCase$(nombre), filtro, vbTextCompare) > 0 Then

            ConNom1.RowHeight(i) = -1

        Else

            ConNom1.RowHeight(i) = 0

        End If

    Next i

    'Fila de totales
    If limite + 1 >= 0 And limite + 1 < ConNom1.Rows Then
        ConNom1.RowHeight(limite + 1) = -1
    End If

End Sub

Private Sub ConNom1_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyC And (Shift And vbCtrlMask) <> 0 Then

        CmdCopySel_Click
        KeyCode = 0

    End If

End Sub

Private Sub CerrarArchivosVisor()

    On Error Resume Next

    Close #2
    Close #6
    Close #8
    Close #12
    Close #14

    On Error GoTo 0

End Sub

Private Sub CmdModificar_Click()
    If Not CargaCorrecta Then Exit Sub
    If Not NominaPuedeModificarse(mRutaNominaVista) Then
        CmdModificar.Visible = False
        MsgBox "La nomina ya no permite modificaciones.", vbInformation, "Visor de Nomina"
        Exit Sub
    End If
    RutaEdicionSolicitada = mRutaNominaVista
    Me.Hide
End Sub

Private Function PrepararPeriodoSalida(ByVal accion As String, ByRef fechaPago As Date, ByRef mesPeriodo As Integer, ByRef quincenaPeriodo As Integer, ByRef anioPeriodo As Integer, ByRef tituloNomina As String) As Boolean

    Dim Datos As ControlFechaNomina
    Dim Estado As Integer
    Dim fso As Object
    Dim nombre As String
    Dim fechaTexto As String
    Dim fechaPropuesta As String
    Dim i As Integer
    Dim requiereFecha As Boolean

    PrepararPeriodoSalida = False

    Set fso = CreateObject("Scripting.FileSystemObject")

    nombre = UCase$(fso.GetBaseName(mRutaNominaVista))
    Estado = LeerControlNomina(mRutaNominaVista, Datos)

    If EsNombreNominaNormal(mRutaNominaVista) Then
        For i = 1 To 12
            If Left$(UCase$(Trim$(mm(i))), 3) = Left$(nombre, 3) Then

                mesPeriodo = i
                Exit For
            End If
        Next i

        quincenaPeriodo = Val(Mid$(nombre, 4, 1))
        anioPeriodo = Val(Right$(nombre, 4))

        If mesPeriodo = 0 Then Exit Function

        tituloNomina = "Nomina de la " & quincenaPeriodo & "a. quincena de " & Trim$(mm(mesPeriodo)) & " de " & anioPeriodo
    Else
        tituloNomina = nombre
        If Estado = 1 Then
            anioPeriodo = Datos.anio
            mesPeriodo = Datos.Mes
            quincenaPeriodo = Datos.Quincena
        End If
    End If
    If Estado = 1 Then
        If Trim$(Datos.titulo) <> "" Then
            tituloNomina = Trim$(Datos.titulo)
        End If
        fechaPropuesta = Trim$(Datos.fechaPago)
    End If

    requiereFecha = (accion = "BANAMEX" Or accion = "CFDI" Or accion = "RECIBOS" Or accion = "RECIBOS_IND" Or accion = "CHEQUES" Or accion = "CHEQUES_IND")
    
    If accion = "NOMINA" Or accion = "DETALLE" Then
        If anioPeriodo = 0 Then requiereFecha = True
    End If
    If requiereFecha Then
        'Confirmar la fecha original, no utilizar la fecha actual
        fechaTexto = InputBox("Confirme la fecha de pago de la nomina (dd/mm/aaaa).", "Datos de la nomina consultada", fechaPropuesta)
        If fechaTexto = "" Then Exit Function
        If Not FechaSalidaValida(fechaTexto, fechaPago) Then
            MsgBox "La fecha de pago no es valida.", vbExclamation
            Exit Function
        End If
        If anioPeriodo = 0 Then anioPeriodo = Year(fechaPago)
        If mesPeriodo = 0 Then mesPeriodo = Month(fechaPago)
    Else
        'No se utilizara como fecha de pago
        If anioPeriodo = 0 Then anioPeriodo = empresa.ao
        If mesPeriodo < 1 Or mesPeriodo > 12 Then mesPeriodo = 1
        fechaPago = DateSerial(anioPeriodo, mesPeriodo, 1)
    End If
    If accion = "CFDI" Then
        If EsNombreNominaNormal(mRutaNominaVista) Then
            If quincenaPeriodo = 1 Then
                VisorFechaInicial = DateSerial(anioPeriodo, mesPeriodo, 1)
                VisorFechaFinal = DateSerial(anioPeriodo, mesPeriodo, 15)
            Else
                VisorFechaInicial = DateSerial(anioPeriodo, mesPeriodo, 16)
                VisorFechaFinal = DateSerial(anioPeriodo, mesPeriodo + 1, 0)
            End If
        Else
            fechaTexto = InputBox("Fecha inicial del periodo (dd/mm/aaaa).", "Periodo CFDI")
            If Not FechaSalidaValida(fechaTexto, VisorFechaInicial) Then Exit Function
            fechaTexto = InputBox("Fecha final del periodo (dd/mm/aaaa).", "Periodo CFDI")
            If Not FechaSalidaValida(fechaTexto, VisorFechaFinal) Then Exit Function
        End If
        If VisorFechaFinal < VisorFechaInicial Then
            MsgBox "El periodo de pago no es valido.", vbExclamation
            Exit Function
        End If
    End If
    PrepararPeriodoSalida = True
End Function

Private Sub EjecutarSalida(ByVal accion As String, Optional ByVal claveObra As Long = 0)

    Dim fechaPago As Date
    Dim mesPeriodo As Integer
    Dim quincenaPeriodo As Integer
    Dim anioPeriodo As Integer
    Dim tituloNomina As String

    Dim anioAnterior As Integer
    Dim tipoAnterior As Integer
    Dim quinAnterior As Integer
    Dim fechaAnterior As Variant

    Dim archAnteriorSalida As String
    Dim cmpAnteriorSalida As String
    Dim finalAnterior As Long

    Dim ventana As Form
    Dim descripcionError As String

    If Not CargaCorrecta Then Exit Sub
    If limite = 0 Then Exit Sub
    If mProcesandoSalida Then Exit Sub

    'No reutilizar una captura que pudiera estar abierta
    For Each ventana In Forms
        Select Case ventana.name
            Case "Form8", "Poliza", "NOMCF2", "TREXC", "AJTECH"
                MsgBox "Cierre los formularios de captura o salida.", vbInformation, "Visor de nomina"
                Exit Sub
        End Select
    Next ventana

    If Not PrepararPeriodoSalida(accion, fechaPago, mesPeriodo, quincenaPeriodo, anioPeriodo, tituloNomina) Then
        Exit Sub
    End If

    anioAnterior = empresa.ao
    tipoAnterior = Module3.N_ormal
    quinAnterior = QUIN
    fechaAnterior = MiFecha
    archAnteriorSalida = Module4.Arch
    cmpAnteriorSalida = Module4.Arch1
    finalAnterior = final

    On Error GoTo ErrorSalida

    mProcesandoSalida = True
    SalidaDesdeVisor = True
    Load Form8

    Form8.EjecutarSalidaVisor ConNom1, limite, mRutaNominaVista, accion, claveObra, fechaPago, mesPeriodo, quincenaPeriodo, anioPeriodo, tituloNomina
    GoTo Salida

ErrorSalida:
    descripcionError = Err.Description
Salida:
    On Error Resume Next

    Unload Form8

    empresa.ao = anioAnterior
    Module3.N_ormal = tipoAnterior
    QUIN = quinAnterior
    MiFecha = fechaAnterior

    Module4.Arch = archAnteriorSalida
    Module4.Arch1 = cmpAnteriorSalida
    final = finalAnterior

    VisorTieneCMP = False
    SalidaDesdeVisor = False
    mProcesandoSalida = False

    On Error GoTo 0

    If descripcionError <> "" Then
        MsgBox descripcionError, vbExclamation, "Visor de nomina"
    End If

End Sub

Private Sub mnuBanamexVisor_Click()
    EjecutarSalida "BANAMEX"
End Sub

Private Sub mnuDistribucionVisor_Click()
    EjecutarSalida "DISTRIBUCION"
End Sub

Private Sub mnuCFDIVisor_Click()
    EjecutarSalida "CFDI"
End Sub

Private Sub mnuNominaTotalVisor_Click()
    EjecutarSalida "NOMINA", 10001
End Sub

Private Sub mnuTodasObrasVisor_Click()
    EjecutarSalida "NOMINA", 10002
End Sub

Private Sub mnuOficinaVisor_Click()
    EjecutarSalida "NOMINA", 9000
End Sub

Private Sub mnuObraVisor_Click(Index As Integer)
    EjecutarSalida "NOMINA", Val(mnuObraVisor(Index).Caption)
End Sub

Private Sub mnuRecibosTodosVisor_Click()
    EjecutarSalida "RECIBOS"
End Sub

Private Sub mnuRecibosIndVisor_Click()
    EjecutarSalida "RECIBOS_IND"
End Sub

Private Sub mnuChequesTodosVisor_Click()
    EjecutarSalida "CHEQUES"
End Sub

Private Sub mnuChequesIndVisor_Click()
    EjecutarSalida "CHEQUES_IND"
End Sub

Private Sub mnuAjustarChequeVisor_Click()
    EjecutarSalida "AJUSTAR_CHEQUES"
End Sub

Private Sub mnuDirectorioObraVisor_Click()
    EjecutarSalida "DIRECTORIO_OBRA"
    CargarMenuObrasVisor
End Sub

Private Sub mnuDetalleVisor_Click()
    EjecutarSalida "DETALLE"
End Sub

Private Sub CargarMenuObrasVisor()

    Dim canal As Integer
    Dim r As Long
    Dim id As Long
    Dim i As Integer
    Dim indice As Integer
    Dim totalMaestro As Long

    Dim datosObra As ob
    Dim obrasEncontradas As Object
    Dim Clave As String

    On Error GoTo Salida

    For i = mnuObraVisor.UBound To 1 Step -1
        Unload mnuObraVisor(i)
    Next i

    Set obrasEncontradas = CreateObject("Scripting.Dictionary")
    canal = AbrirLecturaLocal("maestro.dno", Len(datosObra))
    If canal = 0 Then Exit Sub

    totalMaestro = LOF(canal) \ Len(datosObra)

    For r = 1 To limite
        If IdRegistroValido(ConNom1.TextMatrix(r, 0), id) Then
            If id <= totalMaestro Then
                Get #canal, id, datosObra
                If datosObra.O_1 > 0 And _
                   datosObra.O_1 < 9000 And _
                   datosObra.O_2 = 0 And _
                   datosObra.por_1 = 100 Then
                    Clave = CStr(datosObra.O_1)

                    If Not obrasEncontradas.Exists(Clave) Then
                        obrasEncontradas.Add Clave, True
                        indice = indice + 1

                        Load mnuObraVisor(indice)

                        mnuObraVisor(indice).Caption = Clave
                        mnuObraVisor(indice).Visible = True
                    End If
                End If
            End If
        End If
    Next r

Salida:
    On Error Resume Next
    If canal > 0 Then Close #canal

End Sub


