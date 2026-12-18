VERSION 5.00
Begin VB.Form Form2 
   ClientHeight    =   7995
   ClientLeft      =   7560
   ClientTop       =   3570
   ClientWidth     =   10770
   ClipControls    =   0   'False
   FillColor       =   &H00C0C0C0&
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   12
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Form2.frx":0000
   LinkTopic       =   "Form2"
   ScaleHeight     =   7995
   ScaleWidth      =   10770
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3 
      Caption         =   "Actualizar"
      Height          =   495
      Left            =   8640
      TabIndex        =   39
      Top             =   7320
      Width           =   1935
   End
   Begin VB.TextBox Text16 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      BorderStyle     =   0  'None
      Height          =   390
      Left            =   1560
      TabIndex        =   38
      Top             =   240
      Width           =   4695
   End
   Begin VB.CommandButton Command2 
      Height          =   390
      Left            =   10080
      Picture         =   "Form2.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   120
      Width           =   495
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Archivar"
      Height          =   510
      Left            =   6480
      TabIndex        =   32
      Top             =   7320
      Width           =   1935
   End
   Begin VB.Frame Frame4 
      Height          =   1215
      Left            =   6480
      TabIndex        =   23
      Top             =   5880
      Width           =   4095
      Begin VB.TextBox Text14 
         Height          =   390
         Left            =   2160
         TabIndex        =   31
         Top             =   600
         Width           =   1695
      End
      Begin VB.TextBox Text13 
         Height          =   390
         Left            =   120
         TabIndex        =   30
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label Label14 
         Caption         =   "Porcentaje %:"
         Height          =   255
         Left            =   2160
         TabIndex        =   29
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "Num Obra:"
         Height          =   255
         Left            =   120
         TabIndex        =   28
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos generales"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5535
      Left            =   120
      TabIndex        =   3
      Top             =   2280
      Width           =   6135
      Begin VB.TextBox Text8 
         Height          =   390
         Left            =   120
         TabIndex        =   18
         Top             =   4920
         Width           =   5775
      End
      Begin VB.TextBox Text7 
         Height          =   390
         Left            =   120
         TabIndex        =   17
         Top             =   4080
         Width           =   5775
      End
      Begin VB.TextBox Text6 
         Height          =   390
         Left            =   120
         TabIndex        =   16
         Top             =   3240
         Width           =   5775
      End
      Begin VB.TextBox Text5 
         Height          =   390
         Left            =   120
         TabIndex        =   15
         Top             =   2400
         Width           =   5775
      End
      Begin VB.TextBox Text4 
         Height          =   390
         Left            =   120
         TabIndex        =   14
         Top             =   1560
         Width           =   5775
      End
      Begin VB.TextBox Text3 
         Height          =   390
         Left            =   120
         TabIndex        =   13
         Top             =   720
         Width           =   5775
      End
      Begin VB.Label Label8 
         Caption         =   "Numero de seguridad social:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   4560
         Width           =   5655
      End
      Begin VB.Label Label3 
         Caption         =   "RFC:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "CURP:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label Label5 
         Caption         =   "Nombre:"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   2040
         Width           =   975
      End
      Begin VB.Label Label6 
         Caption         =   "Apellido peterno:"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   2880
         Width           =   1815
      End
      Begin VB.Label Label7 
         Caption         =   "Apellido materno:"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   3720
         Width           =   2775
      End
   End
   Begin VB.Frame Frame3 
      Height          =   1215
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   6135
      Begin VB.TextBox Text2 
         Height          =   405
         Left            =   3240
         TabIndex        =   11
         Top             =   600
         Width           =   2655
      End
      Begin VB.TextBox Text1 
         Height          =   390
         Left            =   120
         TabIndex        =   10
         Top             =   600
         Width           =   3015
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha baja:"
         Height          =   375
         Left            =   3240
         TabIndex        =   9
         Top             =   240
         Width           =   2655
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha ingreso:"
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   3135
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Ingresos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4815
      Left            =   6480
      TabIndex        =   0
      Top             =   840
      Width           =   4095
      Begin VB.TextBox Text15 
         Alignment       =   1  'Right Justify
         Height          =   390
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   37
         Top             =   4080
         Width           =   3735
      End
      Begin VB.TextBox Text12 
         Alignment       =   1  'Right Justify
         Height          =   390
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   27
         Top             =   3240
         Width           =   3735
      End
      Begin VB.TextBox Text11 
         Alignment       =   1  'Right Justify
         Height          =   390
         Left            =   120
         TabIndex        =   26
         Text            =   "0"
         Top             =   2400
         Width           =   3735
      End
      Begin VB.TextBox Text10 
         Alignment       =   1  'Right Justify
         Height          =   390
         Left            =   120
         TabIndex        =   25
         Text            =   "0"
         Top             =   1560
         Width           =   3735
      End
      Begin VB.TextBox Text9 
         Alignment       =   1  'Right Justify
         Height          =   405
         Left            =   120
         TabIndex        =   24
         Top             =   720
         Width           =   3735
      End
      Begin VB.Label Label15 
         Caption         =   "Impuesto mensual ( ISR ):"
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   3720
         Width           =   3615
      End
      Begin VB.Label Label12 
         Caption         =   "Salario diario integrado:"
         Height          =   375
         Left            =   120
         TabIndex        =   22
         Top             =   2880
         Width           =   2775
      End
      Begin VB.Label Label11 
         Caption         =   "Otros diarios fijos:"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   2040
         Width           =   2775
      End
      Begin VB.Label Label10 
         Caption         =   "Viaticos diarios:"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   1200
         Width           =   2295
      End
      Begin VB.Label Label9 
         Caption         =   "Ingreso diario normal:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   19
         Top             =   360
         Width           =   2535
      End
   End
   Begin VB.Label LabelId 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      Caption         =   "ID actual:"
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   240
      TabIndex        =   35
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label LabelAnterior 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   6480
      TabIndex        =   34
      Top             =   240
      Width           =   3495
   End
   Begin VB.Menu cedulaFiscal 
      Caption         =   "Cedula fiscal"
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim largoPersonal As Long
Dim largoOtros As Long
Dim largoMaestro As Long

Private mRegistroPersonal As Long
Private mAltaPersonal As Boolean
Private mCargandoFicha As Boolean
Private mRutaPersonal As String
Private mValoresOriginales(1 To 16) As String
Private mFichaLista As Boolean

Dim camposValidosGlobal As Boolean
Dim empleadoDuplicado As Boolean
Dim algunCampoVacioGlobal As Boolean

Public Sub Form_Load()

    mRutaPersonal = CurDir$

    'Ocultar boton Archivar
    Command1.Visible = False
    Command1.Enabled = False

    'Evitar eliminacion fisica de registros
    Command2.Visible = False
    Command2.Enabled = False

    'Campos calculados
    Text12.Locked = True
    Text15.Locked = True

    cedulaFiscal.Visible = True
    cedulaFiscal.Enabled = False
    
    Text1.MaxLength = 10
    Text2.MaxLength = 10

    Text3.MaxLength = 13
    Text4.MaxLength = 18

    Text5.MaxLength = 20
    Text6.MaxLength = 20
    Text7.MaxLength = 20

    Text8.MaxLength = 11

    Text12.Locked = True
    Text15.Locked = True
    
    limpiarCampos

End Sub

Private Sub Form_Activate()
    Static hVentanaConfigurada As Long
    ConfigurarVentanaTareas Me.hWnd, hVentanaConfigurada
End Sub

Private Sub Text1_Change()
    If mCargandoFicha Then Exit Sub

    calcularSalarioDiario
    calcularImpuestoMensual
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text3.SetFocus
    End If
    FiltrarTeclaFicha Text1, KeyAscii, 1
End Sub

Private Sub Text16_KeyPress(KeyAscii As Integer)
    Dim id As Long

    If KeyAscii <> 13 Then Exit Sub

    KeyAscii = 0

    If Not IdRegistroValido(Text16.Text, id) Then
        Text16.Text = CStr(mRegistroPersonal)
        Exit Sub
    End If

    If id = CantidadRegistrosLocal("personal.dno", Len(personal)) + 1 Then

        limpiarCampos
    Else
        Call cargarEmpleado(id)
    End If
    FiltrarTeclaFicha Text16, KeyAscii, 16
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        Text3.SetFocus
    End If
    FiltrarTeclaFicha Text2, KeyAscii, 2
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text3, KeyAscii, 3
End Sub

Private Sub Text3_Change()
    'RFC y CURP son campos independientes
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text4, KeyAscii, 4
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text5, KeyAscii, 5
End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text6, KeyAscii, 6
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text7, KeyAscii, 7
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text8, KeyAscii, 8
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text9, KeyAscii, 9
End Sub

Private Sub Text9_Change()
    If mCargandoFicha Then Exit Sub
        calcularSalarioDiario
        calcularImpuestoMensual
End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text10, KeyAscii, 10
End Sub

Private Sub Text10_Change()
    If mCargandoFicha Then Exit Sub
        calcularSalarioDiario
        calcularImpuestoMensual
End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text11, KeyAscii, 11
End Sub

Private Sub Text11_Change()
    If mCargandoFicha Then Exit Sub
        calcularSalarioDiario
        calcularImpuestoMensual
End Sub

Private Sub Text13_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text13, KeyAscii, 13
End Sub

Private Sub Text14_KeyPress(KeyAscii As Integer)
    FiltrarTeclaFicha Text14, KeyAscii, 14
End Sub

Sub calcularSalarioDiario()

    Dim sueldo As Currency
    Dim ofDiarios As Currency
    Dim otrosDiarios As Currency
    Dim integrado As Currency

    On Error GoTo Salida

    sueldo = NumeroFicha(Text9.Text, 9)
    ofDiarios = NumeroFicha(Text10.Text, 10)
    otrosDiarios = NumeroFicha(Text11.Text, 11)

    integrado = CalcularSDIPersonal(Text1.Text, sueldo, ofDiarios, otrosDiarios)
    Text12.Text = Format$(integrado, "0.0000")
    
    Exit Sub

Salida:
    'Evitar mostrar un SDI anterior mientras se esta capturando un importe incompleto.
    Text12.Text = ""

End Sub

Private Sub cedulaFiscal_Click()

    If mAltaPersonal Then Exit Sub
    If Not mFichaLista Then Exit Sub
    If mRegistroPersonal < 1 Then Exit Sub

    If Text16.Text <> CStr(mRegistroPersonal) Then Exit Sub

    If StrComp(CurDir$, mRutaPersonal, vbTextCompare) <> 0 Then
        MsgBox "El directorio de empresa ha cambiado.", vbExclamation
        Exit Sub
    End If

    FormCedulaFiscal.Show vbModal
End Sub

Private Sub Command2_Click()
    Exit Sub
End Sub

Private Sub eliminarRegistro()
    Dim respuesta As VbMsgBoxResult
    Dim registro As Integer
    Dim i As Integer
    Dim personalList() As per
    Dim otrosList() As OtrasCh
    Dim maestroList() As ob
    Dim countPersonal As Integer
    Dim countOtros As Integer
    Dim countMaestro As Integer
    
    ' Pregunta al usuario si desea eliminar el registro
    respuesta = MsgBox("?Desea eliminar el registro?", vbYesNo + vbQuestion, "Confirmar eliminaci?n")

    If respuesta = vbNo Then
        MsgBox "Operaci?n cancelada.", vbInformation
        Exit Sub
    End If

    registro = Val(Text16.Text)
    
    countPersonal = LOF(2) / Len(personal)
    countOtros = LOF(3) / Len(Otros_Rgtros)
    countMaestro = LOF(8) / Len(maestro)
    
    ReDim personalList(1 To countPersonal)
    ReDim otrosList(1 To countOtros)
    ReDim maestroList(1 To countMaestro)
    
    For i = 1 To countPersonal
        Get 2, i, personalList(i)
    Next i
    For i = 1 To countOtros
        Get 3, i, otrosList(i)
    Next i
    For i = 1 To countMaestro
        Get 8, i, maestroList(i)
    Next i
    
    ' Cerrar archivos
    Close 2
    Close 3
    Close 8
    
    ' Eliminar el registro de las listas
    If registro > 0 And registro <= countPersonal Then
        For i = registro To countPersonal - 1
            personalList(i) = personalList(i + 1)
        Next i
        ReDim Preserve personalList(1 To countPersonal - 1)
    End If
    
    If registro > 0 And registro <= countOtros Then
        For i = registro To countOtros - 1
            otrosList(i) = otrosList(i + 1)
        Next i
        ReDim Preserve otrosList(1 To countOtros - 1)
    End If
    
    If registro > 0 And registro <= countMaestro Then
        For i = registro To countMaestro - 1
            maestroList(i) = maestroList(i + 1)
        Next i
        ReDim Preserve maestroList(1 To countMaestro - 1)
    End If
    
    ' Reescribir los registros en los archivos
    Open "personal.dno" For Output As #2
    Open "PerOtre.dno" For Output As #3
    Open "maestro.dno" For Output As #8
    
    Close #2
    Close #3
    Close #8
    
    Open "personal.dno" For Random As 2 Len = Len(personal)
    Open "PerOtre.dno" For Random As 3 Len = Len(Otros_Rgtros)
    Open "maestro.dno" For Random As 8 Len = Len(maestro)
    
    For i = 1 To UBound(personalList)
        Put 2, i, personalList(i)
    Next i
    For i = 1 To UBound(otrosList)
        Put 3, i, otrosList(i)
    Next i
    For i = 1 To UBound(maestroList)
        Put 8, i, maestroList(i)
    Next i
    
    ' Cerrar archivos
    Close 2
    Close 3
    Close 8
    
    MsgBox "Registro eliminado con ?xito.", vbInformation
    limpiarCampos
End Sub

Private Sub limpiarCampos()
    Dim i As Integer

    On Error GoTo ErrorCampos

    mCargandoFicha = True

    largoPersonal = CantidadRegistrosLocal("personal.dno", Len(personal))
    largoOtros = CantidadRegistrosLocal("PerOtre.dno", Len(Otros_Rgtros))
    largoMaestro = CantidadRegistrosLocal("maestro.dno", Len(maestro))
    
    mAltaPersonal = True
    mFichaLista = False
    mRegistroPersonal = largoPersonal + 1

    For i = 1 To 15
        Me.Controls("Text" & CStr(i)).Text = ""
    Next i

    Text10.Text = "0"
    Text11.Text = "0"
    Text16.Text = CStr(mRegistroPersonal)

    LabelAnterior.Caption = "ID anterior: " & largoPersonal

    Command3.Caption = "Guardar"
    Command3.Enabled = True

    Me.Caption = "Alta de personal"
    cedulaFiscal.Enabled = False
    mCargandoFicha = False

    Exit Sub

ErrorCampos:
    mCargandoFicha = False
    mRegistroPersonal = 0
    Command3.Enabled = False

    MsgBox "No fue posible preparar el alta." & vbCrLf & Err.Description, vbExclamation, "Personal"
    
End Sub

Private Sub calcularImpuestoMensual()
Dim ingresoTotal As Currency
Dim largoArticulo As Double

On Error GoTo Error:

    Dim salarioDiario As Currency: salarioDiario = 0
    Dim viaticosDiarios As Currency: viaticosDiarios = 0
    Dim otrosDiarios As Currency: otrosDiarios = 0
    
    If IsNumeric(Text9.Text) Then salarioDiario = CCur(Text9.Text)
    If IsNumeric(Text10.Text) Then viaticosDiarios = CCur(Text10.Text)
    If IsNumeric(Text11.Text) Then otrosDiarios = CCur(Text11.Text)

    ingresoTotal = salarioDiario + viaticosDiarios + otrosDiarios
    ingresoTotal = ingresoTotal * 30

    Close 99: Open (Trim(Dir_imptos) + "Tab08Mes.ISR") For Random As 99 Len = Len(articulo): largoArticulo = LOF(99) / Len(articulo)
    
    Dim i As Integer
    
    For i = 1 To largoArticulo
        Get 99, i, articulo
        Dim impuesto As Currency
            
            impuesto = ingresoTotal
        If ingresoTotal >= articulo.liminf And ingresoTotal <= articulo.limsup Then
                
            impuesto = (((impuesto - articulo.liminf) * articulo.porcsl / 100) + articulo.cuotaf)
            Text15.Text = Format(impuesto, z1$)
            
        End If
    Next i
Error:

End Sub

Public Function cargarEmpleado(ByVal id As Long) As Boolean

    Dim fp As Integer
    Dim fo As Integer
    Dim fm As Integer

    Dim p As per
    Dim o As OtrasCh
    Dim m As ob

    Dim descripcionError As String

    On Error GoTo ErrorEmpleado
    mFichaLista = False
    Command3.Enabled = False

    cargarEmpleado = False

    If id < 1 Then Exit Function

    If StrComp(CurDir$, mRutaPersonal, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 803, , "El directorio de empresa ha cambiado."
    End If

    fp = AbrirLecturaLocal("personal.dno", Len(p))

    If fp = 0 Then
        Err.Raise vbObjectError + 804, , "No existe el archivo de personal."
    End If

    largoPersonal = LOF(fp) \ Len(p)

    If id > largoPersonal Then
        Err.Raise vbObjectError + 805, , "El registro solicitado no existe."
    End If

    Get #fp, id, p

    fo = AbrirLecturaLocal("PerOtre.dno", Len(o))
    fm = AbrirLecturaLocal("maestro.dno", Len(m))

    If fo > 0 Then
        If id <= LOF(fo) \ Len(o) Then
            Get #fo, id, o
        End If
    End If

    If fm > 0 Then
        If id <= LOF(fm) \ Len(m) Then
            Get #fm, id, m
        End If
    End If

    mCargandoFicha = True

    Text16.Text = CStr(id)

    Text1.Text = TextoFicha(p.fal)
    Text2.Text = TextoFicha(p.fab)
    
    Text3.Text = TextoFicha(p.RFC)
    Text4.Text = TextoFicha(o.curp)
    
    Text5.Text = TextoFicha(p.nom)
    Text6.Text = TextoFicha(p.ape1)
    Text7.Text = TextoFicha(p.ape2)
    
    Text8.Text = Replace(TextoFicha(p.imss), "-", "")

    Text9.Text = CStr(p.ingr)
    Text10.Text = CStr(p.viat)
    Text11.Text = CStr(p.otras)
    Text12.Text = CStr(p.integrado)

    Text13.Text = CStr(m.O_1)
    Text14.Text = CStr(m.por_1)

    Text15.Text = ""

    mRegistroPersonal = id
    mAltaPersonal = False

    Command3.Caption = "Actualizar"
    Command3.Enabled = True

    Me.Caption = "Edicion de personal"
    cedulaFiscal.Enabled = True
    mCargandoFicha = False
    
    calcularImpuestoMensual
    ConservarValoresOriginales
    Command3.Enabled = True
    cargarEmpleado = True
    GoTo Salida

ErrorEmpleado:
    descripcionError = Err.Description

Salida:

    On Error Resume Next

    If fp > 0 Then Close #fp
    If fo > 0 Then Close #fo
    If fm > 0 Then Close #fm

    mCargandoFicha = False

    If Not cargarEmpleado Then
        Text16.Text = CStr(mRegistroPersonal)
    End If

    On Error GoTo 0

    If descripcionError <> "" Then
        MsgBox "No fue posible recuperar el empleado." & vbCrLf & descripcionError, vbExclamation, "Personal"
    End If
End Function

Private Sub Command1_Click()
    Exit Sub
End Sub

Private Sub verificarCamposVacios()
    Dim i As Integer
    Dim txt As TextBox
    Dim lbl As Label
    Dim algunCampoVacio As Boolean
    
    algunCampoVacio = False
    
    For i = 1 To 14
        If i = 2 Then
            GoTo SiguienteIteracion
        End If
        
        On Error Resume Next
        Set txt = Me.Controls("Text" & i)
        Set lbl = Me.Controls("Label" & i)
        On Error GoTo 0
        
        If Not txt Is Nothing And Not lbl Is Nothing Then
            If txt.Text = "" Then
                lbl.ForeColor = vbRed
                algunCampoVacio = True
            Else
                lbl.ForeColor = vbBlack
            End If
        Else
            MsgBox "Control " & "Text" & i & " o " & "Label" & i & " no existe."
        End If
        
        Set txt = Nothing
        Set lbl = Nothing
    
SiguienteIteracion:
    Next i
    
    ' Asignar valor a la variable global
    algunCampoVacioGlobal = algunCampoVacio
End Sub

Private Sub ValidarCampos()
    Dim fechaValida As Boolean
    Dim fechaOpcionalValida As Boolean
    Dim rfcValido As Boolean
    Dim curpValido As Boolean
    
    fechaValida = IsValidDate(Text1.Text)
    
    If Trim(Text2.Text) = "" Then
        fechaOpcionalValida = True
    Else
        fechaOpcionalValida = IsValidDate(Text2.Text)
    End If
    
    rfcValido = (Len(Text3.Text) = 13)
    curpValido = IsValidCURP(Text4.Text)
    
    ' Asignar valor a la variable global
    camposValidosGlobal = fechaValida And fechaOpcionalValida And rfcValido And curpValido
End Sub

Private Sub verificarEmpleadoDuplicado()
    Dim i As Integer
    Dim empleadoExistente As Boolean
    
    empleadoExistente = False
    
    For i = 1 To largoPersonal
        Get 2, i, personal
        If Text3.Text = Trim(personal.RFC) Then
            empleadoExistente = True
            MsgBox "Este empleado ya existe."
            Exit For
        End If
    Next i
    
    ' Asignar valor a la variable global
    empleadoDuplicado = empleadoExistente
End Sub


Private Sub Command3_Click()
    actualizarRegistro
End Sub

Private Sub actualizarRegistro()
    Dim respuesta As VbMsgBoxResult
    
    If mRegistroPersonal <= 0 Then Exit Sub
    If Not mAltaPersonal Then
        respuesta = MsgBox("Desea actualizar los registros?", vbYesNo + vbQuestion, "Confirmar actualizacion")
        If respuesta <> vbYes Then Exit Sub
    End If
    guardarRegistro
End Sub

Private Function ImportePersonal(ByVal valor As String, ByVal campo As String) As Currency

    ImportePersonal = 0

    If Trim$(valor) = "" Then Exit Function
    If Not IsNumeric(valor) Then
        Err.Raise vbObjectError + 806, , "El campo " & campo & " debe ser numerico."
    End If
    ImportePersonal = CCur(valor)
End Function

Private Function PosicionAuxiliarVaciaAlta(ByVal Archivo As String, ByVal ancho As Long, ByVal id As Long) As Boolean

    Dim canal As Integer
    Dim Datos() As Byte
    Dim i As Long

    On Error GoTo Salida

    PosicionAuxiliarVaciaAlta = False

    If id < 1 Or ancho <= 0 Then Exit Function

    canal = FreeFile

    Open Archivo For Binary Access Read Shared As #canal

    If LOF(canal) Mod ancho <> 0 Then GoTo Salida

    If id > LOF(canal) \ ancho Then
        PosicionAuxiliarVaciaAlta = True
        GoTo Salida
    End If

    ReDim Datos(0 To ancho - 1)

    Get #canal, CLng(id - 1) * ancho + 1, Datos

    'Aceptar solamente posiciones completamente vacias
    For i = LBound(Datos) To UBound(Datos)
        If Datos(i) <> 0 Then GoTo Salida
    Next i
    PosicionAuxiliarVaciaAlta = True

Salida:
    On Error Resume Next
    If canal > 0 Then Close #canal
End Function

Private Sub guardarRegistro()

    Dim fp As Integer
    Dim fo As Integer
    Dim fm As Integer

    Dim id As Long
    Dim registro As Long

    Dim totalPersonal As Long
    Dim totalOtros As Long
    Dim totalMaestro As Long

    Dim p As per
    Dim o As OtrasCh
    Dim m As ob

    Dim pRevision As per
    Dim oRevision As OtrasCh
    Dim otrosVacios As OtrasCh

    Dim nuevoRFC As String
    Dim nuevoCURP As String

    Dim validarRFC As Boolean
    Dim validarCURP As Boolean

    Dim sueldo As Currency
    Dim ofDiarios As Currency
    Dim otrosDiarios As Currency
    Dim integrado As Currency
    Dim obraNueva As Currency
    Dim porcentajeNuevo As Currency

    Dim guardado As Boolean
    Dim descripcionError As String

    On Error GoTo ErrorGuardar
    
    If Not mAltaPersonal Then
        GuardarCambiosFicha
        Exit Sub
    End If
    
    If StrComp(CurDir$, mRutaPersonal, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 807, , "El directorio de empresa ha cambiado."
    End If

    If Not IdRegistroValido(Text16.Text, id) Then
        Err.Raise vbObjectError + 808, , "El ID del empleado no es valido."
    End If

    If id <> mRegistroPersonal Then
        Err.Raise vbObjectError + 809, , "Presione Enter sobre el ID para recuperar al empleado."
    End If

    If Trim$(Text5.Text) = "" And Trim$(Text6.Text) = "" And Trim$(Text7.Text) = "" Then
        Err.Raise vbObjectError + 810, , "Capture el nombre del empleado."
    End If

    If Trim$(Text1.Text) <> "" Then
        If Not FechaPersonalCorrecta(Text1.Text) Then
            Err.Raise vbObjectError + 811, , "La fecha de alta no es valida."
        End If
    End If

    If Trim$(Text2.Text) <> "" Then
        If Not FechaPersonalCorrecta(Text2.Text) Then
            Err.Raise vbObjectError + 812, , "La fecha de baja no es valida."
        End If
    End If
    
    Dim campoAlta As Integer
    Dim valorAlta As String
    For campoAlta = 1 To 14
        If campoAlta <> 12 Then
            valorAlta = TextoFicha(Me.Controls("Text" & CStr(campoAlta)).Text)
            If Not EntradaFichaValida(valorAlta, campoAlta) Then
                Err.Raise vbObjectError + 983, , "Caracteres invalidos en el campo " & campoAlta
            End If
            If CampoNumericoFicha(campoAlta) Then
                If valorAlta <> "" Then
                    Call NumeroFicha(valorAlta, campoAlta)
                End If
            End If
        End If
    Next campoAlta

    sueldo = NumeroFicha(Text9.Text, 9)
    ofDiarios = NumeroFicha(Text10.Text, 10)
    otrosDiarios = NumeroFicha(Text11.Text, 11)
    integrado = CalcularSDIPersonal(Text1.Text, sueldo, ofDiarios, otrosDiarios)
    
    obraNueva = NumeroFicha(Text13.Text, 13)
    porcentajeNuevo = NumeroFicha(Text14.Text, 14)

    If obraNueva < 0 Or obraNueva > 32767 Or obraNueva <> Fix(obraNueva) Then
        Err.Raise vbObjectError + 813, , "El numero de obra no es valido."
    End If

    If porcentajeNuevo < 0 Or porcentajeNuevo > 100 Or porcentajeNuevo <> Fix(porcentajeNuevo) Then
        Err.Raise vbObjectError + 814, , "El porcentaje no es valido."
    End If

    totalPersonal = CantidadRegistrosLocal("personal.dno", Len(p))
    totalOtros = CantidadRegistrosLocal("PerOtre.dno", Len(o))
    totalMaestro = CantidadRegistrosLocal("maestro.dno", Len(m))

    fp = FreeFile
    Open "personal.dno" For Random Access Read Write Lock Write As #fp Len = Len(p)

    fo = FreeFile
    Open "PerOtre.dno" For Random Access Read Write Lock Write As #fo Len = Len(o)

    fm = FreeFile
    Open "maestro.dno" For Random Access Read Write Lock Write As #fm Len = Len(m)

    totalPersonal = LOF(fp) \ Len(p)
    totalOtros = LOF(fo) \ Len(o)
    totalMaestro = LOF(fm) \ Len(m)

    If mAltaPersonal Then

        'El alta siempre utiliza el siguiente registro
        If id <> totalPersonal + 1 Then
            Err.Raise vbObjectError + 815, , "El siguiente ID disponible ha cambiado."
        End If

        'Verificar posiciones auxiliares preasignadas
        If id <= totalOtros Then
            If Not PosicionAuxiliarVaciaAlta("PerOtre.dno", Len(o), id) Then
                Err.Raise vbObjectError + 816, , "La posicion " & id & " de PerOtre.dno esta ocupada o no pudo verificarse."
            End If
        End If

        If id <= totalMaestro Then
            If Not PosicionAuxiliarVaciaAlta("maestro.dno", Len(m), id) Then
                Err.Raise vbObjectError + 816, , "La posicion " & id & " de maestro.dno esta ocupada o no pudo verificarse."
            End If
        End If
    Else
        If id > totalPersonal Then
            Err.Raise vbObjectError + 817, , "El empleado seleccionado ya no existe."
        End If

        'Recuperar el registro exacto antes de modificar
        Get #fp, id, p

        If id <= totalOtros Then
            Get #fo, id, o
        End If
        If id <= totalMaestro Then
            Get #fm, id, m
        End If
    End If

    nuevoRFC = UCase$(ValorSIA(Text3.Text))
    nuevoCURP = UCase$(ValorSIA(Text4.Text))
    validarRFC = (nuevoRFC <> "") And (mAltaPersonal Or nuevoRFC <> UCase$(Trim$(p.RFC)))
    validarCURP = (nuevoCURP <> "") And (mAltaPersonal Or nuevoCURP <> UCase$(Trim$(o.curp)))

    'Buscar duplicados sin incluir al empleado actual
    For registro = 1 To totalPersonal
        If registro <> id Then
            If validarRFC Then
                Get #fp, registro, pRevision
                If nuevoRFC = UCase$(Trim$(pRevision.RFC)) Then
                    Err.Raise vbObjectError + 818, , "El RFC pertenece a otro empleado."
                End If
            End If

            If validarCURP Then
                If registro <= totalOtros Then
                    LSet oRevision = otrosVacios
                    Get #fo, registro, oRevision
                    If nuevoCURP = UCase$(Trim$(oRevision.curp)) Then
                        Err.Raise vbObjectError + 819, , "La CURP pertenece a otro empleado."
                    End If
                End If
            End If
        End If
    Next registro

    'Actualizar solamente los campos del formulario
    p.fal = Trim$(Text1.Text)
    p.fab = Trim$(Text2.Text)

    p.RFC = nuevoRFC
    o.curp = nuevoCURP

    p.nom = UCase$(Trim$(Text5.Text))
    p.ape1 = UCase$(Trim$(Text6.Text))
    p.ape2 = UCase$(Trim$(Text7.Text))

    p.imss = Replace(Trim$(Text8.Text), "-", "")

    p.ingr = sueldo
    p.viat = ofDiarios
    p.otras = otrosDiarios
    p.integrado = integrado

    m.O_1 = CInt(obraNueva)
    m.por_1 = CInt(porcentajeNuevo)

    'Conservar la misma posicion en los tres archivos
    Put #fo, id, o
    Put #fm, id, m
    Put #fp, id, p

    guardado = True

    GoTo Salida

ErrorGuardar:
    descripcionError = Err.Description

Salida:
    On Error Resume Next

    If fp > 0 Then Close #fp
    If fo > 0 Then Close #fo
    If fm > 0 Then Close #fm

    On Error GoTo 0

    If guardado Then
        MsgBox "Se guardo con exito.", vbInformation, "Personal"
        limpiarCampos

    ElseIf descripcionError <> "" Then
        MsgBox "No fue posible guardar el empleado." & vbCrLf & descripcionError, vbExclamation, "Personal"
    End If
End Sub
Private Function IsValidDate(ByVal fecha As String) As Boolean
    Dim testDate As Date
    IsValidDate = False
    On Error Resume Next
    testDate = DateValue(fecha)
    On Error GoTo 0
    If Err.Number = 0 Then
        IsValidDate = True
    End If
End Function

Private Function IsValidCURP(ByVal curp As String) As Boolean
    Dim regex As Object
    Set regex = CreateObject("VBScript.RegExp")
    
    ' Patr?n de expresi?n regular para validar CURP
    regex.Pattern = "^[A-Z]{4}[0-9]{6}[HM][A-Z]{5}[0-9]{2}$"
    
    ' Aplicar la expresi?n regular a la cadena CURP
    IsValidCURP = regex.Test(curp)
End Function

Private Sub ConservarValoresOriginales()
    Dim i As Integer
    
    For i = 1 To 16
        mValoresOriginales(i) = Me.Controls("Text" & CStr(i)).Text
    Next i
    mFichaLista = True
End Sub

Private Sub GuardarCambiosFicha()

    Dim nuevos(1 To 16) As String
    Dim cambios(1 To 16) As Boolean

    Dim i As Integer
    Dim id As Long
    Dim cantidadCambios As Integer

    Dim nombreEsperado As String
    Dim descripcionError As String

    On Error GoTo ErrorGuardar

    If Not mFichaLista Then Exit Sub
    If mAltaPersonal Then Exit Sub
    
    If StrComp(CurDir$, mRutaPersonal, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 980, , "El directorio de empresa ha cambiado."
    End If
    If Not IdRegistroValido(Text16.Text, id) Then
        Err.Raise vbObjectError + 981, , "El identificador no es valido."
    End If

    If id <> mRegistroPersonal Then
        Err.Raise vbObjectError + 982, , "Presione Enter para recuperar el empleado indicado."
    End If

    'Comparar solo los campos editables
    For i = 1 To 14
        If i <> 12 Then
            nuevos(i) = Me.Controls("Text" & CStr(i)).Text
            cambios(i) = (nuevos(i) <> mValoresOriginales(i))
            If cambios(i) Then
                cantidadCambios = cantidadCambios + 1
            End If
        End If
    Next i

    If cantidadCambios = 0 Then
        MsgBox "No existen cambios para guardar.", vbInformation, "Personal"
        Exit Sub
    End If

    nombreEsperado = Trim$(TextoFicha(mValoresOriginales(6)) & " " & TextoFicha(mValoresOriginales(7)) & " " & TextoFicha(mValoresOriginales(5)))
    GuardarCamposPersonal id, mValoresOriginales, nuevos, cambios, nombreEsperado, True
    
    mCargandoFicha = True

    'Actualizar la referencia de los campos guardados
    For i = 1 To 14
        If cambios(i) Then
            Me.Controls("Text" & CStr(i)).Text = nuevos(i)
            mValoresOriginales(i) = nuevos(i)
        End If
    Next i

    If cambios(1) Or cambios(9) Or cambios(10) Or cambios(11) Then
        'Mostrar el SDI efectivamente guardado
        Text12.Text = nuevos(12)
        mValoresOriginales(12) = nuevos(12)
    Else
        'Conservar el SDI original
        Text12.Text = mValoresOriginales(12)
    End If
    
    mCargandoFicha = False
    MsgBox "Se actualizo correctamente el empleado " & id & ".", vbInformation, "Personal"
    Exit Sub

ErrorGuardar:
    descripcionError = Err.Description
    mCargandoFicha = False
    MsgBox "No fue posible guardar el empleado." & vbCrLf & descripcionError, vbExclamation, "Personal"

End Sub
