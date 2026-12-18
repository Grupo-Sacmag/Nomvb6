VERSION 5.00
Begin VB.Form FormCedulaFiscal 
   Appearance      =   0  'Flat
   Caption         =   "Captura de Cédula de Indentificación FIscal"
   ClientHeight    =   7710
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   16305
   ForeColor       =   &H80000017&
   LinkTopic       =   "Form10"
   ScaleHeight     =   7710
   ScaleWidth      =   16305
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command3 
      Caption         =   "Actualizar"
      Height          =   555
      Left            =   8520
      TabIndex        =   66
      Top             =   6960
      Width           =   2295
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Limpiar"
      Height          =   555
      Left            =   11160
      TabIndex        =   65
      Top             =   6960
      Width           =   2295
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Nuevo"
      Height          =   555
      Left            =   13800
      TabIndex        =   64
      Top             =   6960
      Width           =   2295
   End
   Begin VB.TextBox Text34 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1080
      TabIndex        =   62
      Top             =   6960
      Width           =   1815
   End
   Begin VB.Frame Frame4 
      Caption         =   "Fiscales"
      Height          =   2895
      Left            =   8640
      TabIndex        =   5
      Top             =   3840
      Width           =   7455
      Begin VB.TextBox Text29 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         TabIndex        =   33
         Top             =   2040
         Width           =   3735
      End
      Begin VB.TextBox Text28 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         TabIndex        =   32
         Top             =   1320
         Width           =   6855
      End
      Begin VB.TextBox Text27 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         TabIndex        =   31
         Top             =   600
         Width           =   6855
      End
      Begin VB.Label Label29 
         Caption         =   "Empresa"
         Height          =   255
         Left            =   120
         TabIndex        =   59
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label28 
         Caption         =   "Régimen"
         Height          =   255
         Left            =   120
         TabIndex        =   58
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label27 
         Caption         =   "Actividad Económica"
         Height          =   255
         Left            =   120
         TabIndex        =   57
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1680
      TabIndex        =   3
      Top             =   240
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      Caption         =   "Dirección"
      Height          =   2895
      Left            =   8640
      TabIndex        =   2
      Top             =   840
      Width           =   7455
      Begin VB.TextBox Text21 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   6120
         TabIndex        =   25
         Top             =   2280
         Width           =   1215
      End
      Begin VB.TextBox Text20 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4800
         TabIndex        =   24
         Top             =   2280
         Width           =   1215
      End
      Begin VB.TextBox Text19 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         TabIndex        =   23
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox Text18 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         TabIndex        =   22
         Top             =   2280
         Width           =   2295
      End
      Begin VB.TextBox Text17 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4560
         TabIndex        =   21
         Top             =   1440
         Width           =   2775
      End
      Begin VB.TextBox Text16 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1440
         TabIndex        =   20
         Top             =   1440
         Width           =   2895
      End
      Begin VB.TextBox Text15 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         TabIndex        =   19
         Top             =   1440
         Width           =   1095
      End
      Begin VB.TextBox Text14 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   6120
         TabIndex        =   18
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox Text13 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2880
         TabIndex        =   17
         Top             =   720
         Width           =   3135
      End
      Begin VB.TextBox Text12 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1200
         TabIndex        =   16
         Top             =   720
         Width           =   1575
      End
      Begin VB.TextBox Text11 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         TabIndex        =   15
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label21 
         Caption         =   "Y Calle"
         Height          =   375
         Left            =   6240
         TabIndex        =   51
         Top             =   2040
         Width           =   615
      End
      Begin VB.Label Label20 
         Caption         =   "Entre Calle"
         Height          =   255
         Left            =   4800
         TabIndex        =   50
         Top             =   2040
         Width           =   855
      End
      Begin VB.Label Label19 
         Caption         =   "Entidad Federativa"
         Height          =   255
         Left            =   2520
         TabIndex        =   49
         Top             =   2040
         Width           =   1335
      End
      Begin VB.Label Label18 
         Caption         =   "Municipio"
         Height          =   255
         Left            =   120
         TabIndex        =   48
         Top             =   2040
         Width           =   735
      End
      Begin VB.Label Label17 
         Caption         =   "Localidad"
         Height          =   255
         Left            =   4560
         TabIndex        =   47
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label Label16 
         Caption         =   "Colonia"
         Height          =   375
         Left            =   1440
         TabIndex        =   46
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label Label15 
         Caption         =   "Número Interior"
         Height          =   255
         Left            =   120
         TabIndex        =   45
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label14 
         Caption         =   "Número Exterior"
         Height          =   255
         Left            =   6120
         TabIndex        =   44
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label13 
         Caption         =   "Nombre de Vialidad"
         Height          =   255
         Left            =   2880
         TabIndex        =   43
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label12 
         Caption         =   "Tipo de Vialidad"
         Height          =   255
         Left            =   1200
         TabIndex        =   42
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label11 
         Caption         =   "CP"
         Height          =   255
         Left            =   120
         TabIndex        =   41
         Top             =   480
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Contacto"
      Height          =   2895
      Left            =   120
      TabIndex        =   1
      Top             =   3840
      Width           =   8415
      Begin VB.TextBox Text26 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4080
         TabIndex        =   30
         Top             =   1680
         Width           =   3255
      End
      Begin VB.TextBox Text25 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   240
         TabIndex        =   29
         Top             =   1680
         Width           =   3375
      End
      Begin VB.TextBox Text24 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5160
         TabIndex        =   28
         Top             =   720
         Width           =   2175
      End
      Begin VB.TextBox Text23 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4080
         TabIndex        =   27
         Top             =   720
         Width           =   975
      End
      Begin VB.TextBox Text22 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   240
         TabIndex        =   26
         Top             =   720
         Width           =   3375
      End
      Begin VB.Label Label26 
         Caption         =   "Estado Cont Domiciolio"
         Height          =   255
         Left            =   4080
         TabIndex        =   56
         Top             =   1440
         Width           =   1695
      End
      Begin VB.Label Label25 
         Caption         =   "Estado Domicilio"
         Height          =   375
         Left            =   240
         TabIndex        =   55
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label24 
         Caption         =   "Teléfono"
         Height          =   255
         Left            =   5160
         TabIndex        =   54
         Top             =   480
         Width           =   855
      End
      Begin VB.Label Label23 
         Caption         =   "LADA"
         Height          =   255
         Left            =   4080
         TabIndex        =   53
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label22 
         Caption         =   "Email"
         Height          =   255
         Left            =   240
         TabIndex        =   52
         Top             =   480
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos personales"
      Height          =   2895
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   8415
      Begin VB.TextBox Text10 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4680
         TabIndex        =   60
         Top             =   2400
         Width           =   3495
      End
      Begin VB.TextBox Text9 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         TabIndex        =   13
         Top             =   2400
         Width           =   2415
      End
      Begin VB.TextBox Text8 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   240
         TabIndex        =   12
         Top             =   2400
         Width           =   1815
      End
      Begin VB.TextBox Text7 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5760
         TabIndex        =   11
         Top             =   1560
         Width           =   2415
      End
      Begin VB.TextBox Text6 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3000
         TabIndex        =   10
         Top             =   1560
         Width           =   2535
      End
      Begin VB.TextBox Text5 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   240
         TabIndex        =   9
         Top             =   1560
         Width           =   2655
      End
      Begin VB.TextBox Text4 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4440
         TabIndex        =   8
         Top             =   720
         Width           =   3735
      End
      Begin VB.TextBox Text3 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         TabIndex        =   7
         Top             =   720
         Width           =   2415
      End
      Begin VB.TextBox Text2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   240
         TabIndex        =   6
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label10 
         Caption         =   "Nombre comercial"
         Height          =   255
         Left            =   4680
         TabIndex        =   61
         Top             =   2160
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Ultimo Cambio"
         Height          =   255
         Left            =   2160
         TabIndex        =   40
         Top             =   2160
         Width           =   1095
      End
      Begin VB.Label Label8 
         Caption         =   "Estatus"
         Height          =   255
         Left            =   240
         TabIndex        =   39
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label Label7 
         Caption         =   "Inicio Operaciones"
         Height          =   375
         Left            =   5760
         TabIndex        =   38
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label6 
         Caption         =   "A. Materno"
         Height          =   255
         Left            =   3120
         TabIndex        =   37
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label Label5 
         Caption         =   "A. Paterno"
         Height          =   255
         Left            =   240
         TabIndex        =   36
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "Nombre (s)"
         Height          =   255
         Left            =   4440
         TabIndex        =   35
         Top             =   480
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "CURP"
         Height          =   255
         Left            =   1800
         TabIndex        =   34
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "RFC"
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.Label Label32 
      Caption         =   "Registra"
      Height          =   375
      Left            =   240
      TabIndex        =   63
      Top             =   6960
      Width           =   2775
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "IDNomina:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "FormCedulaFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private mIdFicha As Long
Private mRutaFicha As String
Private mModoLocal As Boolean

Private mIdentidadFicha As String
Private mCFDIOriginal As EMP_1

Private Sub Command1_Click()
' Boton para guardar una CIF
insertarEmpleado
   ' MsgBox ("Lo siento aun no funciono :C")
End Sub
Private Sub reviarEmpleado()
    If Text1.Text = "" Or Text2.Text = "" Or Text3.Text = "" Or Text4.Text = "" Or Text5.Text = "" Or Text6.Text = "" Or Text7.Text = "" Or Text8.Text = "" Or Text9.Text = "" Or Text10.Text = "" Or Text11.Text = "" Or Text12.Text = "" Or Text13.Text = "" Or Text14.Text = "" Or Text15.Text = "" Or Text16.Text = "" Or Text17.Text = "" Or Text18.Text = "" Or Text19.Text = "" Or Text21.Text = "" Or Text22.Text = "" Or Text23.Text = "" Or Text24.Text = "" Or Text25.Text = "" Or Text26.Text = "" Or Text27.Text = "" Or Text28.Text = "" Or Text29.Text = "" Or Text34.Text = "" Then
        MsgBox ("Campos Obligatorios")
        colorearCamposVacios
    Else
    
        MsgBox "La cédula de indentificación fiscal para " & Text1.Text & " se guardo con éxito!"
    End If

End Sub

Private Sub colorearCamposVacios()
    Dim Control As Control

    For Each Control In Me.Controls
        If TypeOf Control Is TextBox Then
            If Control.Text = "" Then
                Control.BackColor = RGB(255, 0, 0) ' Rojo
            End If
        End If
    Next Control
End Sub

Private Sub Command2_Click()
    limpiarCampos
End Sub
Private Sub limpiarCampos()
' Limpia todos los campos
    Text2.Text = Empty
    Text3.Text = Empty
    Text4.Text = Empty
    Text5.Text = Empty
    Text6.Text = Empty
    Text7.Text = Empty
    Text8.Text = Empty
    Text9.Text = Empty
    Text10.Text = Empty
    Text11.Text = Empty
    Text12.Text = Empty
    Text13.Text = Empty
    Text14.Text = Empty
    Text15.Text = Empty
    Text16.Text = Empty
    Text17.Text = Empty
    Text18.Text = Empty
    Text19.Text = Empty
    Text20.Text = Empty
    Text21.Text = Empty
    Text22.Text = Empty
    Text23.Text = Empty
    Text24.Text = Empty
    Text25.Text = Empty
    Text26.Text = Empty
    Text27.Text = Empty
    Text28.Text = Empty
    Text29.Text = Empty
    Text34.Text = Empty
End Sub
Private Sub insertarEmpleado()
    'SIA solamente consulta
End Sub

Private Sub consultarCIF()

    Dim id As Long
    Dim nombreBD As String
    Dim sSQL As String

    Dim oRS As ADODB.Recordset

    Dim campos As Variant
    Dim i As Long

    Dim descripcionError As String

    On Error GoTo ErrorConsulta

    nombreBD = EmpresaSIA(emp)

    If nombreBD = "" Then Exit Sub
    If Not IdRegistroValido(Text1.Text, id) Then Exit Sub
    If Not Form1.ConectarBaseDatos() Then
        MsgBox "No fue posible conectar con SIA.", vbExclamation, "Cedula fiscal"
        Exit Sub
    End If
    sSQL = "SELECT * FROM datosSat " & "WHERE idNomina = " & CStr(id) & " AND empresa = '" & Replace(nombreBD, "'", "''") & "'"
    Set oRS = New ADODB.Recordset

    oRS.Open sSQL, con, adOpenStatic, adLockReadOnly

    If oRS.EOF Then
        MsgBox "No se encontraron registros con ese ID.", vbInformation
        GoTo Salida
    End If

    oRS.MoveNext

    If Not oRS.EOF Then
        MsgBox "Existe mas de un registro con ese ID.", vbExclamation
        GoTo Salida
    End If

    oRS.MoveFirst

    If Not RegistroCoincideSIA(id, ValorSIA(oRS.Fields("rfc").Value), ValorSIA(oRS.Fields("curp").Value)) Then
        MsgBox "El registro del SIA no coincide con el empleado local.", vbExclamation
        GoTo Salida
    End If

    campos = Split("rfc|curp|nombre|apellidoP|apellidoM|fInicioOper|estatusPadron|fechaUltCamEstado|nombreComercial|cp|tipoVialidad|nombreDeVialidad|numeroExterior|numeroInterior|nombreColonia|" & _
        "nombreLocalidad|nombreMunicipio|entidadFederativa|entreCalle|yCalle|correoElectronico|ladaTel|numeroTel|estadoDomicilio|estadoContDomicilio|actividadEconomica|regimen|empresa", "|")

    For i = LBound(campos) To UBound(campos)
        Me.Controls("Text" & CStr(i + 2)).Text = ValorSIA(oRS.Fields(campos(i)).Value)
    Next i

Salida:
    On Error Resume Next

    If Not oRS Is Nothing Then
        If oRS.State <> 0 Then oRS.Close
    End If

    Set oRS = Nothing

    On Error GoTo 0

    If descripcionError <> "" Then
        limpiarCampos
        MsgBox descripcionError, vbExclamation, "Cedula fiscal"
    End If
    Exit Sub

ErrorConsulta:
    descripcionError = Err.Description
    Resume Salida

End Sub

Private Sub Form_Load()

    Dim i As Long
    Dim ventana As Form

    mModoLocal = False
    mIdFicha = 0
    mRutaFicha = CurDir$

    Command1.Visible = False
    Command1.Enabled = False

    Command3.Visible = False
    Command3.Enabled = False

    For i = 2 To 29
        Me.Controls("Text" & CStr(i)).Locked = True
    Next i

    Text34.Locked = True

    'Recuperar el empleado seleccionado en Form2
    For Each ventana In Forms
        If ventana.name = "Form2" Then
            If IdRegistroValido(Form2.Text16.Text, mIdFicha) Then
                Text1.Text = CStr(mIdFicha)
                Text1.Locked = True
            End If
            Exit For
        End If
    Next ventana

    'Empresas sin conexion a SIA
    If EsEmpresaLocal(emp) Then
        Text1.Locked = True
        If mIdFicha > 0 Then
            CargarCedulaLocal
        End If
        Exit Sub
    End If

    'Empresas autorizadas: conservar consulta original
    If Text1.Text <> "" Then
        Text1_KeyPress 13
    End If

    'Permitir editar los datos locales, no los de SIA
    If mIdFicha > 0 Then
        Command3.Caption = "Editar datos locales"
        Command3.Visible = True
        Command3.Enabled = True
    End If
End Sub

Private Sub Form_Activate()
    Static hVentanaConfigurada As Long
    ConfigurarVentanaTareas Me.hWnd, hVentanaConfigurada
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If mModoLocal Then Exit Sub
    If KeyAscii = 13 Then
        ' Primero limpia los datos
        limpiarCampos
        ' Manda llamar la CIF del empleado
        consultarCIF
    End If
End Sub

Private Sub Command3_Click()

    If mIdFicha < 1 Then Exit Sub
    If mModoLocal Then
        GuardarCedulaLocal
    Else
        CargarCedulaLocal
    End If
End Sub

Private Sub actualizarEmpleado()
    'SIA solamente consulta
End Sub

Private Function IdentidadLocalCedula(ByRef p As per) As String
    IdentidadLocalCedula = TextoLocal(p.nom) & "|" & TextoLocal(p.ape1) & "|" & TextoLocal(p.ape2) & "|" & TextoLocal(p.RFC)
End Function

Private Sub MostrarComplementoLocal(ByRef c As EMP_1)

    Text11.Text = TextoLocal(c.Cpostal)
    Text13.Text = TextoLocal(c.Direccion)
    Text16.Text = TextoLocal(c.Colonia)
    Text17.Text = TextoLocal(c.Ciudad)
    Text18.Text = TextoLocal(c.Delegacion)
    Text19.Text = TextoLocal(c.Estado)
    Text22.Text = TextoLocal(c.correo)

End Sub

Private Sub CargarCedulaLocal()

    Dim fp As Integer
    Dim fo As Integer
    Dim fc As Integer

    Dim p As per
    Dim o As OtrasCh
    Dim c As EMP_1

    Dim descripcionError As String

    On Error GoTo ErrorCarga

    If mIdFicha < 1 Then Exit Sub
    If StrComp(CurDir$, mRutaFicha, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 1100, , "El directorio de empresa ha cambiado."
    End If

    fp = AbrirLecturaLocal("personal.dno", Len(p))
    fo = AbrirLecturaLocal("PerOtre.dno", Len(o))
    fc = AbrirLecturaLocal("Perscfdi.dno", Len(c))

    If fp = 0 Then
        Err.Raise vbObjectError + 1101, , "No existe el archivo de personal."
    End If

    If mIdFicha > LOF(fp) \ Len(p) Then
        Err.Raise vbObjectError + 1102, , "El empleado no existe."
    End If

    Get #fp, mIdFicha, p

    If fo > 0 Then
        If mIdFicha <= LOF(fo) \ Len(o) Then
            Get #fo, mIdFicha, o
        End If
    End If

    If fc > 0 Then
        If mIdFicha <= LOF(fc) \ Len(c) Then
            Get #fc, mIdFicha, c
        End If
    End If

    limpiarCampos

    Text1.Text = CStr(mIdFicha)

    'Datos personales
    Text2.Text = TextoLocal(p.RFC)
    Text3.Text = TextoLocal(o.curp)
    Text4.Text = TextoLocal(p.nom)
    Text5.Text = TextoLocal(p.ape1)
    Text6.Text = TextoLocal(p.ape2)

    'Datos complementarios
    MostrarComplementoLocal c

    Text29.Text = RTrim$(emp)

    mIdentidadFicha = IdentidadLocalCedula(p)

    LSet mCFDIOriginal = c

    mModoLocal = True

    Me.Caption = "Cedula fiscal - Datos locales"

    'Permitir editar solo los datos complementarios
    Text11.Locked = False
    Text13.Locked = False
    Text16.Locked = False
    Text17.Locked = False
    Text18.Locked = False
    Text19.Locked = False
    Text22.Locked = False

    Text11.MaxLength = Len(c.Cpostal)
    Text13.MaxLength = Len(c.Direccion)
    Text16.MaxLength = Len(c.Colonia)
    Text17.MaxLength = Len(c.Ciudad)
    Text18.MaxLength = Len(c.Delegacion)
    Text19.MaxLength = Len(c.Estado)
    Text22.MaxLength = Len(c.correo)

    Command2.Enabled = False

    Command3.Caption = "Actualizar"
    Command3.Visible = True
    Command3.Enabled = True

    GoTo Salida

ErrorCarga:
    descripcionError = Err.Description

Salida:
    On Error Resume Next

    If fp > 0 Then Close #fp
    If fo > 0 Then Close #fo
    If fc > 0 Then Close #fc

    On Error GoTo 0

    If descripcionError <> "" Then
        MsgBox "No fue posible recuperar la cedula local." & vbCrLf & descripcionError, vbExclamation
    End If
End Sub

Private Sub GuardarCedulaLocal()

    Dim fp As Integer
    Dim fc As Integer

    Dim p As per
    Dim c As EMP_1

    Dim controles As Variant
    Dim originales As Variant
    Dim actuales As Variant

    Dim nuevos(0 To 6) As String
    Dim cambios(0 To 6) As Boolean

    Dim i As Integer
    Dim cantidadCambios As Integer

    Dim guardado As Boolean
    Dim descripcionError As String

    On Error GoTo ErrorGuardar

    If Not mModoLocal Then Exit Sub
    If mIdFicha < 1 Then Exit Sub

    If Text1.Text <> CStr(mIdFicha) Then Exit Sub

    If StrComp(CurDir$, mRutaFicha, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 1103, , "El directorio de empresa ha cambiado."
    End If

    controles = Array(13, 16, 17, 19, 18, 11, 22)

    originales = Array(TextoLocal(mCFDIOriginal.Direccion), TextoLocal(mCFDIOriginal.Colonia), TextoLocal(mCFDIOriginal.Ciudad), TextoLocal(mCFDIOriginal.Estado), TextoLocal(mCFDIOriginal.Delegacion), TextoLocal(mCFDIOriginal.Cpostal), TextoLocal(mCFDIOriginal.correo))

    'Identificar exclusivamente los campos modificados
    For i = 0 To 6
        nuevos(i) = Trim$(Me.Controls("Text" & CStr(controles(i))).Text)
        cambios(i) = (StrComp(nuevos(i), CStr(originales(i)), vbBinaryCompare) <> 0)
        If cambios(i) Then
            cantidadCambios = cantidadCambios + 1
        End If
    Next i

    If cantidadCambios = 0 Then
        MsgBox "No existen cambios para guardar.", vbInformation
        Exit Sub
    End If

    'Comprobar que sigue siendo el empleado seleccionado
    fp = FreeFile

    Open "personal.dno" For Random Access Read Shared As #fp Len = Len(p)

    If LOF(fp) Mod Len(p) <> 0 Or mIdFicha > LOF(fp) \ Len(p) Then
        Err.Raise vbObjectError + 1104, , "El registro de personal ya no esta disponible."

    End If

    Lock #fp, mIdFicha

    Get #fp, mIdFicha, p

    If IdentidadLocalCedula(p) <> mIdentidadFicha Then
        Err.Raise vbObjectError + 1105, , "El empleado ya no coincide con la ficha cargada."
    End If

    'Abrir exclusivamente el archivo que se modificara
    fc = FreeFile

    Open "Perscfdi.dno" For Random Access Read Write Lock Write As #fc Len = Len(c)

    If LOF(fc) Mod Len(c) <> 0 Then
        Err.Raise vbObjectError + 1106, , "Perscfdi.dno contiene registros incompletos."
    End If

    If mIdFicha <= LOF(fc) \ Len(c) Then
        Get #fc, mIdFicha, c
    End If

    actuales = Array(TextoLocal(c.Direccion), TextoLocal(c.Colonia), TextoLocal(c.Ciudad), TextoLocal(c.Estado), TextoLocal(c.Delegacion), TextoLocal(c.Cpostal), TextoLocal(c.correo))

    'Comprobar que los datos modificados no cambiaron
    'mientras estaba abierta la ficha.
    For i = 0 To 6
        If cambios(i) Then
            If CStr(originales(i)) <> CStr(actuales(i)) Then
                Err.Raise vbObjectError + 1107, , "Los datos fueron modificados por otro proceso. Vuelva a recuperar el empleado."
            End If
        End If
    Next i

    'Conservar todos los campos no modificados
    For i = 0 To 6
        If cambios(i) Then
            If Len(nuevos(i)) > Me.Controls("Text" & CStr(controles(i))).MaxLength Then
                Err.Raise vbObjectError + 1108, , "El dato supera la longitud permitida."

            End If

            Select Case i

                Case 0
                    c.Direccion = nuevos(i)

                Case 1
                    c.Colonia = nuevos(i)

                Case 2
                    c.Ciudad = nuevos(i)

                Case 3
                    c.Estado = nuevos(i)

                Case 4
                    c.Delegacion = nuevos(i)

                Case 5
                    c.Cpostal = nuevos(i)

                Case 6
                    c.correo = nuevos(i)
                    
            End Select
        End If
    Next i

    'Guardar exclusivamente el ID seleccionado
    Put #fc, mIdFicha, c

    LSet mCFDIOriginal = c

    guardado = True

    GoTo Salida

ErrorGuardar:
    descripcionError = Err.Description

Salida:
    On Error Resume Next

    If fc > 0 Then Close #fc
    If fp > 0 Then Close #fp

    On Error GoTo 0

    If guardado Then
        MostrarComplementoLocal c
        MsgBox "Se actualizaron los datos del empleado " & mIdFicha & ".", vbInformation
    ElseIf descripcionError <> "" Then
        MsgBox "No fue posible actualizar la cedula local." & vbCrLf & descripcionError, vbExclamation
    End If
End Sub
