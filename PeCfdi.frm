VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form PeCfdi 
   Caption         =   "Datos complementarios de Personal"
   ClientHeight    =   5940
   ClientLeft      =   150
   ClientTop       =   450
   ClientWidth     =   9555
   LinkTopic       =   "Form9"
   ScaleHeight     =   5940
   ScaleWidth      =   9555
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin MSFlexGridLib.MSFlexGrid dat 
      Height          =   2175
      Left            =   240
      TabIndex        =   2
      Top             =   3480
      Visible         =   0   'False
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   3836
      _Version        =   393216
   End
   Begin VB.TextBox LTXT 
      Appearance      =   0  'Flat
      Height          =   288
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   7092
   End
   Begin MSFlexGridLib.MSFlexGrid PCpCfdi 
      Height          =   4932
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   9012
      _ExtentX        =   15901
      _ExtentY        =   8705
      _Version        =   393216
   End
   Begin VB.Menu ArCf 
      Caption         =   "&Archivo"
      Begin VB.Menu SincronizarSIA 
         Caption         =   "Sincronizar SIA"
      End
      Begin VB.Menu ArCfAbr 
         Caption         =   "&Abrir"
      End
      Begin VB.Menu ArCfGuarda 
         Caption         =   "&Guardar"
      End
      Begin VB.Menu ArCfsep1 
         Caption         =   "-"
      End
      Begin VB.Menu ArCfSale 
         Caption         =   "&Salida"
      End
   End
   Begin VB.Menu EdCf 
      Caption         =   "&Editar"
      Begin VB.Menu EdCfPegar 
         Caption         =   "&Pegar"
         Shortcut        =   ^V
      End
      Begin VB.Menu EdCfCopia 
         Caption         =   "&Copiar"
         Shortcut        =   ^C
      End
      Begin VB.Menu EdCfSep1 
         Caption         =   "-"
      End
      Begin VB.Menu EdCfInsertar 
         Caption         =   "&Insertar"
      End
      Begin VB.Menu EdCfEliminar 
         Caption         =   "&Eliminar"
      End
      Begin VB.Menu EdCfSep2 
         Caption         =   "-"
      End
      Begin VB.Menu EdCfSelT 
         Caption         =   "&Seleccionar Todo"
      End
   End
End
Attribute VB_Name = "PeCfdi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim temporal, Temporal1
Sub Col_Def()
PCpCfdi.Clear: PCpCfdi.Rows = 200: PCpCfdi.Cols = 9: PCpCfdi.FixedCols = 0
   PCpCfdi.FixedRows = 1
   PCpCfdi.Row = 0
   PCpCfdi.Col = 0: PCpCfdi.CellAlignment = 4: PCpCfdi.ColWidth(0) = 800: PCpCfdi.Text = "Num"
   PCpCfdi.Col = 1: PCpCfdi.CellAlignment = 4: PCpCfdi.ColWidth(1) = 3600: PCpCfdi.Text = "Nombre"
   PCpCfdi.Col = 2: PCpCfdi.CellAlignment = 4: PCpCfdi.ColWidth(2) = 2400: PCpCfdi.Text = "Direccion"
   PCpCfdi.Col = 3: PCpCfdi.CellAlignment = 4: PCpCfdi.ColWidth(3) = 2400: PCpCfdi.Text = "Colonia"
   PCpCfdi.Col = 4: PCpCfdi.CellAlignment = 4: PCpCfdi.ColWidth(4) = 2400: PCpCfdi.Text = "Ciudad"
   PCpCfdi.Col = 5: PCpCfdi.CellAlignment = 4: PCpCfdi.ColWidth(5) = 2400: PCpCfdi.Text = "Estado"
   PCpCfdi.Col = 6: PCpCfdi.CellAlignment = 4: PCpCfdi.ColWidth(6) = 2400: PCpCfdi.Text = "Delegacion"
   PCpCfdi.Col = 7: PCpCfdi.CellAlignment = 4: PCpCfdi.ColWidth(7) = 800: PCpCfdi.Text = "Codigo"
   PCpCfdi.Col = 8: PCpCfdi.CellAlignment = 4: PCpCfdi.ColWidth(8) = 2400: PCpCfdi.Text = "Correo "
   'pcpcfdi.Col = 9: pcpcfdi.CellAlignment = 4: pcpcfdi.ColWidth(9) = 600: pcpcfdi.Text = "Cons."
   
End Sub

Private Sub ArCfAbr_Click()

    Dim fp As Integer
    Dim fc As Integer
    Dim fo As Integer

    Dim registro As Long
    Dim totalPersonal As Long
    Dim totalCFDI As Long
    Dim totalOtros As Long

    Dim p As per
    Dim c As EMP_1
    Dim o As OtrasCh

    Dim cfdiVacio As EMP_1
    Dim otrosVacios As OtrasCh

    Dim nombre As String
    Dim descripcionError As String
    Dim mostrar As Boolean

    On Error GoTo ErrorCarga

    PCpCfdi.Redraw = False

    PCpCfdi.FixedRows = 0
    PCpCfdi.Rows = 1

    fp = AbrirLecturaLocal("personal.dno", Len(p))
    fc = AbrirLecturaLocal("Perscfdi.dno", Len(c))
    fo = AbrirLecturaLocal("PerOtre.dno", Len(o))

    If fp = 0 Then GoTo Salida

    totalPersonal = LOF(fp) \ Len(p)

    totalCFDI = 0
    totalOtros = 0

    If fc > 0 Then
        totalCFDI = LOF(fc) \ Len(c)
    End If
    
    If fo > 0 Then
        totalOtros = LOF(fo) \ Len(o)
    End If
    
    For registro = 1 To totalPersonal
        Get #fp, registro, p
        nombre = Trim$(TextoLocal(p.nom) & " " & TextoLocal(p.ape1) & " " & TextoLocal(p.ape2))

        'Omitir posiciones sin empleado
        If nombre = "" Then GoTo SiguienteEmpleadoCFDI

        'Limpiar estructuras del empleado anterior
        LSet c = cfdiVacio
        LSet o = otrosVacios

        'Recuperar datos complementarios CFDI
        If fc > 0 Then
            If registro <= totalCFDI Then
                Get #fc, registro, c
            End If
        End If

        'Recuperar CURP y otros datos
        If fo > 0 Then
            If registro <= totalOtros Then
                Get #fo, registro, o
            End If
        End If

        'Determinar si el empleado tiene informacion
        mostrar = MostrarPersonalCFDI(c.Direccion, c.Colonia, c.Ciudad, c.Estado, c.Delegacion, c.Cpostal, c.correo, p.RFC, o.curp, p.imss)

        'Conservar visibles los empleados pendientes de complementar en las empresas autorizadas para SIA.
        If Not mostrar Then
            If Not EsEmpresaLocal(emp) Then
                If TextoFicha(p.fab) = "" Then
                    mostrar = True
                End If
            End If
        End If
        
        If Not mostrar Then GoTo SiguienteEmpleadoCFDI

        PCpCfdi.AddItem Format$(registro, "####0") & vbTab & nombre & vbTab & TextoLocal(c.Direccion) & vbTab & TextoLocal(c.Colonia) & vbTab & TextoLocal(c.Ciudad) & vbTab & TextoLocal(c.Estado) & vbTab & TextoLocal(c.Delegacion) & vbTab & TextoLocal(c.Cpostal) & vbTab & TextoLocal(c.correo)

SiguienteEmpleadoCFDI:
    Next registro
    GoTo Salida

ErrorCarga:
    descripcionError = Err.Description

Salida:
    On Error Resume Next

    If fp > 0 Then Close #fp
    If fc > 0 Then Close #fc
    If fo > 0 Then Close #fo

    If PCpCfdi.Rows > 1 Then
        PCpCfdi.FixedRows = 1
    End If

    PCpCfdi.Redraw = True

    On Error GoTo 0

    If descripcionError <> "" Then
        MsgBox descripcionError, vbExclamation, "Datos complementarios"
    End If
End Sub

Private Sub ArCfGuarda_Click()
Dim EmpNum As Long
Dim totalPersonal As Long

totalPersonal = CantidadRegistrosLocal("personal.dno", Len(personal))

    Close 1
    Open "Perscfdi.dno" For Random As 1 Len = Len(Empleado_1)
    cm = LOF(1) / Len(Empleado_1)
    For renglon = 1 To PCpCfdi.Rows - 1
    
    If IdRegistroValido(PCpCfdi.TextMatrix(renglon, 0), EmpNum) Then
    If EmpNum <= totalPersonal Then
                Empleado_1.Direccion = PCpCfdi.TextMatrix(renglon, 2)
                Empleado_1.Colonia = PCpCfdi.TextMatrix(renglon, 3)
                Empleado_1.Ciudad = PCpCfdi.TextMatrix(renglon, 4)
                Empleado_1.Estado = PCpCfdi.TextMatrix(renglon, 5)
                Empleado_1.Delegacion = PCpCfdi.TextMatrix(renglon, 6)
                Empleado_1.Cpostal = PCpCfdi.TextMatrix(renglon, 7)
                Empleado_1.correo = PCpCfdi.TextMatrix(renglon, 8)
                Put 1, EmpNum, Empleado_1
        End If
    End If
Next renglon
    Close 1

End Sub

Private Sub ArCfSale_Click()
   Close
   Unload PeCfdi
End Sub

Private Sub SincronizarSIA_Click()

    If EsEmpresaLocal(emp) Then Exit Sub

    Me.Caption = "Sincronizando personal con SIA..."
    Me.Refresh

    If SincronizarPersonalSIA() Then
        ArCfAbr_Click
    End If

    Me.Caption = "Datos complementarios de Personal - " & EmpresaSIA(emp)

End Sub

Private Sub EdCfCopia_Click()
 Dim Temporal1
 Clipboard.Clear
   
   difer = PCpCfdi.RowSel - PCpCfdi.Row
   For i = PCpCfdi.Row To PCpCfdi.RowSel
      
      For f = PCpCfdi.Col To PCpCfdi.ColSel
            Temporal1 = Temporal1 + PCpCfdi.TextMatrix(i, f)
            If f < PCpCfdi.ColSel Then
                Temporal1 = Temporal1 & Chr(9)
            End If
      Next f
      Temporal1 = Temporal1 & Chr(13) & Chr(10)
      
   Next i
    Clipboard.SetText Temporal1

End Sub

Private Sub EdCfEliminar_Click()
 Dim w1 As Long
  For w1 = PCpCfdi.Row To PCpCfdi.RowSel
            PCpCfdi.RemoveItem PCpCfdi.Row
   Next w1

End Sub

Private Sub EdCfInsertar_Click()
  Dim W As Long
      For W = PCpCfdi.Row To PCpCfdi.RowSel
     PCpCfdi.AddItem (""), PCpCfdi.Row
    Next W

End Sub

Private Sub EdCfPegar_Click()
  Dim DeAqui As Integer, RetornoCarro As Long, InicioCopia As Long
  Temporal1 = ""
  temporal = Clipboard.GetText(vbCFText)

  RetornoCarro = PCpCfdi.Col
  InicioCopia = PCpCfdi.Row: DeAqui = InicioCopia
  InIPGr = InicioCopia: InIPGc = RetornoCarro
If temporal <> "" Then
  Clipboard.Clear
  DeAqui = 1
For i = 1 To Len(temporal)
    Select Case Mid(temporal, i, 1)
          Case Chr(9)
          LTXT.Text = Mid(temporal, DeAqui, (i - DeAqui))
          Temporal1 = Temporal1 + PCpCfdi.TextMatrix(PCpCfdi.Row, PCpCfdi.Col) & Chr(9)
          PCpCfdi.Text = Mid(temporal, DeAqui, (i - DeAqui))
          PCpCfdi.Col = PCpCfdi.Col + 1
          DeAqui = i + 1
          Case Chr(13)
          Temporal1 = Temporal1 + PCpCfdi.TextMatrix(PCpCfdi.Row, PCpCfdi.Col) & Chr(13)
          LTXT.Text = Mid(temporal, DeAqui, (i - DeAqui))
          PCpCfdi.Text = Mid(temporal, DeAqui, (i - DeAqui))
          If (PCpCfdi.Rows - 1) <= PCpCfdi.Row Then PCpCfdi.Rows = PCpCfdi.Rows + 1:
          PCpCfdi.Row = PCpCfdi.Row + 1: PCpCfdi.TopRow = 1
          DeAqui = i + 1
          Case Chr(10)
          Temporal1 = Temporal1 & Chr(10)
          PCpCfdi.Col = RetornoCarro
          DeAqui = i + 1
          Case Else
          Rem nada
    End Select
 Next i
 Rem pcpcfdi.Row = InicioCopia:
 PCpCfdi.Col = RetornoCarro
End If
 
 Clipboard.Clear
 Clipboard.SetText Clipboard.GetText + Temporal1
End Sub

Private Sub EdCfSelT_Click()
    Dim limite As Long
    Clipboard.Clear
    PCpCfdi.Row = 1: PCpCfdi.Col = 0
   For limite = 1 To PCpCfdi.Rows - 1
       renglon = limite
    If IsNumeric(PCpCfdi.TextMatrix(renglon, 0)) Then
           PCpCfdi.RowSel = PCpCfdi.Row
    End If
   Next limite
    PCpCfdi.ColSel = PCpCfdi.Cols - 1
End Sub

Private Sub Form_Load()
    Col_Def
    SincronizarSIA.Visible = Not EsEmpresaLocal(emp)

    If EsEmpresaLocal(emp) Then
        Me.Caption = "Datos complementarios de Personal - Modo local"
    Else
        Me.Caption = "Datos complementarios de Personal - " & EmpresaSIA(emp)
    End If
    
    ArCfAbr_Click
End Sub

Private Sub Form_Activate()
    Static hVentanaConfigurada As Long
    ConfigurarVentanaTareas Me.hWnd, hVentanaConfigurada
End Sub

Private Sub Form_Resize()

    PCpCfdi.Height = PeCfdi.Height * 0.85
    PCpCfdi.Width = PeCfdi.Width * 0.95
    
End Sub

Private Sub LTXT_Change()
    PCpCfdi.Text = LTXT.Text
End Sub

Private Sub pcpcfdi_EnterCell()
    PCpCfdi.CellBackColor = vbYellow
    valcelant = PCpCfdi.Text
    LTXT.Text = valcelant
    Rem If pcpcfdi.Row > 25 Then pcpcfdi.TopRow = pcpcfdi.TopRow + 1
    
End Sub

Private Sub pcpcfdi_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
            Case vbKeyDelete
               
               For q = PCpCfdi.Row To PCpCfdi.RowSel
                 
                 For W = PCpCfdi.Col To PCpCfdi.ColSel
                    
                    PCpCfdi.TextMatrix(q, W) = ""
                 Next W
               Next q
               
                LTXT.Text = PCpCfdi.Text
            Case vbKeyF2
                If PCpCfdi.Text <> "" Then valcelant = PCpCfdi.Text
                LTXT.Text = LTrim(RTrim(PCpCfdi.Text))
                LTXT.SetFocus
               
       End Select

End Sub

Private Sub pcpcfdi_KeyPress(KeyAscii As Integer)
    valcelant = PCpCfdi.Text
    LTXT.Text = Chr(KeyAscii)
    LTXT.SetFocus
End Sub

Private Sub pcpcfdi_LeaveCell()
   PCpCfdi.CellBackColor = vbWhite
End Sub

Private Function MostrarPersonalCFDI(ByVal Direccion As String, ByVal Colonia As String, ByVal Ciudad As String, ByVal Estado As String, ByVal Delegacion As String, ByVal codigoPostal As String, ByVal correo As String, _
    ByVal RFC As String, ByVal curp As String, ByVal nss As String) As Boolean

    MostrarPersonalCFDI = False

    If TextoFicha(Direccion) <> "" Then GoTo mostrar
    If TextoFicha(Colonia) <> "" Then GoTo mostrar
    If TextoFicha(Ciudad) <> "" Then GoTo mostrar
    If TextoFicha(Estado) <> "" Then GoTo mostrar
    If TextoFicha(Delegacion) <> "" Then GoTo mostrar
    If TextoFicha(codigoPostal) <> "" Then GoTo mostrar
    If TextoFicha(correo) <> "" Then GoTo mostrar

    If TextoFicha(RFC) <> "" Then GoTo mostrar
    If TextoFicha(curp) <> "" Then GoTo mostrar
    If TextoFicha(nss) <> "" Then GoTo mostrar

    Exit Function

mostrar:
    MostrarPersonalCFDI = True
End Function
