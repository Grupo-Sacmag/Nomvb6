VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form4 
   BackColor       =   &H8000000A&
   Caption         =   "NOMINA: EDICION DE PERSONAL"
   ClientHeight    =   8640
   ClientLeft      =   465
   ClientTop       =   885
   ClientWidth     =   12600
   Icon            =   "nomedi.frx":0000
   LinkTopic       =   "Form4"
   ScaleHeight     =   8640
   ScaleWidth      =   12600
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command1 
      Caption         =   "Limpiar"
      Height          =   375
      Left            =   11400
      TabIndex        =   4
      Top             =   120
      Width           =   855
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   7440
      TabIndex        =   3
      Top             =   120
      Width           =   3855
   End
   Begin MSFlexGridLib.MSFlexGrid dat 
      Height          =   4935
      Left            =   240
      TabIndex        =   2
      Top             =   2520
      Visible         =   0   'False
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   8705
      _Version        =   393216
   End
   Begin VB.TextBox TexEdicion 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   7335
   End
   Begin MSFlexGridLib.MSFlexGrid ListPer 
      Height          =   7575
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   13361
      _Version        =   393216
      Cols            =   6
      FixedCols       =   2
   End
   Begin VB.Menu editarch 
      Caption         =   "&Archivo"
      Index           =   0
      Begin VB.Menu ArOrd 
         Caption         =   "&Ordenar"
         Begin VB.Menu ArOrAlf 
            Caption         =   "&Alfabeticamente"
         End
         Begin VB.Menu ArOrNum 
            Caption         =   "&Numericamente"
         End
      End
      Begin VB.Menu saldosSIA 
         Caption         =   "Actualizar SIA"
      End
      Begin VB.Menu ArSep1 
         Caption         =   "-"
      End
      Begin VB.Menu editsale 
         Caption         =   "&Salida"
         Index           =   1
      End
   End
   Begin VB.Menu EditAr 
      Caption         =   "&Edicion"
      Begin VB.Menu EdCopiar 
         Caption         =   "&Copiar"
         Shortcut        =   ^C
      End
      Begin VB.Menu EdiSep1 
         Caption         =   "-"
      End
      Begin VB.Menu EdPegar 
         Caption         =   "&Pegar"
         Shortcut        =   ^V
      End
      Begin VB.Menu EdiSep2 
         Caption         =   "-"
      End
      Begin VB.Menu EditSelTot 
         Caption         =   "&Seleccionar Todo"
      End
      Begin VB.Menu EdSep3 
         Caption         =   "-"
      End
      Begin VB.Menu EdSup 
         Caption         =   "&Suprimir titulos"
      End
   End
   Begin VB.Menu edim 
      Caption         =   "&Imprimir"
      Index           =   0
      Begin VB.Menu edimalf 
         Caption         =   "&Pantalla"
         Index           =   1
      End
      Begin VB.Menu sep1 
         Caption         =   "-"
      End
      Begin VB.Menu edimnum 
         Caption         =   "&Total"
         Index           =   2
      End
   End
   Begin VB.Menu helpMe 
      Caption         =   "&Ayuda"
      Begin VB.Menu sinFiltroCarga 
         Caption         =   "Carga General"
      End
      Begin VB.Menu calcularIntegrado 
         Caption         =   "Calcular integrado"
      End
      Begin VB.Menu isrCalculo 
         Caption         =   "Calcular ISR"
      End
   End
End
Attribute VB_Name = "Form4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ValorAnt
Private mCargandoPersonal As Boolean
Private mSinFiltro As Boolean

Sub RecPra()
    ListPer.TextMatrix(ListPer.Row, 1) = Trim(personal.ape1) + " " + Trim(personal.ape2) + " " + Trim(personal.nom)
    ListPer.TextMatrix(ListPer.Row, 2) = Trim(personal.RFC)
    ListPer.TextMatrix(ListPer.Row, 3) = Trim(Otros_Rgtros.curp)
    ListPer.TextMatrix(ListPer.Row, 4) = " " + Replace(Trim(personal.imss), "-", "")
    ListPer.TextMatrix(ListPer.Row, 5) = Trim(personal.fal)
    ListPer.TextMatrix(ListPer.Row, 6) = Trim(personal.fab)
    ListPer.TextMatrix(ListPer.Row, 7) = Format(personal.ingr, z1)
    ListPer.TextMatrix(ListPer.Row, 8) = Format(personal.viat, z1)
    ListPer.TextMatrix(ListPer.Row, 9) = Format(personal.otras, z1)
    ListPer.TextMatrix(ListPer.Row, 10) = Format(personal.integrado, z2)
   Rem ListPer.TextMatrix(ListPer.Row, 11) = Format(Clbnx.Q1, "<")
End Sub

Sub ArchCorr()

    Dim id As Long
    Dim otrosVacios As OtrasCh
    Dim descripcionError As String

    On Error GoTo ErrorGuardar

    If Not CeldaPersonalEditable() Then Exit Sub

    If Not IdRegistroValido(ListPer.TextMatrix(ListPer.Row, 0), id) Then Exit Sub
    rgtro = id
    If id > CantidadRegistrosLocal("personal.dno", Len(personal)) Then Exit Sub

    If ListPer.Col >= 7 And ListPer.Col <= 9 Then
        If Trim$(ListPer.Text) <> "" Then
            If Not IsNumeric(ListPer.Text) Then
                ListPer.Text = ValorAnt
                TexEdicion.Text = ValorAnt
                Exit Sub
            End If
        End If
    End If

    If ListPer.Text = CStr(ValorAnt) Then Exit Sub
    Close 1, 3
    Open "personal.dno" For Random As #1 Len = Len(personal)
    Get #1, id, personal
    Open "PerOtre.dno" For Random As #3 Len = Len(Otros_Rgtros)

    LSet Otros_Rgtros = otrosVacios

    If id <= LOF(3) \ Len(Otros_Rgtros) Then
        Get #3, id, Otros_Rgtros
    End If

    Select Case ListPer.Col
        Case 0, 1
            Rem nada
        Case 2
            personal.RFC = ListPer.Text
            Put #1, id, personal
        Case 3
            Otros_Rgtros.curp = ListPer.Text
            Put #3, id, Otros_Rgtros
        Case 4
            personal.imss = Replace(LTrim(ListPer.Text), "-", "")
            Put #1, id, personal
        Case 5
            If ListPer.Text <> "" Then
                Mes = Mid(ListPer.Text, 4, 2)
                yea = Mid(ListPer.Text, 7, 4)
                dia = Left(ListPer.Text, 2)
                
                If (Mes < 1) Or (Mes > 12) Then
                    MsgBox "Mes invalido "
                    Tex_Edicion = ValorAnt
                    ListPer.Text = ValorAnt
                    GoTo salte5
                End If
                
                If (dia < 1) Or (dia > dd(Mes)) Then
                    MsgBox "dia invalido "
                    Tex_Edicion = ValorAnt
                    ListPer.Text = ValorAnt
                    GoTo salte5
                End If
                
                If (yea < 0) Or (yea > empresa.ao) Then
                    MsgBox "Año invalido "
                    Tex_Edicion = ValorAnt
                    ListPer.Text = ValorAnt
                    GoTo salte5
                End If
            
            End If
            personal.fal = ListPer.Text
            Put #1, id, personal
salte5:
        Case 6
            If ListPer.Text <> "" Then
                Mes = Mid(ListPer.Text, 4, 2)
                yea = Mid(ListPer.Text, 7, 4)
                dia = Left(ListPer.Text, 2)
                
                If (Mes < 1) Or (Mes > 12) Then
                    MsgBox "Mes invalido "
                    Tex_Edicion = ValorAnt
                    ListPer.Text = ValorAnt
                    GoTo salte6
                End If
                
                If (dia < 1) Or (dia > dd(Mes)) Then
                    MsgBox "dia invalido "
                    Tex_Edicion = ValorAnt
                    ListPer.Text = ValorAnt
                    GoTo salte6
                End If
                
                If (yea < 1900) Or (yea > empresa.ao) Then
                    MsgBox "Año invalido "
                    Tex_Edicion = ValorAnt
                    ListPer.Text = ValorAnt
                    GoTo salte6
                End If
            End If
            
            personal.fab = ListPer.Text
            Put #1, id, personal
salte6:
        Case 7
            If ListPer.Text = "" Then ListPer.Text = 0
                personal.ingr = ListPer.Text
                ListPer.Text = Format(ListPer.Text, z2$)
                If personal.ingr > 0 Then
                yea = Mid(personal.fal, 7, 4)
                If yea < 1900 Then
                    MsgBox "La fecha de ingreso no es correcta, no es posible calcular el salario integrado"
                Else
                    antig = CalcularAntiguedad(personal.fal)
                    facto = 0
                    factor antig, facto
                    personal.integrado = (personal.ingr * facto) + personal.viat + personal.otras
                    If personal.integrado > (empresa.sm * 25) Then personal.integrado = (empresa.sm * 25)
                        ListPer.TextMatrix(ListPer.Row, 10) = Format(personal.integrado, z2$)
                    End If
            End If
            Put #1, id, personal
        Case 8
            If ListPer.Text = "" Then ListPer.Text = 0
                personal.viat = ListPer.Text
                ListPer.Text = Format(ListPer.Text, z2$)
                yea = Mid(personal.fal, 7, 4)
            
                If yea < 1900 Then
                    MsgBox "La fecha de ingreso no es correcta, no es posible calcular el salario integrado"
                Else
                    antig = CalcularAntiguedad(personal.fal)
                    facto = 0
                    factor antig, facto
                    personal.integrado = (personal.ingr * facto) + personal.viat + personal.otras
                    If personal.integrado > (empresa.sm * 25) Then personal.integrado = (empresa.sm * 25)
                    ListPer.TextMatrix(ListPer.Row, 10) = Format(personal.integrado, z2$)
                End If
                
            Put #1, id, personal
            
        Case 9
            If ListPer.Text = "" Then ListPer.Text = 0
            personal.otras = ListPer.Text
            ListPer.Text = Format(ListPer.Text, z2$)
            yea = Mid(personal.fal, 7, 4)
            
            If yea < 1900 Then
                MsgBox "La fecha de ingreso no es correcta, no es posible calcular el salario integrado"
            Else
                antig = CalcularAntiguedad(personal.fal)
                facto = 0
                factor antig, facto
                personal.integrado = (personal.ingr * facto) + personal.viat + personal.otras
                If personal.integrado > (empresa.sm * 25) Then personal.integrado = (empresa.sm * 25)
                ListPer.TextMatrix(ListPer.Row, 10) = Format(personal.integrado, z2$)
            End If
            
            Put #1, id, personal
        Case 10
            MsgBox "No es posible modificar el salario Integrado "
            Tex_Edicion = ValorAnt
            ListPer.Text = ValorAnt
            End Select

    ValorAnt = ListPer.Text
    TexEdicion.Text = ListPer.Text

    GoTo Salida

ErrorGuardar:
    descripcionError = Err.Description
    ListPer.Text = ValorAnt
    TexEdicion.Text = ValorAnt

Salida:
    On Error Resume Next
    Close 1, 3
    On Error GoTo 0
    If descripcionError <> "" Then
        MsgBox "No fue posible actualizar el registro." & vbCrLf & descripcionError, vbExclamation, "Edicion de personal"
    End If

End Sub
Sub pertit()
    fontviejo = Printer.FontSize
    Printer.FontSize = 10
    Printer.FontBold = True
    ancho1 = Int(Printer.TextWidth(empresa.name) / 2)
    Printer.CurrentX = (65 * 120) - ancho1
    Printer.Print empresa.name;
    Printer.Print
    titulo$ = "LISTADO DE PERSONAL " + LTrim$(Str$(empresa.ao))
    ancho1 = Int(Printer.TextWidth(titulo$) / 2)
    ancho2 = (55 * 120) - ancho1
    Printer.CurrentX = ancho2
    Printer.Print titulo$
    Printer.Print
    Printer.Line (0, Printer.CurrentY)-((130 * 120), Printer.CurrentY + 50), , BF
    Printer.FontSize = fontviejo
    Printer.Print
    Printer.CurrentX = (120 * 3)
    Printer.Print "No.";
    Printer.CurrentX = (120 * 10)
    Printer.Print " N o m b r e";
    Printer.CurrentX = (120 * 32)
    Printer.Print "R.F.C.";
    Printer.CurrentX = (120 * 42)
    Printer.Print " I.M.S.S.";
    Printer.CurrentX = (120 * 50)
    Printer.Print "F.Alta";
    Printer.CurrentX = (120 * 59)
    Printer.Print "F.baja";
    Printer.CurrentX = (120 * 68)
    Printer.Print "Diario";
    Printer.CurrentX = (120 * 76)
    Printer.Print "O.F.";
    Printer.CurrentX = (120 * 84)
    Printer.Print "Otros";
    Printer.CurrentX = (120 * 90)
    Printer.Print "Integrado"
    Printer.Print
    Printer.Line (0, Printer.CurrentY)-((130 * 120), Printer.CurrentY + 50), , BF
    Printer.FontBold = False
    Printer.Print
    Printer.Print
    Printer.Print
End Sub
Sub linea()
        apelativo1$ = RTrim$(personal.ape1) + " " + RTrim$(personal.ape2) + " " + RTrim$(personal.nom)
        Printer.CurrentX = (120 * 7)
        Printer.Print apelativo1$;
        Printer.CurrentX = (120 * 30)
        Printer.Print personal.RFC;
        Printer.CurrentX = (120 * 40)
        Printer.Print personal.imss;
        Printer.CurrentX = (120 * 50)
        Printer.Print personal.fal;
        Printer.CurrentX = (120 * 58)
        Printer.Print personal.fab;

        valor$ = Format(personal.ingr, z2$): uso$ = z2$
        pone = 0: colocar pone, valor$, uso$
        Printer.CurrentX = (120 * 68) + pone
        Printer.Print valor$;

        If personal.viat > o Then
            valor$ = Format(personal.viat, z2$)
            pone = 0: colocar pone, valor$, uso$
            Printer.CurrentX = (120 * 76) + pone
            Printer.Print valor$;
        End If
        
        If personal.otras > 0 Then
            valor$ = Format(personal.otras, z2$)
            pone = 0: colocar pone, valor$, uso$
            Printer.CurrentX = (120 * 84) + pone
            Printer.Print valor$;
        End If
        
        valor$ = Format(personal.integrado, z2$)
        pone = 0: colocar pone, valor$, uso$
        Printer.CurrentX = (120 * 90) + pone
        Printer.Print valor$
proximo:
End Sub

Private Sub ArOrAlf_Click()
    colanti = ListPer.Col
    renati = ListPer.Row
    ListPer.Row = 1
    ListPer.Col = 1
    ListPer.RowSel = ListPer.Rows - 1
    ListPer.Sort = 1
    ListPer.Col = colanti
    ListPer.Row = renati

End Sub

Private Sub ArOrNum_Click()
    colanti = ListPer.Col
    renati = ListPer.Row
    ListPer.Row = 1
    ListPer.Col = 0
    ListPer.RowSel = ListPer.Rows - 1
    ListPer.Sort = 3
    ListPer.Col = colanti
    ListPer.Row = renati
    ListPer.SetFocus
End Sub

Private Sub calcularIntegrado_Click()
Dim i As Integer
Dim idEmp As Integer
Dim lAntig As Integer
Dim dFacto As Double
Dim cSdi As Currency
Dim empFile As String
Dim empRecord As Integer
Dim fNum As Integer
Dim file2 As Integer
Dim dbFile As String

On Error GoTo ErrHandler

    ' 1. Asegurar la lectura del UMA actual
    empFile = "empresa.dno"
    If Dir(empFile) <> "" Then
        fNum = FreeFile
        Open empFile For Random As #fNum Len = Len(empresa)
        empRecord = LOF(fNum) / Len(empresa)
        If empRecord > 0 Then
            Get #fNum, empRecord, empresa
        End If
        Close #fNum
    End If

    ' 2. Abrir archivo de personal
    dbFile = "personal.dno"
    If Dir(dbFile) = "" Then
        MsgBox "No se encontrÃ³ el archivo de personal.", vbCritical, "Error"
        Exit Sub
    End If
    
    file2 = FreeFile
    Open dbFile For Random As #file2 Len = Len(personal)
    
    ' 3. Procesar filas de la cuadrÃ­cula
    For i = 1 To ListPer.Rows - 1
        If IsNumeric(ListPer.TextMatrix(i, 0)) Then
            idEmp = Val(ListPer.TextMatrix(i, 0))
            If idEmp > 0 Then
                Get #file2, idEmp, personal
                
                lAntig = CalcularAntiguedad(personal.fal)
                dFacto = 0
                factor lAntig, dFacto
                
                cSdi = (personal.ingr + personal.viat + personal.otras) * dFacto
                If empresa.sm > 0 Then
                    If cSdi > (empresa.sm * 25) Then cSdi = (empresa.sm * 25)
                End If
                
                personal.integrado = cSdi
                Put #file2, idEmp, personal
                
                ListPer.TextMatrix(i, 10) = Format(personal.integrado, z2)
            End If
        End If
    Next i
    
    Close #file2
    MsgBox "CÃ¡lculo de Salario Integrado completado con Ã©xito para todos los registros.", vbInformation, "Proceso Terminado"
    Exit Sub

ErrHandler:
    If file2 > 0 Then Close #file2
    MsgBox "Error en calcularIntegrado: " & Err.Description, vbCritical, "Error"
End Sub

Private Sub Command1_Click()
    Form_Load
End Sub

Private Sub EdCopiar_Click()
   Dim Temporal1
   Clipboard.Clear
   
    For i = ListPer.Row To ListPer.RowSel
        For f = ListPer.Col To ListPer.ColSel
            Temporal1 = Temporal1 + ListPer.TextMatrix(i, f)
            If f < ListPer.ColSel Then
                Temporal1 = Temporal1 & Chr(9)
            End If
        Next f
        Temporal1 = Temporal1 & Chr(13) & Chr(10)
      
    Next i
    
    Clipboard.SetText Temporal1
    ListPer.FixedCols = 2
    ListPer.FixedRows = 1
    ListPer.Row = 1: ListPer.Col = 2
    TexEdicion.Text = ListPer.Text

End Sub

Private Sub edimalf_Click(Index As Integer)
    Close 2
    Open "personal.dno" For Random As 2 Len = Len(personal)
    Dm = LOF(2) / Len(personal)
    Close 8
    Open "MAESTRO" For Random As 8 Len = Len(maestro)
    ddm = LOF(8) / Len(maestro)
    
    If Dm > 0 Then
        Printer.FontName = "Courier New"
        Printer.FontSize = 6
        Printer.Orientation = 1
        pertit
        For r = 1 To (ListPer.Rows - 1)
            rgtro = ListPer.TextMatrix(r, 0)
            valor = rgtro: uso$ = "####0.": ancho2 = 0
            colocar ancho2, valor, uso$
            Printer.CurrentX = 0 + ancho2
            Printer.Print rgtro;
            Get 2, rgtro, personal
            linea
            contador = contador + 1
            If contador > 83 Then
                contador = 0
                Printer.NewPage
                pertit
            End If
        Next r
        Printer.EndDoc
    End If
    Close 2
End Sub

Private Sub edimnum_Click(Index As Integer)
     Close 2, 8
     Open "personal.dno" For Random As 2 Len = Len(personal)
     Dm = LOF(2) / Len(personal)
     Open "maestro" For Random As 8 Len = Len(maestro)
     ddm = LOF(8) / Len(maestro)
 If Dm > 0 Then
     Printer.FontName = "Courier New"
     Printer.FontSize = 6
     Printer.Orientation = 1
     pertit
     For r = 1 To Dm
        rgtro = r
        valor = r: uso$ = "####0.": ancho2 = 0
        colocar ancho2, valor, uso$
        Printer.CurrentX = 0 + ancho2
        Printer.Print valor;
        Get 2, r, personal
        linea
        contador = contador + 1
        If contador > 83 Then
           contador = 0
           Printer.NewPage
           pertit
        End If
     Next r
     Printer.EndDoc
  End If
  Close 2
    
End Sub

Private Sub editsale_Click(Index As Integer)
 Unload Form4
 Form1.Show
End Sub

Private Sub EditSelTot_Click()
    Clipboard.Clear
    ListPer.Row = 0
    ListPer.Col = 0
    ListPer.RowSel = ListPer.Rows - 1
    ListPer.ColSel = ListPer.Cols - 1
End Sub

Private Sub EdPegar_Click()

    Dim contenido As String
    Dim filas As Variant
    Dim columnas As Variant

    Dim i As Long
    Dim j As Long

    Dim filaInicial As Long
    Dim columnaInicial As Long
    Dim filaDestino As Long
    Dim columnaDestino As Long

    If Not CeldaPersonalEditable() Then Exit Sub

    contenido = Clipboard.GetText(vbCFText)

    If contenido = "" Then Exit Sub

    contenido = Replace(contenido, vbCrLf, vbLf)
    contenido = Replace(contenido, vbCr, vbLf)

    filas = Split(contenido, vbLf)

    filaInicial = ListPer.Row
    columnaInicial = ListPer.Col

    For i = LBound(filas) To UBound(filas)
        If i = UBound(filas) And filas(i) = "" Then Exit For
        filaDestino = filaInicial + i
        If filaDestino >= ListPer.Rows Then Exit For
        columnas = Split(filas(i), vbTab)

        For j = LBound(columnas) To UBound(columnas)
            columnaDestino = columnaInicial + j
            If columnaDestino >= ListPer.Cols Then Exit For
            ListPer.Row = filaDestino
            ListPer.Col = columnaDestino

            If CeldaPersonalEditable() Then
                ValorAnt = ListPer.Text
                ListPer.Text = UCase$(Trim$(columnas(j)))
                ArchCorr
            End If
        Next j
    Next i
    ListPer.Row = filaInicial
    ListPer.Col = columnaInicial
End Sub

Private Sub EdSup_Click()
 ListPer.FixedCols = 0
 ListPer.FixedRows = 0
End Sub

Private Sub Form_Load()
    CargarListaPersonal False, False
End Sub

Private Sub CargarListaPersonal(ByVal sinFiltro As Boolean, ByVal sincronizar As Boolean)

    Dim fp As Integer
    Dim fo As Integer
    Dim fb As Integer
    Dim fd As Integer

    Dim registro As Long
    Dim total As Long
    Dim anioBaja As Long

    Dim p As per
    Dim o As OtrasCh
    Dim b As Clabnx
    Dim d As sueldosDEON

    Dim otrosVacios As OtrasCh
    Dim bancoVacio As Clabnx
    Dim deonVacio As sueldosDEON

    Dim nombreCompleto As String
    Dim descripcionError As String

    On Error GoTo ErrorCarga

    mCargandoPersonal = True
    mSinFiltro = sinFiltro

    z2$ = "#,###,##0.0000"

    saldosSIA.Visible = Not EsEmpresaLocal(emp)
    saldosSIA.Caption = "Sincronizar SIA"

    If EsEmpresaLocal(emp) Then
        Me.Caption = "Edicion de personal - Modo local"
    Else
        Me.Caption = "Edicion de personal - " & EmpresaSIA(emp)
    End If
    
    fp = AbrirLecturaLocal("personal.dno", Len(p))
    fo = AbrirLecturaLocal("PerOtre.dno", Len(o))
    fb = AbrirLecturaLocal("bnxcla.dno", Len(b))
    fd = AbrirLecturaLocal("deon.dno", Len(d))

    total = 0

    If fp > 0 Then
        total = LOF(fp) \ Len(p)
    End If

    Dm = total

    ListPer.Redraw = False

    ListPer.FixedRows = 0
    ListPer.FixedCols = 0

    ListPer.Clear
    ListPer.Cols = 13
    ListPer.Rows = 1

    ListPer.Row = 0

    ListPer.TextMatrix(0, 0) = "#"
    ListPer.TextMatrix(0, 1) = "Nombre"
    ListPer.TextMatrix(0, 2) = "RFC"
    ListPer.TextMatrix(0, 3) = "CURP"
    ListPer.TextMatrix(0, 4) = "IMSS"
    ListPer.TextMatrix(0, 5) = "Fcha.Alta"
    ListPer.TextMatrix(0, 6) = "Fcha.Baja"
    ListPer.TextMatrix(0, 7) = "Salario dia"
    ListPer.TextMatrix(0, 8) = "O.F. dia"
    ListPer.TextMatrix(0, 9) = "Otros diario"
    ListPer.TextMatrix(0, 10) = "Integrado"
    ListPer.TextMatrix(0, 11) = "Tarjeta Bnx"

    If sinFiltro Then
        ListPer.TextMatrix(0, 12) = "Sueldo DEON"
    Else
        ListPer.TextMatrix(0, 12) = "Impuesto (ISR)"
    End If

    ListPer.ColWidth(0) = 400
    ListPer.ColWidth(1) = 3200
    ListPer.ColWidth(2) = 2200
    ListPer.ColWidth(3) = 2200
    ListPer.ColWidth(4) = 1600
    ListPer.ColWidth(5) = 1200
    ListPer.ColWidth(6) = 1200
    ListPer.ColWidth(7) = 1200
    ListPer.ColWidth(8) = 1200
    ListPer.ColWidth(9) = 1200
    ListPer.ColWidth(10) = 1200
    ListPer.ColWidth(11) = 2200
    ListPer.ColWidth(12) = 2200

    For registro = 1 To total

        Get #fp, registro, p

        LSet o = otrosVacios
        LSet b = bancoVacio
        LSet d = deonVacio

        'Conservar posiciones originales
        If fo > 0 Then
            If registro <= LOF(fo) \ Len(o) Then
                Get #fo, registro, o
            End If
        End If
        If fb > 0 Then
            If registro <= LOF(fb) \ Len(b) Then
                Get #fb, registro, b
            End If
        End If
        If fd > 0 Then
            If registro <= LOF(fd) \ Len(d) Then
                Get #fd, registro, d
            End If
        End If

        anioBaja = Val(Mid$(p.fab, 7, 4))

        If Not sinFiltro Then

            If anioBaja > 0 And anioBaja < empresa.ao - 1 Then
                GoTo SiguienteEmpleado
            End If
        End If
        
        nombreCompleto = Trim$(TextoLocal(p.ape1) & " " & TextoLocal(p.ape2) & " " & TextoLocal(p.nom))

        'No mostrar posiciones vacias
        If nombreCompleto = "" Then
            GoTo SiguienteEmpleado
        End If

        ListPer.AddItem Format$(registro, "####0") & vbTab & nombreCompleto & vbTab & TextoLocal(p.RFC) & vbTab & TextoLocal(o.curp) & vbTab & (" " & Replace(TextoLocal(p.imss), "-", "")) & vbTab & TextoLocal(p.fal) & _
            vbTab & TextoLocal(p.fab) & vbTab & Format$(p.ingr, z2$) & vbTab & Format$(p.viat, z2$) & vbTab & Format$(p.otras, z2$) & vbTab & Format$(p.integrado, z2$) & vbTab & TextoLocal(b.Q1)
            
        If sinFiltro Then
            ListPer.TextMatrix(ListPer.Rows - 1, 12) = Format$(d.sueldoDeon, z2$)
        End If

SiguienteEmpleado:
    Next registro

    If ListPer.Rows > 1 Then
        ListPer.FixedRows = 1
        ListPer.FixedCols = 2

        ListPer.Row = 1
        ListPer.Col = 2
    End If
    GoTo Salida

ErrorCarga:
    descripcionError = Err.Description

Salida:
    On Error Resume Next

    If fp > 0 Then Close #fp
    If fo > 0 Then Close #fo
    If fb > 0 Then Close #fb
    If fd > 0 Then Close #fd

    ListPer.Redraw = True

    mCargandoPersonal = False

    listper_RowColChange

    On Error GoTo 0

    If descripcionError <> "" Then
        MsgBox "No fue posible cargar el personal." & vbCrLf & descripcionError, vbExclamation, "Edicion de personal"
    End If
End Sub

Private Sub eliminarTarjetas()
    Dim i As Integer
    Dim iteracion As String

    For i = 1 To ListPer.Rows
        If (ListPer.TextMatrix(i, 6) <> "") Then
            
            iteracion = ListPer.TextMatrix(i, 0)
            
            ListPer.TextMatrix(i, 11) = 0
            
            Clbnx.Q1 = 0
            
            Put 4, iteracion, Clbnx
            
        End If
    Next i

End Sub


Sub REPONE()
Dim Repuse
    Get 2, r, personal
    Get 3, r, Otros_Rgtros
    Get 4, r, Clbnx
    
    Repuse = Format(r, "####0") _
        & Chr(9) & apelativo$ _
        & Chr(9) & RTrim(personal.RFC) _
        & Chr(9) & RTrim(Otros_Rgtros.curp) _
        & Chr(9) & (" " + Replace(RTrim(personal.imss), "-", "")) _
        & Chr(9) & RTrim(personal.fal) _
        & Chr(9) & RTrim(personal.fab) _
        & Chr(9) & Format(personal.ingr, z2) _
        & Chr(9) & Format(personal.viat, z2) _
        & Chr(9) & Format(personal.otras, z2) _
        & Chr(9) & Format(personal.integrado, z2) _
        & Chr(9) & Format(Clbnx.Q1, "<")

End Sub
Private Sub list1_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        rgtro = Val(Mid$(list1.List(list1.ListIndex), 61, 6))
        Load Form2
        Form2.Show
     End If
End Sub

Private Sub Form_Resize()
On Error GoTo errorManejador
    ListPer.Width = ScaleWidth - 200
    ListPer.Height = Form4.Height * 0.85
Exit Sub

errorManejador:

End Sub

Private Function CeldaPersonalEditable() As Boolean
    Dim id As Long

    CeldaPersonalEditable = False

    If mCargandoPersonal Then Exit Function
    If ListPer.Row < 1 Then Exit Function
    If ListPer.Row >= ListPer.Rows Then Exit Function

    If ListPer.Col < 2 Or ListPer.Col > 9 Then Exit Function

    If Not IdRegistroValido(ListPer.TextMatrix(ListPer.Row, 0), id) Then Exit Function
    
    CeldaPersonalEditable = True
End Function

Private Sub listper_EnterCell()
    If CeldaPersonalEditable() Then
        ListPer.CellBackColor = &H80FF80
    End If
End Sub

Private Sub listper_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyDelete, vbKeyF2
            If Not CeldaPersonalEditable() Then
                KeyCode = 0
                Exit Sub
            End If
    End Select

    Select Case KeyCode
        Case vbKeyDelete
            ValorAnt = ListPer.Text
            ListPer.Text = ""
            ArchCorr
            KeyCode = 0

        Case vbKeyF2
            TexEdicion.Text = ListPer.Text
            TexEdicion.SetFocus
            TexEdicion.SelStart = Len(TexEdicion.Text)
            TexEdicion.SelLength = 0
            KeyCode = 0
    End Select
End Sub

Private Sub ListPer_KeyPress(KeyAscii As Integer)
    Dim id As Long
    
    If KeyAscii <> 13 Then Exit Sub
    KeyAscii = 0

    If ListPer.Row < 1 Then Exit Sub
    If Not IdRegistroValido(ListPer.TextMatrix(ListPer.Row, 0), id) Then Exit Sub
    Load Form2

    If Form2.cargarEmpleado(id) Then
        Form2.Show vbModal
    Else
        Unload Form2
    End If

    'Actualizar lista sin volver a sincronizar SIA
    CargarListaPersonal mSinFiltro, False

End Sub

Private Sub listper_LeaveCell()
    If mCargandoPersonal Then Exit Sub
    If ListPer.Row > 0 Then
        ListPer.CellBackColor = vbWhite
    End If
End Sub

Private Sub listper_RowColChange()
    If mCargandoPersonal Then Exit Sub
    ValorAnt = ListPer.Text
    TexEdicion.Locked = Not CeldaPersonalEditable()
    TexEdicion.Text = ListPer.Text
End Sub

Private Sub saldosSIA_Click()

    If EsEmpresaLocal(emp) Then Exit Sub

    Me.Caption = "Sincronizando personal con SIA..."
    Me.Refresh

    If SincronizarPersonalSIA(False) Then
        CargarListaPersonal mSinFiltro, False
    Else
        Me.Caption = "Edicion de personal - " & EmpresaSIA(emp)
    End If
End Sub

Private Sub sinFiltroCarga_Click()
    cargarEmpleadosSinFiltro
End Sub

Private Sub TexEdicion_Change()
    'Guardar solamente al confirmar con Enter
End Sub

Private Sub TexEdicion_KeyPress(KeyAscii As Integer)
    If Not CeldaPersonalEditable() Then
        KeyAscii = 0
        Exit Sub
    End If
    
    Select Case KeyAscii
        Case 13
            KeyAscii = 0
            ListPer.Text = UCase$(Trim$(TexEdicion.Text))
            ArchCorr
            ListPer.SetFocus
            
        Case 27
            KeyAscii = 0
            TexEdicion.Text = ValorAnt
            ListPer.SetFocus
    End Select
End Sub

Public Sub actualizarSaldos()
    'Deshabilitado hasta validar la relacion de IDs remotos
End Sub

Private Sub cargarEmpleadosSinFiltro()
    CargarListaPersonal True, False
End Sub

Public Sub calcularYAsignarImpuesto()
    Dim i As Integer
    Dim ingreso As Currency
    Dim viaticos As Currency
    Dim otras As Currency
    Dim ingresoTotal As Currency
    Dim largoArticulo As Double
    Dim filePath As String

    On Error GoTo ErrorHandler

    For i = 1 To ListPer.Rows - 1
        ' Verificar que las celdas no estén vacías antes de intentar convertirlas
        If Trim(ListPer.TextMatrix(i, 7)) <> "" And Trim(ListPer.TextMatrix(i, 8)) <> "" And Trim(ListPer.TextMatrix(i, 9)) <> "" Then
            ' Convertir los valores de las celdas a Currency
            ingreso = CCur(ListPer.TextMatrix(i, 7))
            viaticos = CCur(ListPer.TextMatrix(i, 8))
            otras = CCur(ListPer.TextMatrix(i, 9))

            ' Calcular el ingreso total
            ingresoTotal = ingreso + viaticos + otras
            ingresoTotal = ingresoTotal * 30

            filePath = Trim(Dir_imptos) & "Tab08Mes.ISR"

            ' Abrir archivo de impuestos
            Open filePath For Random As #99 Len = Len(articulo)
            largoArticulo = LOF(99) / Len(articulo)

            ' Calcular el impuesto
            impuestoPersonal = 0 ' Reiniciar impuestoPersonal para cada iteración
            For j = 1 To largoArticulo
                Get #99, j, articulo
                If ingresoTotal >= articulo.liminf And ingresoTotal <= articulo.limsup Then
                    impuestoPersonal = (((ingresoTotal - articulo.liminf) * articulo.porcsl / 100) + articulo.cuotaf)
                    Exit For
                End If
            Next j

            Close #99

            ' Asignar el resultado a la matriz, asegurando que el índice sea correcto
            ListPer.TextMatrix(i, 12) = Format(impuestoPersonal, z1$)
        End If
    Next i

    Exit Sub

ErrorHandler:
    MsgBox "Error al calcular el impuesto: " & Err.Description
End Sub

Private Sub isrCalculo_Click()
    calcularYAsignarImpuesto
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    ' 1. Solo se activa si la tecla presionada es Enter
    
    
    If KeyAscii = 13 Then
        
        Dim i As Long
        Dim filtro As String
        Dim NombreEnGrid As String
        
        ' 2. Prepara el texto del filtro
        filtro = UCase(Trim(Text1.Text))
        
        ' 3. Recorre las filas de la tabla (esto es súper rápido)
        For i = 1 To ListPer.Rows - 1 ' Empieza en 1 para no tocar la cabecera
            
            ' Toma el nombre de la columna 1 de la fila actual
            NombreEnGrid = UCase(ListPer.TextMatrix(i, 1))
            
            ' 4. Compara si el nombre CONTIENE el texto del filtro
            If InStr(1, NombreEnGrid, filtro) > 0 Then
                ' Si lo contiene, se asegura de que la fila sea visible
                ListPer.RowHeight(i) = -1 ' -1 es la altura por defecto
            Else
                ' Si NO lo contiene, OCULTA la fila poniendo su altura en 0
                ListPer.RowHeight(i) = 0
            End If
            
        Next i
        
    End If
End Sub

' comentario
