Attribute VB_Name = "Module1"
Type sueldosDEON
    sueldoDeon As Currency
    sueldoFactura As Currency
End Type

Type saldia
    Salario As Double
End Type

Type per
    nom As String * 20
    ape1 As String * 20
    ape2 As String * 20
    RFC As String * 18
    imss As String * 18
    fal As String * 12
    fab As String * 12
    ingr As Currency
    viat As Currency
    otras As Currency
    integrado As Currency
 End Type
 
 Type basini
     datoarch As String * 255
 End Type

 Type nom
     dias As Currency
     hsnor As Currency
     hs_no As Currency
     hsdbl As Currency
     hs_db As Currency
     hstri As Currency
     hs_tr As Currency
     ispt As Currency
     crdsal As Currency
     imss As Currency
     sueldo As Currency
     hs_nor As Currency
     hs_dbl As Currency
     hs_tri As Currency
     viaticos As Currency
     pvac As Currency
     otras As Currency
     aguin As Currency
     ptu As Currency
     exentos As Currency
     prestamos As Currency
     fonacot As Currency
     telefono As Currency
     otraded As Currency
  End Type
   Type nom_dos
     dias As Currency
     hsnor As Currency
     hs_no As Currency
     hsdbl As Currency
     hs_db As Currency
     hstri As Currency
     hs_tr As Currency
     ispt As Currency
     crdsal As Currency
     imss As Currency
     sueldo As Currency
     hs_nor As Currency
     hs_dbl As Currency
     hs_tri As Currency
     viaticos As Currency
     pvac As Currency
     otras As Currency
     aguin As Currency
     ptu As Currency
     exentos As Currency
     prestamos As Currency
     fonacot As Currency
     telefono As Currency
     otraded As Currency
  End Type
 Type art
     liminf As Currency
     limsup As Currency
     cuotaf As Currency
     porcsl As Currency
  End Type
  Type subs
     liminfs As Currency
     limsups As Currency
     cuotafs As Currency
     porcsls As Currency
  End Type
   Type cred
     crede As Currency
     crea As Currency
     cresam As Currency
  End Type
  
    Type empre
       name As String * 60
       ao As Integer
       sm As Currency
       psub As Currency
       fecha As String * 14
    End Type
  
    Type ob
    O_1 As Integer
    por_1 As Integer
    im_1 As Currency
    O_2 As Integer
    por_2 As Integer
    im_2 As Currency
    O_3 As Integer
    por_3 As Integer
    im_3 As Currency
    O_4 As Integer
    por_4 As Integer
    im_4 As Currency
    O_5 As Integer
    por_5 As Integer
    im_5 As Currency
    O_6 As Integer
    por_6 As Integer
    im_6 As Currency
    O_7 As Integer
    por_7 As Integer
    im_7 As Currency
    O_8 As Integer
    por_8 As Integer
    im_8 As Currency
    O_9 As Currency
    por_9 As Integer
    im_9 As Currency
    O_10 As Integer
    por_10 As Integer
    im_10 As Currency
    O_11 As Integer
    por_11 As Integer
    im_11 As Currency
    O_12 As Integer
    por_12 As Integer
    im_12 As Currency
    O_13 As Integer
    por_13 As Integer
    im_13 As Currency
    O_14 As Integer
    por_14 As Integer
    im_14 As Currency
    O_15 As Integer
    por_15 As Integer
    im_15 As Currency
    O_16 As Integer
    por_16 As Integer
    im_16 As Currency
    O_17 As Integer
    por_17 As Integer
    im_17 As Currency
    O_18 As Integer
    por_18 As Integer
    im_18 As Currency
    O_19 As Integer
    por_19 As Integer
    im_19 As Currency
    O_20 As Integer
    por_20 As Integer
    im_20 As Currency

 End Type
 Type CAT_MA
    B1 As String * 6
    B2 As String * 32
    B3 As String * 16
    B4 As String * 5
    B5 As String * 5
End Type
Type CAT_AX
    C1 As String * 6
    C2 As String * 32
    C3 As String * 16
    C4 As String * 5
    C5 As String * 5
End Type
Rem es la tarjeta banamex
Type Clabnx
    Q1 As String * 16
End Type
 
 Type da_id
       Emp_Rfc As String * 25
       Emp_Dom As String * 70
       Rep_Legapp As String * 20
       Rep_Legapm As String * 20
       Rep_Legapn As String * 20
       Rep_Rfc As String * 25
       Rep_Curp As String * 25
       suc As String * 4
       cta As String * 12
       dias As Integer
       clte As String * 12
  End Type
 Type ult
     num As Long
     ubi As Integer
     renglon As Long
     texto As String
     Poliza As Integer
     Impresion As Integer
 End Type
 Type refo
      Mes As Integer
      dia As Integer
 End Type
 
 Type imptosp
        ImpTIni As Currency
        ImpTFin As Currency
        SubAIni As Currency
        SubAFin As Currency
        SubNIni As Currency
        SubNFin As Currency
        CalcDoble As Integer
 End Type
 Type NominaXFuera
     Cordinador As Integer
     Empleado As Integer
     DiasTrab As Integer
     Comentarios As String * 100
     Aplicado As Integer
 End Type
 
 Public DEON As sueldosDEON
 Public con As New ADODB.Connection
 Public strconnect As String
 Public emp As String
 Public NxF As NominaXFuera, NxFTmP As NominaXFuera
 Public ReferOper As refo
 Public li As Long, Imto_deotra As Currency, P_sub1 As Currency
 Public DifImptos As imptosp, Tot_dias As Currency, Crd_deotra As Currency, Crpag_deotra As Currency
 Public Dat_ide As da_id, SubT_Mes As String
 Public Clbnx As Clabnx
 Public CATAUX As CAT_AX
 Public salarioDI As saldia
 Public basico As basini
 Public obras As ob
 Public maestro As ob, creere As Currency
 Public empresa As empre, ingresos As Currency
 
 Public nomina As nom
 Public nominaAnterior As nom_dos
 
 Public Type ControlFechaNomina
    Version As Integer
    Archivo As String * 255
    Tipo As Integer
    Creacion As Date
    FechaLimite As Date
    anio As Integer
    Mes As Integer
    DiaPago As Integer
    Quincena As Integer
    fechaPago As String * 20
    CalculoAnual As Integer
    ExentoInicial As Currency
    titulo As String * 150
End Type

Public RutaEdicionSolicitada As String

Public SalidaDesdeVisor As Boolean
Public VisorTieneCMP As Boolean
Public VisorFechaInicial As Date
Public VisorFechaFinal As Date
 
Public deducciones As Currency
Public personal As per, neto As Currency
Public rgtro As Double, CREDITO_PROV As Currency
Public articulo As art, final As Long, APLICAR
Public subsidio As subs, impto As Currency
Public credito As cred, base As Currency, Sub_Aplic1 As Currency, ImtoTo_otra As Currency
Public z1$, mm(12) As String * 20, cm, Dm, z2$, ddm
Public subdirectorio$, valor$, dd(12) As Integer
Public Dir_imptos As String, regtro As Integer
Public arch_tr As String, tar As Integer, Direc_torio
Public dir_obras As String, baseanual As Currency, cal_anual As Integer, baseor As Currency
Public obra(22) As Currency, porcentaje(22) As Currency, Base_anual1 As Currency, Psub_Extra As Currency
Public estadoDelaConexion

Private Const EMPRESA_SACMAG As String = "SACMAG DE MEXICO, S.A. DE C.V."
Private Const EMPRESA_CORDINA As String = "COORDINACION TECNICO ADMINISTRATIVA DE OBRAS, S.A. DE C.V."
Private Const EMPRESA_SUPERVISORES As String = "SUPERVISORES TECNICOS, S.A. DE C.V."
Private Const EMPRESA_CONSULTORES As String = "CONSULTORES EN TECNOLOGIA DE SUELOS S.A. DE C.V."
 
Public Function EmpresaSIA(ByVal nombreEmpresa As String) As String

    EmpresaSIA = ""

    nombreEmpresa = RTrim$(nombreEmpresa)

    If Not EmpresaAutorizadaSIA(nombreEmpresa) Then
        Exit Function
    End If

    Select Case True

        Case StrComp(nombreEmpresa, EMPRESA_SACMAG, vbBinaryCompare) = 0
            EmpresaSIA = "SACMAG"

        Case StrComp(nombreEmpresa, EMPRESA_CORDINA, vbBinaryCompare) = 0
            EmpresaSIA = "CORDINA"

        Case StrComp(nombreEmpresa, EMPRESA_SUPERVISORES, vbBinaryCompare) = 0
            EmpresaSIA = "SUPERVISA"

        Case StrComp(nombreEmpresa, EMPRESA_CONSULTORES, vbBinaryCompare) = 0
            EmpresaSIA = "CONSULTE"
            
    End Select
End Function

Public Function EsEmpresaLocal(ByVal nombreEmpresa As String) As Boolean
    EsEmpresaLocal = (EmpresaSIA(nombreEmpresa) = "")
End Function

Public Function IdRegistroValido(ByVal valor As Variant, ByRef id As Long) As Boolean
    Dim numero As Double

    On Error GoTo Salida

    IdRegistroValido = False
    id = 0

    If IsNull(valor) Then Exit Function
    If Not IsNumeric(valor) Then Exit Function

    numero = CDbl(valor)

    If numero < 1 Then Exit Function
    If numero > 2147483647# Then Exit Function
    If numero <> Fix(numero) Then Exit Function

    id = CLng(numero)

    IdRegistroValido = True

Salida:

End Function

Public Function ValorSIA(ByVal valor As Variant) As String
    
    ValorSIA = ""
    
    If IsNull(valor) Then Exit Function
    If IsEmpty(valor) Then Exit Function
    
    ValorSIA = Trim$(CStr(valor))
    
    If UCase$(ValorSIA) = "N/A" Then
        ValorSIA = ""
    End If

End Function

Public Function IdentidadPersonalCoincide(ByVal rfcLocal As String, ByVal curpLocal As String, ByVal rfcRemoto As String, ByVal curpRemoto As String) As Boolean

    Dim coincideRFC As Boolean
    Dim coincideCURP As Boolean

    rfcLocal = UCase$(ValorSIA(rfcLocal))
    curpLocal = UCase$(ValorSIA(curpLocal))

    rfcRemoto = UCase$(ValorSIA(rfcRemoto))
    curpRemoto = UCase$(ValorSIA(curpRemoto))

    IdentidadPersonalCoincide = False

    If rfcLocal <> "" And rfcRemoto <> "" Then
        If rfcLocal <> rfcRemoto Then Exit Function
        coincideRFC = True
    End If

    If curpLocal <> "" And curpRemoto <> "" Then
        If curpLocal <> curpRemoto Then Exit Function
        coincideCURP = True
    End If
    IdentidadPersonalCoincide = coincideRFC Or coincideCURP
End Function
 
Sub veridir()
    On Error GoTo corrdire
    Dir_imptos = DirecT_arifas
    Open "C:\GconTA\perma.dno" For Random As #7 Len = Len(basico)
    fin_basico = LOF(7) / Len(basico)
    
    If fin_basico > 0 Then
        Get 7, 1, basico
        Direc_torio = RTrim(basico.datoarch)
        If Direc_torio <> "" Then
            Form1.Drive1.Drive = Left(Direc_torio, 2)
            ChDir Direc_torio
            Form1.Dir1 = Direc_torio
            Close 7
        End If

        Open "C:\GconTA\perma.dno" For Random As #7 Len = Len(basico)
        fin_basico = LOF(7) / Len(basico)

        If fin_basico > 1 Then
            Get 7, 2, basico
            dir_obras = RTrim(basico.datoarch)
        End If
    End If

    Close 7
    Exit Sub

corrdire:
    Close 7
    ChDir "C:\GconTa\"
End Sub
  Sub detbase()
     Close 10: SUMA_CREDITO_MES = 0
     Open "AcuNom2.dno" For Random As 10 Len = Len(ArAcum)
     lq_2 = LOF(10) / Len(ArAcum)
     If lq_2 = 0 Then
          MsgBox "No Existe archivo acumulado para calcular la ultima nomina", vbCritical + vbDefaultButton1, "Captura Nomina"
          Else
          Get 10, rgtro, ArAcum
         Rem ******* PRIMA VACACIONAL  ***************************************************
          Acumul_virtual
          vaca = ArAcum.Pvaca
          'If vaca < (empresa.sm * 15) Then
                'vaca = 0
                'Else
                'vaca = ArAcum.Pvaca - (empresa.sm * 15)
          'End If
          Rem ******************* AGUINALDO ANUAL  ***************************************
          agu_i = ArAcum.Pagui
          'If agu_i < (empresa.sm * 30) Then
                'agu_i = 0
                'Else
                'agu_i = ArAcum.Pagui - (empresa.sm * 30)
                
          'End If
        Rem ************* PTU  *************************************************************
          pt_u = ArAcum.PPTU
          'If pt_u < (empresa.sm * 15) Then
                'pt_u = 0
                'Else
                'pt_u = ArAcum.PPTU - (empresa.sm * 15)
          'End If
'          Stop
          baseanual = ArAcum.Pnormal + ArAcum.Pextra + ArAcum.Potras + ArAcum.Pviaticos + vaca + agu_i + pt_u
          
          SUMA_CREDITO_MES = ArAcum.DCrApl
      End If
       Rem P_sub1 = (Sub_Aplic1 + ArAcum.DSubioAp) / (psub_extra + ArAcum.DSubioAp + ArAcum.DSubNoap)
       
End Sub
Sub Acumul_virtual()
If li = 2165 Then
    Stop
End If


If Form8.ConNom1.TextMatrix(li, 0) <> "" Then regtro = Form8.ConNom1.TextMatrix(li, 0) Else regtro = 0
If Form8.ConNom1.TextMatrix(li, 2) <> "" Then nomina.dias = Form8.ConNom1.TextMatrix(li, 2) Else nomina.dias = 0
If Form8.ConNom1.TextMatrix(li, 3) <> "" Then nomina.sueldo = Form8.ConNom1.TextMatrix(li, 3) Else nomina.sueldo = 0
If Form8.ConNom1.TextMatrix(li, 4) <> "" Then nomina.hs_nor = Form8.ConNom1.TextMatrix(li, 4) Else nomina.hs_nor = 0
If N_ormal = 1 Then
     If Form8.ConNom1.TextMatrix(li, 5) <> "" Then nomina.aguin = Form8.ConNom1.TextMatrix(li, 5) Else nomina.aguin = 0
        Else
        If Form8.ConNom1.TextMatrix(li, 5) <> "" Then nomina.hs_dbl = Form8.ConNom1.TextMatrix(li, 5) Else nomina.hs_dbl = 0
   End If
   If N_ormal = 1 Then
        If Form8.ConNom1.TextMatrix(li, 6) <> "" Then nomina.ptu = Form8.ConNom1.TextMatrix(li, 6) Else nomina.ptu = 0
        Else
        If Form8.ConNom1.TextMatrix(li, 6) <> "" Then nomina.hs_tri = Form8.ConNom1.TextMatrix(li, 6) Else nomina.hs_tri = 0
   End If
   If Form8.ConNom1.TextMatrix(li, 7) <> "" Then
                nomina.viaticos = Form8.ConNom1.TextMatrix(li, 7)
                Else
                nomina.viaticos = 0
   End If
   If Form8.ConNom1.TextMatrix(li, 8) <> "" Then
                nomina.pvac = Form8.ConNom1.TextMatrix(li, 8)
                Else
                nomina.pvac = 0
   End If
   If Form8.ConNom1.TextMatrix(li, 9) <> "" Then
                nomina.otras = Form8.ConNom1.TextMatrix(li, 9)
                Else
                nomina.otras = 0
   End If
   If Form8.ConNom1.TextMatrix(li, 10) <> "" Then
                nomina.exentos = Form8.ConNom1.TextMatrix(li, 10)
                Else
                nomina.exentos = 0
   End If
'Stop
ArAcum.Pdias = ArAcum.Pdias + nomina.dias
ArAcum.Pnormal = ArAcum.Pnormal + nomina.sueldo
ArAcum.Pextra = ArAcum.Pextra + (nomina.hs_nor + nomina.hs_dbl + nomina.hs_tri)
ArAcum.Pviaticos = ArAcum.Pviaticos + nomina.viaticos
ArAcum.Pagui = ArAcum.Pagui + nomina.aguin
ArAcum.Pvaca = ArAcum.Pvaca + nomina.pvac
ArAcum.Potras = ArAcum.Potras + nomina.otras
ArAcum.PPTU = ArAcum.PPTU + nomina.ptu
ArAcum.Pexenta = ArAcum.Pexenta + nomina.exentos
Rem ArAcum.DImpto = ArAcum.DImpto + nom_com.ImpTot
SUMA_CREDITO_MES = ArAcum.DCrPag
If Sub_Aplic1 > 0 Then
    P_sub1 = (ArAcum.DSubioAp + Sub_Aplic1) / (Psub_Extra + ArAcum.DSubioAp + ArAcum.DSubNoap)
End If
'Stop
End Sub
Sub Acum_Doble()
     Close 10
     Psub_Extra = 0
     Base_anual1 = 0
     Tot_dias = 0
     P_sub1 = 0
     Sub_Aplic1 = 0
     Crd_deotra = 0
     Crpag_deotra = 0
     Open "AcuNom1.dno" For Random As 10 Len = Len(ArAcum)
     lq_2 = LOF(10) / Len(ArAcum)
      
     If lq_2 = 0 Then
          Rem MsgBox "No Existe archivo acumulado para calcular la ultima nomina", vbCritical + vbDefaultButton1, "Captura Nomina"
          Rem Exit Sub
          Else
          Get 10, rgtro, ArAcum
          
          vaca = ArAcum.Pvaca
          'If vaca < (empresa.sm * 15) Then
                'vaca = 0
                'Else
                'vaca = ArAcum.Pvaca - (empresa.sm * 15)
          'End If
          agu_i = ArAcum.Pagui
          'If agu_i < (empresa.sm * 30) Then
                'agu_i = 0
                'Else
                'agu_i = ArAcum.Pagui - (empresa.sm * 30)
                
          'End If
          pt_u = ArAcum.PPTU
          'If pt_u < (empresa.sm * 15) Then
                'pt_u = 0
                'Else
                'pt_u = ArAcum.PPTU - (empresa.sm * 15)
          'End If
          Tot_dias = ArAcum.Pdias
          Psub_Extra = ArAcum.DSubioAp + ArAcum.DSubNoap
          Sub_Aplic1 = ArAcum.DSubioAp
          Base_anual1 = ArAcum.Pnormal + ArAcum.Pextra + ArAcum.Potras + ArAcum.Pviaticos + vaca + agu_i + pt_u
          
          ImtoTo_otra = ArAcum.DImpto
          Imto_deotra = ArAcum.DImpret
          Crd_deotra = ArAcum.DCrApl
          Crpag_deotra = ArAcum.DCrPag
      End If
   Close 10
     Open "AcuNom2.dno" For Random As 10 Len = Len(ArAcum)
     lq_2 = LOF(10) / Len(ArAcum)
     Get 10, rgtro, ArAcum
     Tot_dias = Tot_dias + ArAcum.Pdias
     Close 10
     
End Sub
  Sub calc_anual(base, impto, psub)
  
    If psub <> 1 Then
    Stop
    End If
    Dim ISR_1 As Currency, SUB_1 As Currency, CRED_1 As Currency
    'calculo base, impto, psub
    ISR_1 = nom_com.ImpTot: SUB_1 = nom_com.subapl: CRED_1 = nom_com.CredNe
    Close 3: Close 4: Close 5
    Open (Trim(Dir_imptos) + "ISR177.03") For Random As #3 Len = Len(articulo)
    Dem = LOF(3) / Len(articulo)
    Open (Trim(Dir_imptos) + "SUB178.03") For Random As #4 Len = Len(subsidio)
    EM = LOF(4) / Len(subsidio)
    Open (Trim(Dir_imptos) + "CRE116.03") For Random As #5 Len = Len(credito)
    eem = LOF(5) / Len(credito)
    Rem  **** CALCULAR IMPUESTO ****
    
    baseor = base
    baseanual = 0
    
    detbase
    
    Rem If regtro = 587 Then Stop
    base = baseanual + Base_anual1
    
    For i = 1 To Dem: Get 3, i, articulo
     If base > (articulo.liminf) And base < (articulo.limsup) Then
           marginal = ((base - articulo.liminf) * (articulo.porcsl / 100))
           impto = marginal + articulo.cuotaf
           nom_com.ImpTot = impto - ArAcum.DImpto - ImtoTo_otra: Rem   *********************
           Imp_mag = (articulo.porcsl / 100)
           i = Dem
     End If
    Next i
'    Stop
    mientras = psub
GoTo SuBsidio_Salto
SuBsidio_Salto:
     subdio = ArAcum.DSubioAp + SUB_1
    psub = mientras
Rem ************************** ELIMINA CREDITO ANUAL *********************************
    'For i = 1 To eem: Get 5, i, credito
     'If base > (credito.crede) And base < credito.crea Then
         'creere = (credito.cresam)
         'nom_com.CreTot = creere - ArAcum.DCrApl - Crd_deotra
         Rem If nom_com.CreTot < 0 Then nom_com.CreTot = 0
         
     'End If
    'Next i
Rem *************************  ELIMINA CREDITO ANUAL *********************************
    
    creere = SUMA_CREDITO_MES + CREDITO_PROV
    
    Rem impto = impto - subdio - creere
    
    impto = impto - subdio
    Rem ***********************************************************************************************
    Rem SI EL  IMPUESTO ANUAL ES MAYOR AL SUBSIDIO ENTONCES SE CALCULA EL IMPUESTO DE LA ULTIMA NOMINA*
    Rem ***********************************************************************************************
    
    If impto > 0 Then
      Rem impto = impto - ArAcum.DImpret - ArAcum.DCrPag - Imto_deotra - Crpag_deotra
      
      impto = impto - ArAcum.DImpret - Imto_deotra + ArAcum.DCrApl
      Else
      impto = CRED_1
      Rem AQUI VA EL OTRO
    End If
    
    Rem If (impto < 0) And (ArAcum.DSubioAp > 1) Then impto = 0
    Rem impto = impto - ArAcum.DImpret + ArAcum.DCrPag - Imto_deotra + Crpag_deotra
    Rem If impto < 0 Then
        Rem If ArAcum.DCrApl = 0 Then
                Rem nom_com.CredNe = 0
                Rem Else
            Rem Stop
            Rem impto = CRED_1
            
     Rem End If
        Rem Else
        Rem nom_com.CredNe = 0
    Rem End If
    Put 14, regtro, nom_com
    Rem impto = impto - subdio
    base = baseor
    Close 10
'    Stop
End Sub
  
Sub calculo_compl(base, impto, psub)
    Close 3: Close 4: Close 5
    Open (Dir_imptos + "TABLA.ISR") For Random As #3 Len = Len(articulo)
    Dem = LOF(3) / Len(articulo)
    Open (Dir_imptos + "TABLA.SUB") For Random As #4 Len = Len(subsidio)
    EM = LOF(4) / Len(subsidio)
    Open (Dir_imptos + "TABLA.CRE") For Random As #5 Len = Len(credito)
    eem = LOF(5) / Len(credito)
    
    Rem  **** CALCULAR IMPUESTO ****
    For i = 1 To Dem: Get 3, i, articulo
     If base > (articulo.liminf) And base < (articulo.limsup) Then
           marginal = ((base - articulo.liminf) * (articulo.porcsl / 100))
           impto = marginal + articulo.cuotaf
           Imp_mag = (articulo.porcsl / 100)
           nom_com.ImpTot = impto: Rem **********************************
           i = Dem
     End If
    Next i
    For i = 1 To EM: Get 4, i, subsidio
     If base > (subsidio.liminfs) And base < (subsidio.limsups) Then
           marginal2 = ((base - subsidio.liminfs) * Imp_mag)
           subdio = (marginal2 * subsidio.porcsls / 100) + (subsidio.cuotafs)
           nom_com.subdio = subdio
           nom_com.PSubDi = psub
           subdio = (subdio * psub)
           nom_com.subapl = subdio: Rem ************************************
           nom_com.subNap = nom_com.subdio - nom_com.subapl: Rem ************
           i = EM
     End If
    Next i
    For i = 1 To eem: Get 5, i, credito
     If base > (credito.crede) And base < credito.crea Then
         creere = (credito.cresam)
         nom_com.CreTot = creere: Rem ****************************************
     End If
    Next i
    
    impto = impto - subdio - creere
    If impto > 0 Then
        impto = impto + creere
        Else
        If (impto < 0) And (DifImptos.CalcDoble = 0) Then impto = 0
    End If
    
    Rem impto = impto - subdio
 End Sub
Sub calculo(base, impto, psub)
    Close 3: Close 4: Close 5
    If Form8.Option3.Value = True Then ' Retencion Quincenal
        Close 3: Close 4: Close 5
        
        Open (Trim(Dir_imptos) + "Tab08Kin.ISR") For Random As #3 Len = Len(articulo)
            Dem = LOF(3) / Len(articulo)
        Open (Trim(Dir_imptos) + "Tab08Kin.SUB") For Random As #4 Len = Len(subsidio)
            EM = LOF(4) / Len(subsidio)
        
        For i = 1 To Dem
            Get 3, i, articulo
            If base > (articulo.liminf) And base < (articulo.limsup) Then
                marginal = ((base - articulo.liminf) * (articulo.porcsl / 100)) 'IMP.S/EXEC.
                Imp_mag = (articulo.porcsl / 100) '% APLIC.
                impto = marginal + articulo.cuotaf '1er impuesto
                nom_com.ImpTot = impto
                Exit For
            End If
        Next i
        
        For i = 1 To EM
            Get 4, i, subsidio
            If base > (subsidio.liminfs) And base < (subsidio.limsups) Then
                subdio = subsidio.cuotafs
                nom_com.subdio = subdio
                subdio = subdio
                nom_com.subapl = subdio 'subsidio causado
                nom_com.subNap = 0
                Exit For
            End If
        Next i
        
        impto = impto - subdio
        If impto < 0 Then
            impto = 0
        Else
            impto = impto
        End If
        nom_com.CredNe = 0
        Put 14, regtro, nom_com
    End If
     
    If Form8.Option4.Value = True Then 'Retencion mensual
        mesNomina = Trim(Left(Form8.Combo1.Text, 3))
        Aï¿½oNomina = Right(Trim(Form8.Label7.Caption), 4)
        Close 35
        Open CStr(Trim(Form1.Dir1)) + "\" + mesNomina + "1" + Aï¿½oNomina + ".NOM" For Random As 35 Len = Len(nomina)
        Get 35, regtro, nomina
        IngresosAnteriores = nomina.sueldo + nomina.hs_nor + nomina.hs_dbl + nomina.hs_tri + nomina.aguin + nomina.ptu + nomina.viaticos + nomina.pvac + nomina.otras '+ nomina.exentos
        ImpuestoAnteriorRetenido = nomina.ispt
        Close 35: Close 36
        Open CStr(Trim(Form1.Dir1)) + "\" + mesNomina + "1" + Aï¿½oNomina + ".cmp" For Random As 36 Len = Len(nom_com)
        Get 36, regtro, nom_com
        ImpuestoAnteriorTotal = nom_com.ImpTot
        subsidioCausado = nom_com.subapl
        Close 36: Close 3: Close 4: Close 5
        Open (Trim(Dir_imptos) + "Tab08Mes.ISR") For Random As #3 Len = Len(articulo)
            Dem = LOF(3) / Len(articulo)
        Open (Trim(Dir_imptos) + "Tab08Mes.SUB") For Random As #4 Len = Len(subsidio)
            EM = LOF(4) / Len(subsidio)
        
        baseFinal = base + IngresosAnteriores
        
        For i = 1 To Dem
            Get 3, i, articulo
            If baseFinal > (articulo.liminf) And baseFinal < (articulo.limsup) Then
                marginal = ((baseFinal - articulo.liminf) * (articulo.porcsl / 100)) 'IMP.S/EXEC.
                Imp_mag = (articulo.porcsl / 100) '% APLIC.
                impto = marginal + articulo.cuotaf '1er impuesto
                nom_com.ImpTot = impto - ImpuestoAnteriorTotal
                Exit For
            End If
        Next i
        
        For i = 1 To EM
            Get 4, i, subsidio
            If baseFinal > (subsidio.liminfs) And baseFinal < (subsidio.limsups) Then
                subdio = subsidio.cuotafs 'subsidio causado
                nom_com.subdio = subdio
                subdio = subdio
                nom_com.subapl = subdio - subsidioCausado
                nom_com.subNap = 0
                Exit For
            End If
        Next i
        
        impto = impto - subdio

        If impto < 0 Then
            nom_com.CredNe = impto 'subsidio pagado
        Else
            nom_com.CredNe = 0
        End If
        Put 14, regtro, nom_com
    End If


End Sub
Sub imss(integrado As Currency, seguro As Currency, diaseg As Currency)
    imss2 integrado, seguro, diaseg
End Sub

Sub imss2(integrado As Currency, seguro As Currency, diaseg As Currency)
    Dim Anual1 As Integer
        salint1 = 0: salint2 = 0
        enfymat = 0: otrascu = 0
        salint1 = integrado: salint2 = 0
        seguro = 0
        Anual1 = empresa.ao
        
        If Anual1 >= 2008 Then
                salint1 = 0: salint2 = 0
                enfymat = 0: otrascu = 0
                salint1 = integrado
                
                If integrado > (empresa.sm * 3) Then
                    
                    If integrado > (empresa.sm * 25) Then
                        salint1 = (empresa.sm * 25)
                    Else
                        salint1 = integrado
                    End If
                
                    enfymat = (salint1 - (empresa.sm * 3)) * (0.4 / 100): Rem EXCEDENTE
                End If
                
                enfymat = enfymat + (salint1 * ((0.25 + 0.375) / 100)): Rem PRESTACIONES EN ESPECIE Y DINERO
                
                If integrado > (empresa.sm * 25) Then
                    salint2 = (empresa.sm * 25)
                Else
                    salint2 = integrado
                End If
                
                If integrado > (empresa.sm * 1.0561 + 0.01) Then
                    otrascu = salint2 * ((0.625 + 1.125) / 100): Rem INVALIDEZ VIDA Y CESANTIA Y VEJEZ
                End If
                                
                seguro = diaseg * (enfymat + otrascu)
                
                If (p_vacacional <= 0 And nomina.aguin <= 0 And nomina.ptu <= 0) Then
                    Put #2, rgtro, personal 'Guarda el registro si se captura una nomina normal
                End If
    End If
End Sub
 Sub colocar(ancho2, valor$, us_o As String)
     ancho2 = 0
     ancho = Printer.TextWidth(valor$)
     ancho1 = Printer.TextWidth(us_o)
     ancho2 = ancho1 - ancho
     Rem Printer.CurrentX = Printer.currex + ancho2
 End Sub
Sub centrar(ancho2, micadena As String, anchototal As Long)
     ancho2 = 0
     ancho = Printer.TextWidth(micadena) / 2
     ancho1 = anchototal / 2
     ancho2 = ancho1 - ancho
End Sub

Sub factor(antig, facto) 'vacaciones 2023
      
      Select Case antig
        Case 1
            vac = 1.0493
        Case 2
            vac = 1.0507
        Case 3
            vac = 1.0521
        Case 4
            vac = 1.0534
        Case 5
            vac = 1.0548
        Case 6 To 10
            vac = 1.0562
        Case 11 To 15
            vac = 1.0575
        Case 16 To 20
            vac = 1.0589
        Case 21 To 25
            vac = 1.0603
        Case 26 To 30
            vac = 1.0616
        Case 31 To 35
            vac = 1.0769
        Case 36 To 40
            vac = 1.0923
        Case Else
            vac = 1.1077
      End Select
      facto = vac

End Sub
Sub calculo_compl2(base, impto, psub)
'   Stop
     Close 3: Close 4: Close 5
  If empresa.ao < 2008 Then
    Open (Dir_imptos + "TABLA.ISR") For Random As #3 Len = Len(articulo)
    Dem = LOF(3) / Len(articulo)
    Open (Dir_imptos + "TABLA.SUB") For Random As #4 Len = Len(subsidio)
    EM = LOF(4) / Len(subsidio)
    Open (Dir_imptos + "TABLA.CRE") For Random As #5 Len = Len(credito)
    eem = LOF(5) / Len(credito)
    
    Rem  **** CALCULAR IMPUESTO ****
    For i = 1 To Dem: Get 3, i, articulo
     If base > (articulo.liminf) And base < (articulo.limsup) Then
           marginal = ((base - articulo.liminf) * (articulo.porcsl / 100))
           impto = marginal + articulo.cuotaf
           Imp_mag = (articulo.porcsl / 100)
           nom_com.ImpTot = impto: Rem **********************************
           i = Dem
     End If
    Next i
    For i = 1 To EM: Get 4, i, subsidio
     If base > (subsidio.liminfs) And base < (subsidio.limsups) Then
           marginal2 = ((base - subsidio.liminfs) * Imp_mag)
           subdio = 0
           subdio = (marginal2 * subsidio.porcsls / 100) + (subsidio.cuotafs)
           nom_com.subdio = subdio
           nom_com.PSubDi = psub
           subdio = (subdio * psub)
           
           nom_com.subapl = subdio: Rem ************************************
           nom_com.subNap = nom_com.subdio - nom_com.subapl: Rem ************
           i = EM
     End If
    Next i
    
    For i = 1 To eem: Get 5, i, credito
     If base > (credito.crede) And base < credito.crea Then
         creere = (credito.cresam)
         nom_com.CreTot = creere: Rem ****************************************
     End If
    Next i
    
    impto = impto - subdio - creere
    If impto > 0 Then
        impto = impto + creere
        Else
        If (impto < 0) And (DifImptos.CalcDoble = 0) Then impto = 0
    End If
    Rem ********************************************************************************************
    Rem *********************************  Aqui es 2008 ********************************************
    Rem ********************************************************************************************
    Rem impto = impto - subdio
Else
     Close 3: Close 4: Close 5
        Open (Dir_imptos + "Tab08Mes.ISR") For Random As #3 Len = Len(articulo)
        Dem = LOF(3) / Len(articulo)
        Open (Dir_imptos + "Tab08Mes.SUB") For Random As #4 Len = Len(subsidio)
        EM = LOF(4) / Len(subsidio)
        
        For i = 1 To Dem: Get 3, i, articulo
        If base > (articulo.liminf) And base < (articulo.limsup) Then
           marginal = ((base - articulo.liminf) * (articulo.porcsl / 100))
           Imp_mag = (articulo.porcsl / 100)
           impto = marginal + articulo.cuotaf
           nom_com.ImpTot = impto
           Exit For
        End If
        Next i
        For i = 1 To EM: Get 4, i, subsidio
        If base > (subsidio.liminfs) And base < (subsidio.limsups) Then

           subdio = subsidio.cuotafs
           subdio = 0
           nom_com.subdio = subdio
           subdio = subdio
           nom_com.subapl = subdio
           nom_com.subNap = 0
           Exit For
        End If
        Next i
    impto = impto - subdio
    
    If impto < 0 Then
        nom_com.CredNe = impto
    Else
        nom_com.CredNe = 0
    End If
        Put 14, regtro, nom_com
    End If
  
  End Sub
  
Public Function CalcularAntiguedad(ByVal fechaAlta As String, Optional ByVal usarCaptura As Boolean = True) As Integer
On Error GoTo Error_Handler
    
    Dim dIngr As Integer, mIngr As Integer, yIngr As Integer
    Dim dCalc As Integer, mCalc As Integer, yCalc As Integer
    Dim antig As Integer
    
    ' Parsear fecha de ingreso (dd/mm/yyyy)
    dIngr = Val(Left$(fechaAlta, 2))
    mIngr = Val(Mid$(fechaAlta, 4, 2))
    yIngr = Val(Mid$(fechaAlta, 7, 4))
    
    If yIngr < 1900 Then
        CalcularAntiguedad = 1
        Exit Function
    End If
    
    ' Valores por defecto
    dCalc = 0
    mCalc = 0
    yCalc = empresa.ao
    
    'Consultar Form8 solamente cuando corresponda
    If usarCaptura Then
        On Error Resume Next
        If Form8.Combo1.ListIndex >= 0 Then
            mCalc = Form8.Combo1.ListIndex + 1
            If Form8.Option3.Value = True Then
                dCalc = 15
            Else
                dCalc = 30
            End If
        End If
        On Error GoTo Error_Handler
    End If
    
    ' Si no esta cargada la pantalla o no hay seleccion valida, tomar fecha de la PC
    If mCalc <= 0 Or dCalc <= 0 Then
        dCalc = Day(Date)
        mCalc = Month(Date)
    End If
    
    If yCalc < 1900 Then yCalc = Year(Date)
    
    ' Calculo de anos por calendario
    antig = yCalc - yIngr
    
    ' Ajustar (restar 1 ano) si no ha llegado su dia de aniversario en este ano de nomina (anos de aniversario reales)
    If mCalc < mIngr Then
        antig = antig - 1
    ElseIf mCalc = mIngr And dCalc < dIngr Then
        antig = antig - 1
    End If
    
    ' Sumar 1 ano a los anos completos de aniversario reales
    antig = antig + 1
    
    ' Regla de minimo 1 ano (para evitar anos negativos por entradas invalidas)
    If antig < 1 Then antig = 1
        CalcularAntiguedad = antig
    If Not usarCaptura Then Exit Function
On Error Resume Next
    Dim fNum As Integer
    
    fNum = FreeFile
    Open "c:\Users\david.albino\Desktop\debug_antiguedad.txt" For Append As fNum
    Print #fNum, "FechaAlta=" & fechaAlta & " dCalc=" & dCalc & " mCalc=" & mCalc & " yCalc=" & yCalc & " antig=" & antig
    Close fNum
    On Error GoTo Error_Handler
    
    Exit Function

Error_Handler:
    ' En caso de cualquier error imprevisto, regresar calculo basico por ano
    Dim yea As Integer
    yea = Val(Mid$(fechaAlta, 7, 4))
    If yea > 0 Then
        antig = yCalc - yea
        If antig < 1 Then antig = 1
        CalcularAntiguedad = antig
    Else
        CalcularAntiguedad = 1
    End If
End Function

Public Function EsNombreNominaNormal(ByVal nombreArchivo As String) As Boolean

    Dim nombre As String
    Dim posicion As Long

    EsNombreNominaNormal = False
    nombre = UCase$(Trim$(nombreArchivo))

    'Obtener solamente el nombre del archivo
    posicion = InStrRev(nombre, "\")

    If posicion > 0 Then
        nombre = Mid$(nombre, posicion + 1)
    End If

    'Formato: MES + QUINCENA + ANIO + .NOM
    If Len(nombre) <> 12 Then Exit Function
    If Right$(nombre, 4) <> ".NOM" Then Exit Function

    Select Case Left$(nombre, 3)
        Case "ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"
        Case Else
            Exit Function
    End Select

    'Primera o segunda quincena
    If Mid$(nombre, 4, 1) <> "1" And Mid$(nombre, 4, 1) <> "2" Then
        Exit Function
    End If

    'Validar los cuatro digitos del ejercicio
    If Not (Mid$(nombre, 5, 4) Like "####") Then
        Exit Function
    End If

    EsNombreNominaNormal = True

End Function

Private Function RutaControlNomina(ByVal rutaNomina As String) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    RutaControlNomina = fso.BuildPath(fso.GetParentFolderName(rutaNomina), "FeCoNom.dno")
End Function

Private Function BuscarControlNomina(ByVal canal As Integer, ByVal nombre As String, ByRef datos As ControlFechaNomina) As Integer
    Dim i As Long
    Dim total As Long
    Dim encontrado As Long

    BuscarControlNomina = -1

    If LOF(canal) Mod Len(datos) <> 0 Then Exit Function

    total = LOF(canal) \ Len(datos)

    For i = 1 To total
        Get #canal, i, datos
        If datos.Version <> 1 And datos.Version <> 2 Then
            Exit Function
        End If
        If StrComp(Trim$(datos.Archivo), nombre, vbTextCompare) = 0 Then
            If datos.Tipo <> 0 And datos.Tipo <> 1 Then Exit Function
            If datos.Creacion <= 0 Then Exit Function
            If datos.FechaLimite <= datos.Creacion Then Exit Function

            'Conservar la ultima generacion registrada
            encontrado = i
        End If
    Next i

    If encontrado = 0 Then
        BuscarControlNomina = 0
    Else
        Get #canal, encontrado, datos
        BuscarControlNomina = 1
    End If
End Function

Public Function LeerControlNomina(ByVal rutaNomina As String, ByRef datos As ControlFechaNomina) As Integer

    Dim fso As Object
    Dim rutaControl As String
    Dim canal As Integer
    Dim abierto As Boolean

    On Error GoTo ErrorControl

    LeerControlNomina = -1
    Set fso = CreateObject("Scripting.FileSystemObject")
    rutaControl = RutaControlNomina(rutaNomina)

    If Not fso.FileExists(rutaControl) Then
        LeerControlNomina = 0
        Exit Function
    End If

    canal = FreeFile
    Open rutaControl For Random Access Read As #canal Len = Len(datos)
    abierto = True
    LeerControlNomina = BuscarControlNomina(canal, fso.GetFileName(rutaNomina), datos)
    
    'Actualizar plazo de normales anteriores en memoria
    If LeerControlNomina = 1 Then
        If datos.Version = 1 And datos.Tipo = 0 Then
            If EsNombreNominaNormal(datos.Archivo) Then
                datos.FechaLimite = DateAdd("d", 15, datos.Creacion)
            End If
        End If
    End If
    
    Close #canal

    Exit Function

ErrorControl:
    On Error Resume Next
    If abierto Then Close #canal
    LeerControlNomina = -1
End Function

Public Function RegistrarNuevaNomina(ByVal rutaNomina As String, ByRef datos As ControlFechaNomina, ByRef detalleError As String) As Boolean

    Dim fso As Object
    Dim rutaControl As String
    Dim canal As Integer
    Dim abierto As Boolean
    Dim existente As ControlFechaNomina
    Dim resultado As Integer

    On Error GoTo ErrorControl

    RegistrarNuevaNomina = False
    detalleError = ""

    Set fso = CreateObject("Scripting.FileSystemObject")

    'Proteger nominas existentes
    If fso.FileExists(rutaNomina) Then

        detalleError = "El archivo de nomina ya existe."
        Exit Function
    End If

    rutaControl = RutaControlNomina(rutaNomina)
    canal = FreeFile

    Open rutaControl For Random Access Read Write Lock Read Write As #canal Len = Len(datos)
    
    abierto = True
    resultado = BuscarControlNomina(canal, fso.GetFileName(rutaNomina), existente)

    'Rechazar solamente controles invalidos
    If resultado = -1 Then
        detalleError = "El archivo FeCoNom.dno contiene registros invalidos."
        GoTo Salida
    End If

    If fso.FileExists(rutaNomina) Then
        detalleError = "El archivo de nomina ya existe."
        GoTo Salida
    End If

    'Registrar una nueva generacion
    datos.Version = 2
    datos.Archivo = UCase$(fso.GetFileName(rutaNomina))
    datos.Creacion = Now

    If EsNombreNominaNormal(datos.Archivo) Then
        If datos.Tipo <> 0 Then
            detalleError = "El nombre corresponde a una nomina normal."
            GoTo Salida
        End If

        'Nomina normal: 15 dias naturales
        datos.FechaLimite = DateAdd("d", 15, datos.Creacion)
    Else
        If datos.Tipo <> 1 Then
            detalleError = "El nombre corresponde a una nomina especial."
            GoTo Salida
        End If

        'Nomina especial: un anio calendario
        datos.FechaLimite = DateAdd("yyyy", 1, datos.Creacion)
    End If

    'Agregar registro sin eliminar los anteriores
    Put #canal, (LOF(canal) \ Len(datos)) + 1, datos

    Close #canal
    abierto = False
    
    RegistrarNuevaNomina = True
    Exit Function

Salida:
    If abierto Then Close #canal
    Exit Function

ErrorControl:
    detalleError = "Error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If abierto Then Close #canal
    RegistrarNuevaNomina = False
End Function

Public Function NominaPuedeModificarse(ByVal rutaNomina As String) As Boolean

    Dim datos As ControlFechaNomina
    Dim fechaActual As Date
    Dim fso As Object
    Dim esNormal As Boolean

    On Error GoTo Salida

    NominaPuedeModificarse = False

    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FileExists(rutaNomina) Then Exit Function

    'Las nominas sin registro son historicas
    If LeerControlNomina(rutaNomina, datos) <> 1 Then
        Exit Function
    End If

    esNormal = EsNombreNominaNormal(rutaNomina)

    If esNormal Then
        'Validar tipo registrado
        If datos.Tipo <> 0 Then Exit Function

        'Normales registradas con ambas versiones
        If datos.Version <> 1 And datos.Version <> 2 Then
            Exit Function
        End If
    Else
        'Validar tipo registrado
        If datos.Tipo <> 1 Then Exit Function

        'Especiales anteriores: solo consulta
        If datos.Version <> 2 Then Exit Function
    End If

    'Conservar proteccion del ejercicio fiscal
    If datos.anio <> empresa.ao Then Exit Function
    fechaActual = Now
    If fechaActual < datos.Creacion Then Exit Function
    If fechaActual > datos.FechaLimite Then Exit Function
    NominaPuedeModificarse = True
Salida:

End Function

Public Function AbrirLecturaLocal(ByVal Archivo As String, ByVal tamRegistro As Long) As Integer

    Dim canal As Integer
    Dim numeroError As Long
    Dim descripcionError As String

    On Error GoTo ErrorLectura

    AbrirLecturaLocal = 0

    If Dir$(Archivo) = "" Then Exit Function

    canal = FreeFile

    Open Archivo For Random Access Read As #canal Len = tamRegistro
    If LOF(canal) Mod tamRegistro <> 0 Then
        Err.Raise vbObjectError + 801, , "Archivo incompleto: " & Archivo
    End If
    AbrirLecturaLocal = canal
    Exit Function

ErrorLectura:
    numeroError = Err.Number
    descripcionError = Err.Description
    On Error Resume Next
    If canal > 0 Then Close #canal
    On Error GoTo 0
    Err.Raise numeroError, "AbrirLecturaLocal", descripcionError
End Function

Public Function CantidadRegistrosLocal(ByVal Archivo As String, ByVal tamRegistro As Long) As Long

    CantidadRegistrosLocal = 0
    
    If Dir$(Archivo) = "" Then Exit Function
    If FileLen(Archivo) Mod tamRegistro <> 0 Then
        Err.Raise vbObjectError + 802, , "Archivo incompleto: " & Archivo
    End If
    CantidadRegistrosLocal = FileLen(Archivo) \ tamRegistro
End Function

Public Function SincronizarPersonalSIA() As Boolean
    Static sincronizando As Boolean

    Dim nuevos As Long
    Dim completados As Long
    Dim omitidos As Long

    Dim empresaSAT As String
    Dim descripcionError As String
    Dim mensaje As String

    Dim personalAnterior As per
    Dim otrosAnteriores As OtrasCh
    Dim cfdiAnterior As EMP_1

    SincronizarPersonalSIA = False

    If sincronizando Then Exit Function

    empresaSAT = EmpresaSIA(emp)

    If empresaSAT = "" Then Exit Function
    If Not RutaSincronizacionValida() Then
        MsgBox "El directorio actual no corresponde a la empresa seleccionada.", vbExclamation, "Sincronizar SIA"
        Exit Function
    End If

    On Error GoTo ErrorSIA

    sincronizando = True

    'Conservar estructuras globales
    LSet personalAnterior = personal
    LSet otrosAnteriores = Otros_Rgtros
    LSet cfdiAnterior = Empleado_1

    Screen.MousePointer = vbHourglass

    If Not Form1.ConectarBaseDatos() Then
        Err.Raise vbObjectError + 820, , "No fue posible conectar con SIA."
    End If

    'Importar personal y datos complementarios
    ImportarPersonalDesdeSQL empresaSAT, nuevos, completados, omitidos
    SincronizarPersonalSIA = True
    mensaje = "Sincronizacion completada." & vbCrLf & vbCrLf & "Empleados nuevos: " & CStr(nuevos) & vbCrLf & "Registros completados: " & CStr(completados) & vbCrLf & "Registros omitidos: " & CStr(omitidos)
    GoTo Salida

ErrorSIA:
    descripcionError = Err.Description

Salida:
    On Error Resume Next

    LSet personal = personalAnterior
    LSet Otros_Rgtros = otrosAnteriores
    LSet Empleado_1 = cfdiAnterior

    'Cerrar la conexion una vez terminada la consulta.
    If con.State <> adStateClosed Then
        con.Close
    End If
    
    Screen.MousePointer = vbDefault
    sincronizando = False

    On Error GoTo 0

    If descripcionError <> "" Then
        MsgBox "No fue posible completar la sincronizacion." & vbCrLf & descripcionError, vbExclamation, "SIA"
    ElseIf SincronizarPersonalSIA Then
        MsgBox mensaje, vbInformation, "SIA"
    End If
End Function
Public Function RegistroCoincideSIA(ByVal id As Long, ByVal RFC As String, ByVal curp As String) As Boolean
    Dim fp As Integer
    Dim fo As Integer

    Dim p As per
    Dim o As OtrasCh

    On Error GoTo Salida

    RegistroCoincideSIA = False

    If id < 1 Then Exit Function

    fp = AbrirLecturaLocal("personal.dno", Len(p))

    If fp = 0 Then GoTo Salida
    If id > LOF(fp) \ Len(p) Then GoTo Salida

    Get #fp, id, p
    fo = AbrirLecturaLocal("PerOtre.dno", Len(o))

    If fo > 0 Then
        If id <= LOF(fo) \ Len(o) Then
            Get #fo, id, o
        End If
    End If

    RegistroCoincideSIA = IdentidadPersonalCoincide(p.RFC, o.curp, RFC, curp)

Salida:
    On Error Resume Next

    If fp > 0 Then Close #fp
    If fo > 0 Then Close #fo

End Function

Public Function RutaSincronizacionValida() As Boolean

    Dim fso As Object
    Dim rutaActual As String
    Dim rutaSeleccionada As String
    Dim datosEmpresa As empre
    Dim canal As Integer
    Dim registros As Long

    On Error GoTo Salida

    RutaSincronizacionValida = False

    If EmpresaSIA(emp) = "" Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")

    rutaActual = fso.GetAbsolutePathName(CurDir$)
    rutaSeleccionada = fso.GetAbsolutePathName(Form1.Dir1.Path)

    If StrComp(rutaActual, rutaSeleccionada, vbTextCompare) <> 0 Then
        Exit Function
    End If

    canal = AbrirLecturaLocal("empresa.dno", Len(datosEmpresa))

    If canal = 0 Then Exit Function

    registros = LOF(canal) \ Len(datosEmpresa)

    If registros = 0 Then GoTo Salida

    Get #canal, registros, datosEmpresa

    'La razon social del archivo debe coincidir exactamente con la empresa activa.
    If StrComp(RTrim$(datosEmpresa.name), RTrim$(emp), vbBinaryCompare) <> 0 Then
        GoTo Salida
    End If
    
    'Comprobar autorizacion de la empresa del directorio
    If Not EmpresaAutorizadaSIA(datosEmpresa.name) Then
        GoTo Salida
    End If
    
    'Comprobar que ambas razones sociales correspondan a la misma clave SQL autorizada.
    If EmpresaSIA(datosEmpresa.name) <> EmpresaSIA(emp) Then
        GoTo Salida
    End If
    RutaSincronizacionValida = True

Salida:
    On Error Resume Next
    If canal > 0 Then Close #canal
End Function

Public Function ImporteVisor(ByVal valor As String) As Currency

    ImporteVisor = 0

    If Trim$(valor) = "" Then Exit Function

    If Not IsNumeric(valor) Then

        Err.Raise vbObjectError + 900, , _
                  "Importe invalido en la nomina consultada."

    End If

    ImporteVisor = CCur(valor)

End Function


Public Function ExisteCMPVisor(ByVal id As Long) As Boolean

    ExisteCMPVisor = False

    If Not VisorTieneCMP Then Exit Function
    If id < 1 Then Exit Function

    ExisteCMPVisor = (id <= LOF(14) \ Len(nom_com))

End Function


Public Sub ExigirRegistroSalida( _
    ByVal canal As Integer, _
    ByVal id As Long, _
    ByVal ancho As Long, _
    ByVal Archivo As String)

    If id < 1 Or id > LOF(canal) \ ancho Then

        Err.Raise vbObjectError + 901, , _
                  "Falta el registro " & id & " en " & Archivo

    End If

End Sub

Public Function FechaSalidaValida(ByVal texto As String, ByRef resultado As Date) As Boolean

    On Error GoTo Salida
    FechaSalidaValida = False
    texto = Trim$(texto)

    If Not (texto Like "##/##/####") Then Exit Function
    resultado = DateSerial(CInt(Right$(texto, 4)), CInt(Mid$(texto, 4, 2)), CInt(Left$(texto, 2)))

    If Format$(resultado, "dd\/mm\/yyyy") <> texto Then
        Exit Function
    End If
    
    FechaSalidaValida = True

Salida:

End Function

Public Function TextoFicha(ByVal valor As String) As String
    TextoFicha = Trim$(Replace(valor, vbNullChar, ""))
End Function

Public Function CampoNumericoFicha(ByVal campo As Integer) As Boolean
    Select Case campo
        Case 9, 10, 11, 13, 14, 16
            CampoNumericoFicha = True
    End Select
End Function

Public Function EntradaFichaValida(ByVal valor As String, ByVal campo As Integer) As Boolean

    Dim i As Long
    Dim caracter As String
    Dim puntos As Integer

    EntradaFichaValida = False

    For i = 1 To Len(valor)
        caracter = Mid$(valor, i, 1)
        Select Case campo
            Case 1, 2
                'Fechas: dd/mm/aaaa
                If i > 10 Then Exit Function
                Select Case i
                    Case 3, 6
                        If caracter <> "/" Then Exit Function
                    Case Else
                        If Not (caracter Like "#") Then Exit Function
                End Select

            Case 3
                'RFC
                If InStr(1, "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789" & "Ñ&", UCase$(caracter)) = 0 Then Exit Function

            Case 4
                'CURP
                If InStr(1, "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789Ñ", UCase$(caracter)) = 0 Then Exit Function

            Case 5, 6, 7
                'Nombre y apellidos
                If InStr(1, "ABCDEFGHIJKLMNOPQRSTUVWXYZÁÉÍÓÚÜÑ '-", UCase$(caracter)) = 0 Then Exit Function

            Case 8, 13, 14, 16
                'Campos numericos enteros
                If Not (caracter Like "#") Then Exit Function

            Case 9, 10, 11
                'Importes con un solo punto decimal
                If caracter = "." Then
                    puntos = puntos + 1
                    If puntos > 1 Then Exit Function
                Else
                    If Not (caracter Like "#") Then Exit Function
                End If
        End Select
    Next i
    EntradaFichaValida = True
End Function

Public Function FechaPersonalCorrecta(ByVal valor As String) As Boolean

    Dim fecha As Date
    Dim dia As Integer
    Dim Mes As Integer
    Dim anio As Integer

    On Error GoTo Salida

    FechaPersonalCorrecta = False

    valor = TextoFicha(valor)

    'Permitir fechas vacias
    If valor = "" Then
        FechaPersonalCorrecta = True
        Exit Function
    End If

    If Not (valor Like "##/##/####") Then Exit Function

    dia = CInt(Left$(valor, 2))
    Mes = CInt(Mid$(valor, 4, 2))
    anio = CInt(Right$(valor, 4))

    If anio < 100 Then Exit Function

    fecha = DateSerial(anio, Mes, dia)

    FechaPersonalCorrecta = (Day(fecha) = dia And Month(fecha) = Mes And Year(fecha) = anio)
Salida:

End Function

Public Sub FiltrarTeclaFicha(ByVal caja As TextBox, ByRef KeyAscii As Integer, ByVal campo As Integer)
    Dim propuesta As String

    'Permitir Enter, Escape, Backspace y atajos
    If KeyAscii < 32 Then Exit Sub

    propuesta = Left$(caja.Text, caja.SelStart) & Chr$(KeyAscii) & Mid$(caja.Text, caja.SelStart + caja.SelLength + 1)

    If Not EntradaFichaValida(propuesta, campo) Then
        KeyAscii = 0
    End If
End Sub

Public Function NumeroFicha(ByVal valor As String, ByVal campo As Integer) As Currency

    Dim numero As Currency

    valor = Trim$(valor)
    
    'Permitir campos numericos vacios
    If valor = "" Then
        NumeroFicha = 0
        Exit Function
    End If
    
    'Un punto sin cantidad no es un numero valido
    If valor = "." Then
        Err.Raise vbObjectError + 950, , "El valor numerico no es valido."
    End If

    If Not EntradaFichaValida(valor, campo) Then
        Err.Raise vbObjectError + 951, , "El valor numerico no es valido."
    End If

    If InStr(valor, ".") > 0 Then
        If Len(valor) - InStr(valor, ".") > 4 Then
            Err.Raise vbObjectError + 952, , "Se permiten hasta cuatro decimales."
        End If
    End If

    numero = CCur(Val(valor))

    Select Case campo
        Case 13
            If numero > 32767 Then
                Err.Raise vbObjectError + 953, , "El numero de obra no es valido."
            End If
        Case 14
            If numero > 100 Then
                Err.Raise vbObjectError + 954, , "El porcentaje no puede superar 100."
            End If
    End Select
    NumeroFicha = numero
End Function

Private Function ValorCampoFicha(ByVal campo As Integer, ByRef p As per, ByRef o As OtrasCh, ByRef m As ob) As String
    Select Case campo
        Case 1
            ValorCampoFicha = TextoFicha(p.fal)
        Case 2
            ValorCampoFicha = TextoFicha(p.fab)
        Case 3
            ValorCampoFicha = TextoFicha(p.RFC)
        Case 4
            ValorCampoFicha = TextoFicha(o.curp)
        Case 5
            ValorCampoFicha = TextoFicha(p.nom)
        Case 6
            ValorCampoFicha = TextoFicha(p.ape1)
        Case 7
            ValorCampoFicha = TextoFicha(p.ape2)
        Case 8
            ValorCampoFicha = Replace(TextoFicha(p.imss), "-", "")
        Case 9
            ValorCampoFicha = CStr(p.ingr)
        Case 10
            ValorCampoFicha = CStr(p.viat)
        Case 11
            ValorCampoFicha = CStr(p.otras)
        Case 13
            ValorCampoFicha = CStr(m.O_1)
        Case 14
            ValorCampoFicha = CStr(m.por_1)
    End Select
End Function

Public Sub GuardarCamposPersonal(ByVal id As Long, ByRef originales() As String, ByRef nuevos() As String, ByRef cambios() As Boolean, ByVal nombreEsperado As String, Optional ByVal recalcularSDI As Boolean = False)

    Dim fp As Integer
    Dim fo As Integer
    Dim fm As Integer

    Dim p As per
    Dim o As OtrasCh
    Dim m As ob

    Dim pRevision As per
    Dim oRevision As OtrasCh

    Dim editarPersonal As Boolean
    Dim editarOtros As Boolean
    Dim editarMaestro As Boolean

    Dim bloqueoP As Boolean
    Dim bloqueoO As Boolean
    Dim bloqueoM As Boolean
    Dim bloqueoMaestroCompleto As Boolean
    Dim totalMaestro As Long
    
    Dim totalPersonal As Long
    Dim registro As Long
    Dim i As Integer

    Dim nombreActual As String
    Dim valor As String
    Dim etapa As String

    Dim numeroError As Long
    Dim descripcionError As String
    
    Dim actualizarSDI As Boolean

    On Error GoTo ErrorGuardar

    If id < 1 Then
        Err.Raise vbObjectError + 960, , "El identificador no es valido."
    End If

    'Determinar exclusivamente los archivos modificados
    For i = 1 To 14
        If cambios(i) Then
            Select Case i
                Case 1, 2, 3, 5, 6, 7, 8, 9, 10, 11
                    editarPersonal = True
                Case 4
                    editarOtros = True
                Case 13, 14
                    editarMaestro = True
                Case Else
                    Err.Raise vbObjectError + 961, , "El campo no permite modificaciones."
            End Select
        End If
    Next i

    If Not editarPersonal And Not editarOtros And Not editarMaestro Then Exit Sub
    
    actualizarSDI = False

    If recalcularSDI Then
        actualizarSDI = (cambios(1) Or cambios(9) Or cambios(10) Or cambios(11))
    End If

    'Validar exclusivamente los campos modificados
    etapa = "Validacion de campos"

    For i = 1 To 14
        If cambios(i) Then
            nuevos(i) = TextoFicha(nuevos(i))
            If Not EntradaFichaValida(nuevos(i), i) Then
                Err.Raise vbObjectError + 962, , "Caracteres invalidos en el campo " & i
            End If
            Select Case i
                Case 1, 2
                    If Not FechaPersonalCorrecta(nuevos(i)) Then
                        If i = 1 Then
                            Err.Raise vbObjectError + 963, , "La fecha de alta no es valida."
                        Else
                            Err.Raise vbObjectError + 964, , "La fecha de baja no es valida."
                        End If
                    End If
                Case 9, 10, 11, 13, 14
                    Call NumeroFicha(nuevos(i), i)
                Case 3, 4, 5, 6, 7
                    nuevos(i) = UCase$(nuevos(i))
            End Select
        End If
    Next i

    'Abrir el registro principal
    etapa = "personal.dno"
    totalPersonal = CantidadRegistrosLocal("personal.dno", Len(p))
    
    If id > totalPersonal Then
        Err.Raise vbObjectError + 965, , "El empleado no existe en el archivo de personal."
    End If

    fp = FreeFile

    If editarPersonal Then
        Open "personal.dno" For Random Access Read Write Shared As #fp Len = Len(p)
    Else
        Open "personal.dno" For Random Access Read Shared As #fp Len = Len(p)
    End If

    'Bloquear solo el registro seleccionado
    'Si cambia RFC, proteger tambien la revision de duplicados
    If cambios(3) Then
        Lock #fp
    Else
        Lock #fp, id
    End If

    bloqueoP = True

    If LOF(fp) Mod Len(p) <> 0 Or id > LOF(fp) \ Len(p) Then
        Err.Raise vbObjectError + 966, , "El archivo de personal ha cambiado."
    End If

    totalPersonal = LOF(fp) \ Len(p)

    Get #fp, id, p

    'Comprobar la identidad del empleado
    nombreActual = Trim$(TextoFicha(p.ape1) & " " & TextoFicha(p.ape2) & " " & TextoFicha(p.nom))

    If StrComp(nombreActual, nombreEsperado, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 967, , "El empleado ya no coincide con el registro cargado."
    End If

        'Abrir PerOtre solamente si cambia CURP
    If editarOtros Then

        etapa = "PerOtre.dno"

        'Validar estructura del archivo existente
        Call CantidadRegistrosLocal("PerOtre.dno", Len(o))

        fo = FreeFile

        Open "PerOtre.dno" For Random Access Read Write Shared As #fo Len = Len(o)

        Lock #fo

        bloqueoO = True

        If LOF(fo) Mod Len(o) <> 0 Then
            Err.Raise vbObjectError + 969, , "El archivo complementario contiene registros incompletos."
        End If

        If id <= LOF(fo) \ Len(o) Then
            'Recuperar informacion complementaria existente
            Get #fo, id, o
        Else
            'Comprobar que originalmente no existia CURP
            If TextoFicha(originales(4)) <> "" Then
                Err.Raise vbObjectError + 968, , "El registro complementario original ya no esta disponible."
            End If
            'La estructura local o permanece vacia. Se guardara posteriormente en el ID correspondiente.
        End If
    End If

       'Abrir maestro solamente si cambia obra o porcentaje
    If editarMaestro Then
        etapa = "maestro.dno"
        
        'Validar estructura del archivo existente
        totalMaestro = CantidadRegistrosLocal("maestro.dno", Len(m))

        fm = FreeFile

        Open "maestro.dno" For Random Access Read Write Shared As #fm Len = Len(m)

        totalMaestro = LOF(fm) \ Len(m)

        If id <= totalMaestro Then
            'Bloquear solamente el registro existente
            Lock #fm, id
        Else
            'Proteger el archivo durante su ampliacion
            Lock #fm

            bloqueoMaestroCompleto = True
        End If

        bloqueoM = True

        If LOF(fm) Mod Len(m) <> 0 Then
            Err.Raise vbObjectError + 971, , "El archivo maestro contiene registros incompletos."
        End If

        totalMaestro = LOF(fm) \ Len(m)

        If id <= totalMaestro Then
            'Recuperar la distribucion existente
            Get #fm, id, m
        Else
            If Not bloqueoMaestroCompleto Then
                Err.Raise vbObjectError + 970, , "El archivo maestro ha cambiado. Intente nuevamente."
            End If

            'Comprobar que originalmente no existia distribucion
            If Not ValoresFichaIguales(originales(13), "0", 13) Or Not ValoresFichaIguales(originales(14), "0", 14) Then
                Err.Raise vbObjectError + 971, , "La distribucion original ya no esta disponible."
            End If
            'La estructura local m permanece vacia. Se guardara posteriormente en el ID correspondiente.
        End If
    End If

    'Comprobar que los campos modificados no cambiaron desde que se recupero la ficha
    etapa = "Verificacion del registro original"
    
    For i = 1 To 14
        If cambios(i) Then
            valor = ValorCampoFicha(i, p, o, m)
            If Not ValoresFichaIguales(originales(i), valor, i) Then
                Err.Raise vbObjectError + 972, , "El registro fue actualizado por otro proceso. Vuelva a cargar el empleado."
            End If
        End If
    Next i
    
    If actualizarSDI Then
        If Not ValoresFichaIguales(originales(1), CStr(p.fal), 1) Or Not ValoresFichaIguales(originales(9), CStr(p.ingr), 9) Or Not ValoresFichaIguales(originales(10), CStr(p.viat), 10) Or _
           Not ValoresFichaIguales(originales(11), CStr(p.otras), 11) Or CCur(originales(12)) <> p.integrado Then
            Err.Raise vbObjectError + 972, , "Los datos salariales fueron actualizados por otro proceso. Vuelva a cargar el empleado."
        End If
    End If

    'Verificar RFC solo cuando se modifica
    If cambios(3) And nuevos(3) <> "" Then

        etapa = "Validacion de RFC"

        For registro = 1 To totalPersonal
            If registro <> id Then
                Get #fp, registro, pRevision
                If StrComp(TextoFicha(pRevision.RFC), nuevos(3), vbTextCompare) = 0 Then
                    Err.Raise vbObjectError + 973, , "El RFC pertenece a otro empleado."
                End If
            End If
        Next registro
    End If

    'Verificar CURP solo cuando se modifica
    If cambios(4) And nuevos(4) <> "" Then
        etapa = "Validacion de CURP"
        For registro = 1 To LOF(fo) \ Len(oRevision)
            If registro <> id Then
                Get #fo, registro, oRevision
                If StrComp(TextoFicha(oRevision.curp), nuevos(4), vbTextCompare) = 0 Then
                    Err.Raise vbObjectError + 974, , "La CURP pertenece a otro empleado."
                End If
            End If
        Next registro
    End If

    'Asignar UNICAMENTE los campos modificados
    etapa = "Preparacion de cambios"
    
    For i = 1 To 14
        If cambios(i) Then
            valor = nuevos(i)
            Select Case i
                Case 1
                    If Len(valor) > Len(p.fal) Then GoTo LongitudError
                    p.fal = valor
                Case 2
                    If Len(valor) > Len(p.fab) Then GoTo LongitudError
                    p.fab = valor
                Case 3
                    If Len(valor) > Len(p.RFC) Then GoTo LongitudError
                    p.RFC = valor
                Case 4
                    If Len(valor) > Len(o.curp) Then GoTo LongitudError
                    o.curp = valor
                Case 5
                    If Len(valor) > Len(p.nom) Then GoTo LongitudError
                    p.nom = valor
                Case 6
                    If Len(valor) > Len(p.ape1) Then GoTo LongitudError
                    p.ape1 = valor
                Case 7
                    If Len(valor) > Len(p.ape2) Then GoTo LongitudError
                    p.ape2 = valor
                Case 8
                    If Len(valor) > Len(p.imss) Then GoTo LongitudError
                    p.imss = valor
                Case 9
                    p.ingr = NumeroFicha(valor, i)
                Case 10
                    p.viat = NumeroFicha(valor, i)
                Case 11
                    p.otras = NumeroFicha(valor, i)
                Case 13
                    m.O_1 = CInt(NumeroFicha(valor, i))
                Case 14
                    m.por_1 = CInt(NumeroFicha(valor, i))
            End Select
        End If
    Next i

    'Actualizar SDI con los importes definitivos
    If actualizarSDI Then
        etapa = "Calculo de salario diario integrado"
        p.integrado = CalcularSDIPersonal(TextoFicha(p.fal), p.ingr, p.viat, p.otras)
        nuevos(12) = CStr(p.integrado)
    End If
    
    'Guardar exclusivamente los archivos modificados
    If editarPersonal Then
        etapa = "Escritura de personal.dno"
        Put #fp, id, p
    End If

    If editarOtros Then
        etapa = "Escritura de PerOtre.dno"
        Put #fo, id, o
    End If
    If editarMaestro Then
        etapa = "Escritura de maestro.dno"
        Put #fm, id, m
    End If
    
    For i = 1 To 14
        If cambios(i) Then
            nuevos(i) = ValorCampoFicha(i, p, o, m)
        End If
    Next i
    GoTo Salida

LongitudError:
    Err.Raise vbObjectError + 975, , "El dato supera la longitud permitida en el campo " & i

ErrorGuardar:
    numeroError = Err.Number
    descripcionError = Err.Description

Salida:
    On Error Resume Next
        If bloqueoM Then
        If bloqueoMaestroCompleto Then
            Unlock #fm
        Else
            Unlock #fm, id
        End If
    End If
    
    If bloqueoO Then Unlock #fo

    If bloqueoP Then
        If cambios(3) Then
            Unlock #fp
        Else
            Unlock #fp, id
        End If
    End If

    If fm > 0 Then Close #fm
    If fo > 0 Then Close #fo
    If fp > 0 Then Close #fp

    On Error GoTo 0

    If numeroError <> 0 Then
        Err.Raise numeroError, "GuardarCamposPersonal", descripcionError & vbCrLf & "Operacion: " & etapa & vbCrLf & "Registro: " & id & vbCrLf & "Error: " & numeroError
    End If
End Sub

Private Function ValoresFichaIguales(ByVal anterior As String, ByVal actual As String, ByVal campo As Integer) As Boolean

    anterior = TextoFicha(anterior)
    actual = TextoFicha(actual)
    If CampoNumericoFicha(campo) Then
        If IsNumeric(anterior) And IsNumeric(actual) Then
            ValoresFichaIguales = (CCur(anterior) = CCur(actual))
            Exit Function
        End If
    End If
    ValoresFichaIguales = (StrComp(anterior, actual, vbBinaryCompare) = 0)
End Function

Public Function EmpresaAutorizadaSIA(ByVal nombreEmpresa As String) As Boolean

    EmpresaAutorizadaSIA = False

    nombreEmpresa = RTrim$(nombreEmpresa)
    
    If StrComp(nombreEmpresa, EMPRESA_SACMAG, vbBinaryCompare) = 0 Then GoTo Autorizada
    If StrComp(nombreEmpresa, EMPRESA_CORDINA, vbBinaryCompare) = 0 Then GoTo Autorizada
    If StrComp(nombreEmpresa, EMPRESA_SUPERVISORES, vbBinaryCompare) = 0 Then GoTo Autorizada
    If StrComp(nombreEmpresa, EMPRESA_CONSULTORES, vbBinaryCompare) = 0 Then GoTo Autorizada
    
    Exit Function

Autorizada:
    EmpresaAutorizadaSIA = True

End Function

Private Function ObtenerUMASDIPersonal() As Currency
    Dim canal As Integer
    Dim datosEmpresa As empre
    Dim registros As Long

    Dim numeroError As Long
    Dim descripcionError As String

    On Error GoTo ErrorLectura

    'Utilizar la UMA de la empresa activa.
    If empresa.sm > 0 Then
        ObtenerUMASDIPersonal = empresa.sm
        Exit Function
    End If

    'Si no esta disponible en memoria, recuperarla directamente desde el archivo local.
    canal = AbrirLecturaLocal("empresa.dno", Len(datosEmpresa))

    If canal > 0 Then
        registros = LOF(canal) \ Len(datosEmpresa)
        If registros > 0 Then
            Get #canal, registros, datosEmpresa
            If StrComp(TextoFicha(datosEmpresa.name), TextoFicha(emp), vbBinaryCompare) = 0 Then
                ObtenerUMASDIPersonal = datosEmpresa.sm
            End If
        End If
    End If
    GoTo Salida

ErrorLectura:
    numeroError = Err.Number
    descripcionError = Err.Description

Salida:
    On Error Resume Next
    If canal > 0 Then Close #canal
    On Error GoTo 0
    If numeroError <> 0 Then
        Err.Raise numeroError, "ObtenerUMASDIPersonal", descripcionError
    End If
End Function

Public Function CalcularSDIPersonal(ByVal fechaAlta As String, ByVal sueldo As Currency, ByVal ofDiarios As Currency, ByVal otrosDiarios As Currency) As Currency
    Dim antiguedad As Integer
    Dim facto As Double
    Dim totalIngr As Currency
    Dim resultado As Currency
    Dim umaCalculo As Currency

    'Conservar el calculo existente.
    antiguedad = CalcularAntiguedad(fechaAlta, False)
    facto = 0
    totalIngr = sueldo + ofDiarios + otrosDiarios
    factor antiguedad, facto
    resultado = CCur(totalIngr * facto)

    'Una cantidad sin ingresos puede permanecer en cero.
    If resultado > 0 Then
        umaCalculo = ObtenerUMASDIPersonal()
        If umaCalculo <= 0 Then
            Err.Raise vbObjectError + 995, , "No se encontro una UMA valida en los datos de la empresa."
        End If

        'Conservar el tope originalmente establecido.
        If resultado > (25 * umaCalculo) Then
            resultado = 25 * umaCalculo
        End If
    End If
    CalcularSDIPersonal = resultado
End Function

