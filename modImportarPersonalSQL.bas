Attribute VB_Name = "Module5"
Option Explicit

Private Const MAX_ID_IMPORTACION As Long = 32767
Private mAltasSIASesion As Object

Private Function TextoSQL(ByVal rs As ADODB.Recordset, ByVal nombre As String) As String
    Dim v As Variant

    TextoSQL = ""
    v = rs.Fields(nombre).Value
    
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    TextoSQL = TextoLocal(CStr(v))

    If UCase$(TextoSQL) = "N/A" Then
        TextoSQL = ""
    End If

End Function

Public Function TextoLocal(ByVal valor As String) As String
    TextoLocal = Trim$(Replace(valor, vbNullChar, ""))
End Function

Private Function Comparable(ByVal valor As String) As String
    Comparable = UCase$(TextoLocal(valor))
    Comparable = Replace(Comparable, "?", "A")
    Comparable = Replace(Comparable, "?", "E")
    Comparable = Replace(Comparable, "?", "I")
    Comparable = Replace(Comparable, "?", "O")
    Comparable = Replace(Comparable, "?", "U")
    Comparable = Replace(Comparable, "?", "U")
End Function

Private Function IdSeguro(ByVal valor As Variant) As Long
    Dim s As String
    If IsNull(valor) Or IsEmpty(valor) Then Exit Function
    s = Trim$(CStr(valor))
    If Len(s) = 0 Or Len(s) > 5 Then Exit Function
    If s Like "*[!0-9]*" Then Exit Function
    If CLng(s) < 1 Or CLng(s) > MAX_ID_IMPORTACION Then Exit Function
    IdSeguro = CLng(s)
End Function

Private Function CoincideIdentidad(ByVal rs As ADODB.Recordset) As Boolean
    Dim valorLocal As String
    Dim valorSQL As String

    CoincideIdentidad = False

    'Nombre
    valorLocal = Comparable(personal.nom)
    valorSQL = Comparable(TextoSQL(rs, "nombre"))
    If Len(valorLocal) > 0 And Len(valorSQL) > 0 Then
        If valorLocal <> valorSQL Then Exit Function
    End If

    'Apellido paterno
    valorLocal = Comparable(personal.ape1)
    valorSQL = Comparable(TextoSQL(rs, "apellidoP"))
    If Len(valorLocal) > 0 And Len(valorSQL) > 0 Then
        If valorLocal <> valorSQL Then Exit Function
    End If

    'Apellido materno
    valorLocal = Comparable(personal.ape2)
    valorSQL = Comparable(TextoSQL(rs, "apellidoM"))
    If Len(valorLocal) > 0 And Len(valorSQL) > 0 Then
        If valorLocal <> valorSQL Then Exit Function
    End If

    'RFC
    valorLocal = Comparable(personal.RFC)
    valorSQL = Comparable(TextoSQL(rs, "rfc"))
    If Len(valorLocal) > 0 And Len(valorSQL) > 0 Then
        If valorLocal <> valorSQL Then Exit Function
    End If

    'CURP
    valorLocal = Comparable(Otros_Rgtros.curp)
    valorSQL = Comparable(TextoSQL(rs, "curp"))
    If Len(valorLocal) > 0 And Len(valorSQL) > 0 Then
        If valorLocal <> valorSQL Then Exit Function
    End If

    'Una posicion con datos de nomina pero sin identidad no debe
    'vincularse automaticamente con una persona de SQL.
    If Len(TextoLocal(personal.nom)) = 0 And _
       Len(TextoLocal(personal.ape1)) = 0 And _
       Len(TextoLocal(personal.ape2)) = 0 And _
       Len(TextoLocal(personal.RFC)) = 0 And _
       Len(TextoLocal(Otros_Rgtros.curp)) = 0 Then

        If Len(TextoLocal(personal.fal)) > 0 Or _
           Len(TextoLocal(personal.imss)) > 0 Or _
           Len(TextoLocal(personal.fab)) > 0 Or _
           personal.ingr <> 0 Or _
           personal.viat <> 0 Or _
           personal.otras <> 0 Then
            Exit Function
        End If
    End If

    CoincideIdentidad = True
End Function

'Completa solo si el valor local esta vacio y el valor SQL cabe.
'Para los UDT de ancho fijo, pasar el largo explicitamente.
Private Function DatoNuevo(ByVal actual As String, ByVal remoto As String, _
                            ByVal ancho As Long, ByVal id As Long, _
                            ByVal campo As String) As String
    DatoNuevo = actual
    If Len(TextoLocal(actual)) <> 0 Then Exit Function
    If Len(Trim$(remoto)) = 0 Then Exit Function
    If Len(remoto) > ancho Then
        Debug.Print "ID " & id & ": omitido campo " & campo & " (excede " & ancho & " caracteres)"
        Exit Function
    End If
    If StrConv(StrConv(remoto, vbFromUnicode), vbUnicode) <> remoto Then
        Debug.Print "ID " & id & ": campo " & campo & " no representable en el archivo local."
        Exit Function
    End If
    DatoNuevo = UCase$(remoto)
End Function

Private Function FirmaCampo(ByVal campo As String) As String
    Dim t As String
    t = TextoLocal(campo)
    FirmaCampo = CStr(Len(t)) & ":" & t
End Function


'Normaliza los campos SQL que realmente importa Nomina.
'No incluye la columna id, ya que idNomina determina la posicion.
'NULL y cadena vacia se consideran equivalentes.
Private Function FirmaFilaSQL(ByVal rs As ADODB.Recordset) As String
    FirmaFilaSQL = _
        FirmaCampo(UCase$(TextoSQL(rs, "rfc"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "curp"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "nombre"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "apellidoP"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "apellidoM"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "nombreDeVialidad"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "nombreColonia"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "nombreLocalidad"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "entidadFederativa"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "nombreMunicipio"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "cp"))) & _
        FirmaCampo(UCase$(TextoSQL(rs, "correoElectronico")))
End Function

'Firma de los campos efectivamente administrados por este importador.
'Permite verificar la copia temporal inmediatamente despues del Put.
Private Function FirmaRegistroActual() As String
    FirmaRegistroActual = _
        FirmaCampo(personal.nom) & FirmaCampo(personal.RFC) & _
        FirmaCampo(Otros_Rgtros.curp) & FirmaCampo(Empleado_1.Direccion) & _
        FirmaCampo(Empleado_1.Colonia) & FirmaCampo(Empleado_1.Ciudad) & _
        FirmaCampo(Empleado_1.Estado) & FirmaCampo(Empleado_1.Delegacion) & _
        FirmaCampo(Empleado_1.Cpostal) & FirmaCampo(Empleado_1.correo) & _
        FirmaCampo(personal.ape1) & FirmaCampo(personal.ape2)
End Function

'Agrega bytes cero a un archivo .dno de registros fijos.
'Los registros intermedios quedan VACIOS (nunca se recorren posiciones).
Private Sub AsegurarLongitud(ByVal ruta As String, ByVal longitud As Long, ByVal idMaximo As Long)
    Dim h As Integer, objetivo As Long, cero As Byte
    objetivo = longitud * idMaximo
    If FileLen(ruta) >= objetivo Then Exit Sub
    h = FreeFile
    On Error GoTo Fallo
    Open ruta For Binary Access Read Write As #h
    cero = 0
    Put #h, objetivo, cero
    Close #h
    Exit Sub
Fallo:
    On Error Resume Next
    Close #h
    On Error GoTo 0
    Err.Raise vbObjectError + 2010, , "No se pudo ampliar la copia temporal: " & ruta
End Sub

Private Function RegistroAuxiliarVacio(ByVal ruta As String, ByVal ancho As Long, ByVal id As Long, ByVal permitirEspacios As Boolean, Optional ByVal esBanco As Boolean = False) As Boolean

    Dim canal As Integer
    Dim Datos() As Byte
    Dim j As Long

    On Error GoTo Salida

    RegistroAuxiliarVacio = False

    If Dir$(ruta) = "" Then
        RegistroAuxiliarVacio = True
        Exit Function
    End If
    canal = FreeFile
    Open ruta For Binary Access Read As #canal

    If id > LOF(canal) \ ancho Then
        RegistroAuxiliarVacio = True
        GoTo Salida
    End If

    ReDim Datos(0 To ancho - 1)

    Get #canal, CLng(id - 1) * ancho + 1, Datos
    
    'El cero representa una cuenta bancaria no capturada.
    If esBanco Then
        If TextoLocal(StrConv(Datos, vbUnicode)) = "0" Then
            RegistroAuxiliarVacio = True
            GoTo Salida
        End If
    End If
    For j = LBound(Datos) To UBound(Datos)
        If Datos(j) <> 0 Then
            If Not permitirEspacios Then GoTo Salida
            If Datos(j) <> 32 Then GoTo Salida
        End If
    Next j
    RegistroAuxiliarVacio = True

Salida:
    On Error Resume Next
    If canal > 0 Then Close #canal
End Function

'Devuelve la cantidad de empleados nuevos, por referencia. Errores: no se publica ningun archivo nuevo salvo que todas las copias temporales se hayan preparado correctamente.
Public Sub ImportarPersonalDesdeSQL(ByVal empresaSAT As String, ByRef nuevos As Long, ByRef completados As Long, ByRef omitidos As Long)
    Dim ultimoIDReal As Long
    Dim filtroSQL As String
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim sql As String
    Dim veces(1 To MAX_ID_IMPORTACION) As Integer
    Dim id As Long, maxID As Long
    Dim i As Integer, h As Integer
    Dim hPer As Integer, hOtros As Integer, hCfdi As Integer
    Dim originales(1 To 6) As String
    Dim temporales(1 To 6) As String
    Dim respaldos(1 To 6) As String
    Dim antiguos(1 To 6) As String
    Dim anchos(1 To 6) As Long
    Dim existia(1 To 6) As Boolean
    Dim desplazado(1 To 6) As Boolean
    Dim instalado(1 To 6) As Boolean
    Dim sello As String, prefijo As String
    Dim carpeta As String
    Dim totalAnterior As Long
    Dim datosAntes As String, datosDespues As String
    Dim habiaPersona As Boolean
    Dim errorN As Long, errorTexto As String
    Dim sNombre As String, sApe1 As String, sApe2 As String, sRFC As String
    Dim firmasEsperadas() As String
    Dim altasSesion() As String
    Dim etapaImportacion As String
    Dim primeraFirmaSQL() As String
    Dim conflictoSQL() As Boolean
    Dim procesadoSQL() As Boolean
    Dim firmaActualSQL As String
    
    Dim maxIDGuardado As Long

    Dim personalVacio As per
    Dim otrosVacios As OtrasCh
    Dim cfdiVacio As EMP_1
    
    Dim totalTemporalPersonal As Long
    Dim totalTemporalOtros As Long
    Dim totalTemporalCFDI As Long

    nuevos = 0: completados = 0: omitidos = 0
    On Error GoTo ErrorImportacion

    
    'Validar directorio activo
    If Not RutaSincronizacionValida() Then
        Err.Raise vbObjectError + 2020, , "La ruta de trabajo no corresponde a la empresa seleccionada."
    End If

    'Validar empresa autorizada
    If EsEmpresaLocal(emp) Then
        Err.Raise vbObjectError + 2021, , "Empresa no autorizada para sincronizar."
    End If

    If StrComp(empresaSAT, EmpresaSIA(emp), vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 2022, , "La empresa SQL no corresponde al directorio activo."
    End If

    If Trim$(empresaSAT) = "" Then Err.Raise vbObjectError + 2001, , "Empresa SAT no identificada."
    If con Is Nothing Then Err.Raise vbObjectError + 2002, , "No existe la conexion SQL."
    If con.State <> adStateOpen Then Err.Raise vbObjectError + 2003, , "La conexion SQL esta cerrada."

    carpeta = CurDir$
    If Right$(carpeta, 1) <> "\" Then carpeta = carpeta & "\"

    originales(1) = carpeta & "personal.dno"
    originales(2) = carpeta & "PerOtre.dno"
    originales(3) = carpeta & "Perscfdi.dno"
    originales(4) = carpeta & "maestro.dno"
    originales(5) = carpeta & "Bnxcla.dno"
    originales(6) = carpeta & "deon.dno"

    anchos(1) = Len(personal)
    anchos(2) = Len(Otros_Rgtros)
    anchos(3) = Len(Empleado_1)
    anchos(4) = Len(maestro)
    anchos(5) = Len(Clbnx)
    anchos(6) = Len(DEON)
    
    For i = 1 To 6
        If anchos(i) < 1 Then Err.Raise vbObjectError + 2005, , "Longitud de registro no valida."
        existia(i) = (Dir$(originales(i)) <> "")
        If existia(i) Then
            If FileLen(originales(i)) Mod anchos(i) <> 0 Then
                Err.Raise vbObjectError + 2006, , "Archivo desalineado: " & originales(i)
            End If
        End If
    Next i
        totalAnterior = 0

    If existia(1) Then
        totalAnterior = FileLen(originales(1)) \ anchos(1)
    End If

    'Validar el limite de posiciones del sistema.
    If totalAnterior > MAX_ID_IMPORTACION Then
        Err.Raise vbObjectError + 2012, , "Personal.dno supera el limite de posiciones permitido."
    End If
    
    'Determinar los registros que realmente requieren consulta.
    etapaImportacion = "Identificando empleados pendientes"
    
    filtroSQL = FiltroCandidatosSIA(carpeta, ultimoIDReal)
    
    Debug.Print "Ultimo ID real: " & ultimoIDReal
    Debug.Print "Posiciones fisicas: " & totalAnterior
    
    'Consulta exclusivamente de lectura y por empresa.
    etapaImportacion = "Consultando empleados en SIA"
    
    sql = "SELECT DISTINCT idNomina, rfc, curp, nombre, apellidoP, apellidoM, nombreDeVialidad, nombreColonia, nombreLocalidad, entidadFederativa, nombreMunicipio, cp, correoElectronico FROM datosSat " & _
          "WHERE empresa = '" & Replace(empresaSAT, "'", "''") & "' " & "AND TRY_CONVERT(int, idNomina) BETWEEN 1 AND " & CStr(MAX_ID_IMPORTACION) & " " & "AND " & filtroSQL & " " & "ORDER BY idNomina"
    Set cmd = New ADODB.Command

    Set cmd.ActiveConnection = con
    cmd.CommandType = adCmdText
    cmd.CommandText = sql
    cmd.CommandTimeout = 30

    Set rs = New ADODB.Recordset

    rs.CursorLocation = adUseClient

    rs.Open cmd, , adOpenStatic, adLockReadOnly

    If rs.EOF Then GoTo Salida
    
    'Duplicados equivalentes: procesar una sola vez por ID.
    'Duplicados con informacion contradictoria: omitir ese ID.
    ReDim primeraFirmaSQL(1 To MAX_ID_IMPORTACION)
    ReDim conflictoSQL(1 To MAX_ID_IMPORTACION)
    ReDim procesadoSQL(1 To MAX_ID_IMPORTACION)

    rs.MoveFirst
    Do While Not rs.EOF
        id = IdSeguro(rs.Fields("idNomina").Value)
        If id <> 0 Then
            firmaActualSQL = FirmaFilaSQL(rs)
            If veces(id) = 0 Then
                primeraFirmaSQL(id) = firmaActualSQL
            ElseIf primeraFirmaSQL(id) <> firmaActualSQL Then
                conflictoSQL(id) = True
            End If
            If veces(id) < 32767 Then veces(id) = veces(id) + 1
            If id > maxID Then maxID = id
        Else
            omitidos = omitidos + 1
            Debug.Print "Registro SQL omitido: idNomina invalido o superior a 32767."
        End If
        rs.MoveNext
    Loop
    If maxID = 0 Then GoTo Salida
    If totalAnterior > MAX_ID_IMPORTACION Then
        Err.Raise vbObjectError + 2012, , "Personal.dno supera el limite de 32767 posiciones utilizado por Form2/Form4."
    End If
    If totalAnterior > maxID Then maxID = totalAnterior
        
    '============================================================
    ' DIAGNOSTICO TEMPORAL: EMPLEADOS 2059 Y 2060
    '============================================================
    
    Debug.Print "========== DIAGNOSTICO SQL =========="
    Debug.Print "ID 2059 - Coincidencias SQL: " & veces(2059)
    Debug.Print "ID 2060 - Coincidencias SQL: " & veces(2060)
    Debug.Print "Total anterior personal.dno: " & totalAnterior
    Debug.Print "Posicion maxima preparada: " & maxID
    Debug.Print "====================================="

    
    'Guardar las firmas de los registros que se modifiquen.
    ReDim firmasEsperadas(1 To maxID)
    
    ReDim altasSesion(1 To maxID)

    'Se prepara TODO sobre copias temporales; nunca directamente
    'sobre los archivos locales originales.
    sello = Format$(Now, "yyyymmdd_hhnnss")
    prefijo = carpeta & "SYNC_" & sello
    i = 0
    Do While Dir$(prefijo & "_1.tmp") <> "" Or Dir$(prefijo & "_1.bak") <> "" Or _
             Dir$(prefijo & "_1.old") <> ""
        i = i + 1
        prefijo = carpeta & "SYNC_" & sello & "_" & CStr(i)
    Loop

    
    '============================================================
    ' COMPROBAR ARCHIVOS ANTES DE CREAR COPIAS TEMPORALES
    '============================================================
    
    For i = 1 To 6
        If existia(i) Then
            etapaImportacion = "Verificando disponibilidad de " & originales(i)
            VerificarArchivoDisponible originales(i)
        End If
    Next i
    
    Debug.Print "Todos los archivos locales estan disponibles."

    For i = 1 To 6
        temporales(i) = prefijo & "_" & CStr(i) & ".tmp"
        respaldos(i) = prefijo & "_" & CStr(i) & ".bak"
        antiguos(i) = prefijo & "_" & CStr(i) & ".old"
        If existia(i) Then
            etapaImportacion = "Creando copia temporal de " & originales(i)
            FileCopy originales(i), temporales(i)
        Else
            h = FreeFile
            Open temporales(i) For Binary As #h
            Close #h
        End If
    Next i

    maxIDGuardado = totalAnterior

    hPer = FreeFile
    Open temporales(1) For Random Access Read Write As #hPer Len = anchos(1)
    hOtros = FreeFile
    Open temporales(2) For Random Access Read Write As #hOtros Len = anchos(2)
    hCfdi = FreeFile
    Open temporales(3) For Random Access Read Write As #hCfdi Len = anchos(3)

    rs.MoveFirst
    Do While Not rs.EOF
        id = IdSeguro(rs.Fields("idNomina").Value)
        If id = 0 Then GoTo Siguiente
        If conflictoSQL(id) Then
            If Not procesadoSQL(id) Then
                omitidos = omitidos + 1
                Debug.Print "ID " & id & _
                    ": duplicados SQL con datos distintos; no se importa."
                procesadoSQL(id) = True
            End If
            GoTo Siguiente
        End If

        'Si SQL devolvio filas equivalentes, importar solo una.
        If procesadoSQL(id) Then GoTo Siguiente
        procesadoSQL(id) = True

        If veces(id) > 1 Then
            Debug.Print "ID " & id & _
                ": " & CStr(veces(id)) & _
                " filas SQL equivalentes; se procesa una vez."
        End If

        'Limpiar estructuras anteriores
        LSet personal = personalVacio
        LSet Otros_Rgtros = otrosVacios
        LSet Empleado_1 = cfdiVacio

        totalTemporalPersonal = LOF(hPer) \ Len(personal)
        totalTemporalOtros = LOF(hOtros) \ Len(Otros_Rgtros)
        totalTemporalCFDI = LOF(hCfdi) \ Len(Empleado_1)

        'Recuperar solo registros existentes
        If id <= totalTemporalPersonal Then
            Get #hPer, id, personal
        End If

        If id <= totalTemporalOtros Then
            Get #hOtros, id, Otros_Rgtros
        End If

        If id <= totalTemporalCFDI Then
            Get #hCfdi, id, Empleado_1
        End If
                
    '============================================================
    ' DIAGNOSTICO TEMPORAL: IDs 2059 Y 2060
    '============================================================
    
    If id = 2059 Or id = 2060 Then
        Debug.Print "========== EMPLEADO " & id & " =========="
        Debug.Print "Nombre local, longitud: " & Len(TextoLocal(personal.nom))
        Debug.Print "Nombre SQL, longitud: " & Len(TextoSQL(rs, "nombre"))
        Debug.Print "Apellido P SQL, longitud: " & Len(TextoSQL(rs, "apellidoP"))
        Debug.Print "Apellido M SQL, longitud: " & Len(TextoSQL(rs, "apellidoM"))
        Debug.Print "Direccion local, longitud: " & Len(TextoLocal(Empleado_1.Direccion))
        Debug.Print "Direccion SQL, longitud: " & Len(TextoSQL(rs, "nombreDeVialidad"))
        Debug.Print "Colonia SQL, longitud: " & Len(TextoSQL(rs, "nombreColonia"))
        Debug.Print "Colonia local, longitud: " & Len(TextoLocal(Empleado_1.Colonia))
        Debug.Print "Correo SQL, longitud: " & Len(TextoSQL(rs, "correoElectronico"))
        Debug.Print "Correo local, longitud: " & Len(TextoLocal(Empleado_1.correo))
        Debug.Print "====================================="
    End If
                
        '============================================================
        ' OMITIR EMPLEADOS CON BAJA REGISTRADA
        '============================================================
        
        If TextoLocal(personal.fab) <> "" Then
            omitidos = omitidos + 1
            Debug.Print "ID " & CStr(id) & ": empleado con baja registrada. No se sincroniza."
            GoTo Siguiente
        End If
    
        If Not CoincideIdentidad(rs) Then
            omitidos = omitidos + 1
            Debug.Print "ID " & id & ": conflicto de identidad entre SQL y archivos locales."
            GoTo Siguiente
        End If

        'El nombre es obligatorio para dar de alta al empleado.
        sNombre = TextoSQL(rs, "nombre")
        sApe1 = TextoSQL(rs, "apellidoP")
        sApe2 = TextoSQL(rs, "apellidoM")
        sRFC = TextoSQL(rs, "rfc")
        If Comparable(sApe1) = "N/A" Then sApe1 = ""
        If Comparable(sApe2) = "N/A" Then sApe2 = ""
        If Len(TextoLocal(personal.nom)) = 0 Then
            If sNombre = "" Or (sApe1 = "" And sApe2 = "") Then
                omitidos = omitidos + 1
                Debug.Print "ID " & id & ": faltan nombre/apellidos para alta."
                GoTo Siguiente
            End If
        End If
        
        habiaPersona = ExisteIdentidadSIA(personal, Otros_Rgtros)

        'No reutilizar automaticamente posiciones historicas.
        If Not habiaPersona Then
            If id <= ultimoIDReal Then
                omitidos = omitidos + 1
                Debug.Print "ID " & id & ": posicion historica no reutilizable."
                GoTo Siguiente
            End If
        End If

        'Proteger posiciones auxiliares de altas nuevas
        If Not habiaPersona Then
            For i = 2 To 6
                If Not RegistroAuxiliarVacio(originales(i), anchos(i), id, (i = 2 Or i = 3 Or i = 5), (i = 5)) Then
                    omitidos = omitidos + 1
                    Debug.Print "ID " & id & ": posicion auxiliar ocupada."

                    GoTo Siguiente
                End If
            Next i
        End If
        
        'Si todavia no existe nombre local, debemos poder
        'guardarlo completo. No permitir altas sin nombre
        'por truncamiento del campo SQL.
        
        If Len(TextoLocal(personal.nom)) = 0 Then
            If Len(sNombre) > Len(personal.nom) Then
                omitidos = omitidos + 1
                Debug.Print "ID " & id & ": nombre SQL demasiado largo para personal.dno."
                GoTo Siguiente
            End If
        End If
        
        'Para un empleado completamente nuevo, la identidad debe caber en los campos locales.
        'En un empleado existente, DatoNuevo validara cada campo faltante individualmente sin impedir que se complete la direccion o el correo.
        
        If Not habiaPersona Then
            If Len(sApe1) > Len(personal.ape1) Or Len(sApe2) > Len(personal.ape2) Or Len(sRFC) > Len(personal.RFC) Or Len(TextoSQL(rs, "curp")) > Len(Otros_Rgtros.curp) Then
                omitidos = omitidos + 1
                Debug.Print "ID " & id & ": identidad nueva excede el ancho del archivo local."
                GoTo Siguiente
            End If
        End If

        'Detectar si hay algo nuevo (sin tocar campos que existan).
        datosAntes = FirmaRegistroActual()

        personal.nom = DatoNuevo(personal.nom, sNombre, Len(personal.nom), id, "nombre")
        personal.ape1 = DatoNuevo(personal.ape1, sApe1, Len(personal.ape1), id, "apellidoP")
        personal.ape2 = DatoNuevo(personal.ape2, sApe2, Len(personal.ape2), id, "apellidoM")
        personal.RFC = DatoNuevo(personal.RFC, sRFC, Len(personal.RFC), id, "rfc")
        Otros_Rgtros.curp = DatoNuevo(Otros_Rgtros.curp, TextoSQL(rs, "curp"), Len(Otros_Rgtros.curp), id, "curp")

        Empleado_1.Direccion = DatoNuevo(Empleado_1.Direccion, TextoSQL(rs, "nombreDeVialidad"), Len(Empleado_1.Direccion), id, "Direccion")
        Empleado_1.Colonia = DatoNuevo(Empleado_1.Colonia, TextoSQL(rs, "nombreColonia"), Len(Empleado_1.Colonia), id, "Colonia")
        Empleado_1.Ciudad = DatoNuevo(Empleado_1.Ciudad, TextoSQL(rs, "nombreLocalidad"), Len(Empleado_1.Ciudad), id, "Ciudad")
        Empleado_1.Estado = DatoNuevo(Empleado_1.Estado, TextoSQL(rs, "entidadFederativa"), Len(Empleado_1.Estado), id, "Estado")
        Empleado_1.Delegacion = DatoNuevo(Empleado_1.Delegacion, TextoSQL(rs, "nombreMunicipio"), Len(Empleado_1.Delegacion), id, "Delegacion")
        Empleado_1.Cpostal = DatoNuevo(Empleado_1.Cpostal, TextoSQL(rs, "cp"), Len(Empleado_1.Cpostal), id, "Cpostal")
        Empleado_1.correo = DatoNuevo(Empleado_1.correo, TextoSQL(rs, "correoElectronico"), Len(Empleado_1.correo), id, "correo")

        datosDespues = FirmaRegistroActual()

        'No publicar altas sin nombre
        If Not habiaPersona Then
            If TextoLocal(personal.nom) = "" Or (TextoLocal(personal.ape1) = "" And TextoLocal(personal.ape2) = "") Then
                omitidos = omitidos + 1
                Debug.Print "ID " & id & ": identidad incompleta para alta."
                GoTo Siguiente
            End If
        End If

        If datosAntes <> datosDespues Then
            If id > maxIDGuardado Then
                maxIDGuardado = id
            End If
            Put #hPer, id, personal
            Put #hOtros, id, Otros_Rgtros
            Put #hCfdi, id, Empleado_1

            'Comprobar lo escrito antes de publicar los archivos.
            Get #hPer, id, personal
            Get #hOtros, id, Otros_Rgtros
            Get #hCfdi, id, Empleado_1
            If FirmaRegistroActual() <> datosDespues Then
                Err.Raise vbObjectError + 2013, , "Verificacion de datos fallida para ID " & CStr(id)
            End If
            
            'Recordar el contenido esperado para esta posicion.
            firmasEsperadas(id) = datosDespues

            If habiaPersona Then
                completados = completados + 1
            Else
                nuevos = nuevos + 1
                altasSesion(id) = Trim$(TextoLocal(personal.nom) & " " & TextoLocal(personal.ape1) & " " & TextoLocal(personal.ape2))
            End If
            
            Debug.Print "ID " & id & IIf(habiaPersona, ": datos faltantes agregados.", ": alta local desde SQL.")
            
        End If
Siguiente:
        rs.MoveNext
    Loop

    Close #hPer: hPer = 0
    Close #hOtros: hOtros = 0
    Close #hCfdi: hCfdi = 0
    
    If nuevos = 0 And completados = 0 Then
        Debug.Print "Sincronizacion sin cambios."
        Debug.Print "No se sustituyeron archivos .dno."
        GoTo Salida
    End If
    
    'Ampliar solamente hasta posiciones necesarias
    maxID = maxIDGuardado

    For i = 1 To 6
        AsegurarLongitud temporales(i), anchos(i), maxID
    Next i
    
    For i = 1 To 6
        If existia(i) Then
            etapaImportacion = "Verificacion final de " & originales(i)
            VerificarArchivoDisponible originales(i)
        End If
    Next i
    
    'Crear respaldos reales de los archivos originales.
    'Nunca utilizar los temporales como respaldo.
    For i = 1 To 6
        If existia(i) Then
            etapaImportacion = "Creando respaldo de " & originales(i)
            FileCopy originales(i), respaldos(i)
    
            'Comprobar que la copia conserva el tamano.
            If FileLen(respaldos(i)) <> FileLen(originales(i)) Then
                Err.Raise vbObjectError + 2040, , "El respaldo no coincide con el archivo original: " & originales(i)
            End If
        End If
    Next i
    
    Debug.Print "Respaldos SYNC_*.bak creados."
    
    etapaImportacion = "Publicando archivos locales"

    'Publicar las copias preparadas. Ante error se intenta restaurar
    'el conjunto previo usando los originales renombrados.
    For i = 1 To 6
        If existia(i) Then
            Name originales(i) As antiguos(i)
            desplazado(i) = True
        End If
        Name temporales(i) As originales(i)
        instalado(i) = True
    Next i
    
    etapaImportacion = "Verificando archivos publicados"
    
    '============================================================
    ' VERIFICAR PUBLICACION DE ARCHIVOS LOCALES
    '============================================================
    
    'Comprobar que los seis archivos publicados conservan la longitud esperada y contienen la posicion maxima de los empleados.
    
    For i = 1 To 6
        If FileLen(originales(i)) Mod anchos(i) <> 0 Then
            Err.Raise vbObjectError + 2030, , "Archivo publicado desalineado: " & originales(i)
        End If
    
        If FileLen(originales(i)) < CLng(anchos(i)) * maxID Then
            Err.Raise vbObjectError + 2031, , "Faltan posiciones en: " & originales(i)
        End If
    Next i
    
    'Leer nuevamente los archivos definitivos,
    'no las copias temporales.
    
    hPer = FreeFile
    Open originales(1) For Random Access Read As #hPer Len = anchos(1)
    
    hOtros = FreeFile
    Open originales(2) For Random Access Read As #hOtros Len = anchos(2)
    
    hCfdi = FreeFile
    Open originales(3) For Random Access Read As #hCfdi Len = anchos(3)
    
    'Verificar unicamente los IDs que se modificaron.
    
    For id = 1 To maxID
    
        If Len(firmasEsperadas(id)) > 0 Then
    
            Get #hPer, id, personal
            Get #hOtros, id, Otros_Rgtros
            Get #hCfdi, id, Empleado_1
    
            If FirmaRegistroActual() <> firmasEsperadas(id) Then
                Err.Raise vbObjectError + 2032, , "Los datos publicados no coinciden con el empleado ID " & CStr(id)
            End If
    
        End If
    
    Next id
    
    Close #hPer
    hPer = 0
    
    Close #hOtros
    hOtros = 0
    
    Close #hCfdi
    hCfdi = 0
    
    Debug.Print "Publicacion local verificada correctamente."

    On Error Resume Next
    For i = 1 To 6
        If desplazado(i) And Dir$(antiguos(i)) <> "" Then
            Kill antiguos(i)
        End If
    Next i
    
    'Identificar altas nuevas publicadas correctamente
    RegistrarAltasSIASesion altasSesion, maxID
    
    On Error GoTo ErrorImportacion

    Debug.Print "Sincronizacion local: " & nuevos & " nuevos; " & completados & " completados; " & omitidos & " omitidos."
    GoTo Salida

ErrorImportacion:
    errorN = Err.Number
    errorTexto = Err.Description & vbCrLf & "Etapa: " & etapaImportacion
    On Error Resume Next
    If hPer > 0 Then Close #hPer
    If hOtros > 0 Then Close #hOtros
    If hCfdi > 0 Then Close #hCfdi
    If h > 0 Then Close #h
    'Primero retirar lo publicado en esta ejecucion.
    For i = 1 To 6
        If instalado(i) Then
            If Dir$(originales(i)) <> "" Then Kill originales(i)
        End If
    Next i
    'Reponer desde el nombre previo al reemplazo.
    For i = 1 To 6
        If desplazado(i) Then
            If Dir$(antiguos(i)) <> "" Then Name antiguos(i) As originales(i)
        End If
    Next i
    'No borrar archivos .bak para permitir rescate manual.
    On Error GoTo 0
    Err.Raise errorN, "ImportarPersonalDesdeSQL", errorTexto & _
              ". Revise los respaldos SYNC_*.bak si hubo una falla durante la publicacion."

Salida:
    On Error Resume Next
    If hPer > 0 Then Close #hPer
    If hOtros > 0 Then Close #hOtros
    If hCfdi > 0 Then Close #hCfdi
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
    End If
    Set rs = Nothing
    'Eliminar temporales si no fueron publicados. Nunca eliminar backups.
    For i = 1 To 6
        If temporales(i) <> "" Then
            If Dir$(temporales(i)) <> "" Then Kill temporales(i)
        End If
    Next i
    On Error GoTo 0
End Sub


Private Sub VerificarArchivoDisponible(ByVal ruta As String)

    Dim h As Integer
    Dim archivoAbierto As Boolean
    Dim detalle As String

    On Error GoTo ArchivoOcupado

    h = FreeFile

    'Abrir temporalmente con acceso exclusivo.
    'No escribir ni modificar contenido.
    Open ruta For Binary Access Read Write Lock Read Write As #h

    archivoAbierto = True

    Close #h
    archivoAbierto = False

    Exit Sub

ArchivoOcupado:

    detalle = Err.Description

    On Error Resume Next

    If archivoAbierto Then Close #h

    On Error GoTo 0

    Err.Raise vbObjectError + 2051, "VerificarArchivoDisponible", "No se puede sincronizar porque el archivo esta abierto, bloqueado o sin permisos de escritura:" & vbCrLf & ruta & vbCrLf & "Detalle: " & detalle

End Sub

Private Function ClaveAltaSIA(ByVal id As Long) As String
    ClaveAltaSIA = UCase$(CurDir$) & "|" & CStr(id)
End Function

Public Function EsAltaSIAEnSesion(ByVal id As Long, ByVal nombre As String) As Boolean

    Dim Clave As String

    EsAltaSIAEnSesion = False

    If mAltasSIASesion Is Nothing Then Exit Function

    Clave = ClaveAltaSIA(id)
    
    If mAltasSIASesion.Exists(Clave) Then
        EsAltaSIAEnSesion = (StrComp(CStr(mAltasSIASesion.Item(Clave)), nombre, vbTextCompare) = 0)
    End If
End Function

Private Sub RegistrarAltasSIASesion(ByRef altas() As String, ByVal maxID As Long)

    Dim id As Long

    If mAltasSIASesion Is Nothing Then
        Set mAltasSIASesion = CreateObject("Scripting.Dictionary")
    End If
    For id = 1 To maxID
        If altas(id) <> "" Then
            mAltasSIASesion.Item(ClaveAltaSIA(id)) = altas(id)
        End If
    Next id
End Sub

Private Function ExisteIdentidadSIA(ByRef p As per, ByRef o As OtrasCh) As Boolean
    ExisteIdentidadSIA = TextoLocal(p.nom) <> "" Or TextoLocal(p.ape1) <> "" Or TextoLocal(p.ape2) <> "" Or TextoLocal(p.RFC) <> "" Or TextoLocal(o.curp) <> ""
End Function

Private Function ExisteRegistroPersonalSIA(ByRef p As per, ByRef o As OtrasCh) As Boolean
    ExisteRegistroPersonalSIA = ExisteIdentidadSIA(p, o) Or TextoLocal(p.imss) <> "" Or TextoLocal(p.fal) <> "" Or TextoLocal(p.fab) <> "" Or p.ingr <> 0 Or p.viat <> 0 Or p.otras <> 0 Or p.integrado <> 0
End Function

Private Function TieneCamposPendientesSIA(ByRef p As per, ByRef o As OtrasCh, ByRef c As EMP_1) As Boolean
    TieneCamposPendientesSIA = TextoLocal(p.nom) = "" Or TextoLocal(p.ape1) = "" Or TextoLocal(p.ape2) = "" Or TextoLocal(p.RFC) = "" Or TextoLocal(o.curp) = "" Or TextoLocal(c.Direccion) = "" Or _
        TextoLocal(c.Colonia) = "" Or TextoLocal(c.Ciudad) = "" Or TextoLocal(c.Estado) = "" Or TextoLocal(c.Delegacion) = "" Or TextoLocal(c.Cpostal) = "" Or TextoLocal(c.correo) = ""
End Function

Private Function FiltroCandidatosSIA(ByVal carpeta As String, ByRef ultimoIDReal As Long) As String

    Dim fp As Integer
    Dim fo As Integer
    Dim fc As Integer

    Dim p As per
    Dim o As OtrasCh
    Dim c As EMP_1

    Dim otrosVacios As OtrasCh
    Dim cfdiVacio As EMP_1

    Dim id As Long
    Dim totalPersonal As Long
    Dim totalOtros As Long
    Dim totalCFDI As Long

    Dim pendientes As String
    Dim filtro As String

    Dim numeroError As Long
    Dim descripcionError As String

    On Error GoTo ErrorFiltro

    ultimoIDReal = 0

    fp = AbrirLecturaLocal(carpeta & "personal.dno", Len(p))
    fo = AbrirLecturaLocal(carpeta & "PerOtre.dno", Len(o))
    fc = AbrirLecturaLocal(carpeta & "Perscfdi.dno", Len(c))

    If fp > 0 Then
        totalPersonal = LOF(fp) \ Len(p)
    End If

    If fo > 0 Then
        totalOtros = LOF(fo) \ Len(o)
    End If

    If fc > 0 Then
        totalCFDI = LOF(fc) \ Len(c)
    End If

    For id = 1 To totalPersonal

        Get #fp, id, p

        LSet o = otrosVacios
        LSet c = cfdiVacio

        If fo > 0 Then
            If id <= totalOtros Then
                Get #fo, id, o
            End If
        End If

        If fc > 0 Then
            If id <= totalCFDI Then
                Get #fc, id, c
            End If
        End If

        'Determinar el ultimo registro realmente utilizado.
        If ExisteRegistroPersonalSIA(p, o) Then
            ultimoIDReal = id
        End If

        'No intentar completar posiciones sin identidad.
        If Not ExisteIdentidadSIA(p, o) Then
            GoTo SiguienteEmpleado
        End If

        'No sincronizar empleados con baja registrada.
        If TextoLocal(p.fab) <> "" Then
            GoTo SiguienteEmpleado
        End If

        'Agregar solamente empleados con campos pendientes.
        If TieneCamposPendientesSIA(p, o, c) Then
            If pendientes <> "" Then
                pendientes = pendientes & ","
            End If
            pendientes = pendientes & CStr(id)
        End If

SiguienteEmpleado:
    Next id

    'Consultar nuevos IDs posteriores al ultimo registro real.
    filtro = "(TRY_CONVERT(int, idNomina) > " & CStr(ultimoIDReal)

    'Consultar tambien empleados con informacion pendiente.
    If pendientes <> "" Then
        filtro = filtro & " OR TRY_CONVERT(int, idNomina) IN (" & pendientes & ")"
    End If

    filtro = filtro & ")"

    FiltroCandidatosSIA = filtro

    GoTo Salida

ErrorFiltro:
    numeroError = Err.Number
    descripcionError = Err.Description

Salida:
    On Error Resume Next

    If fp > 0 Then Close #fp
    If fo > 0 Then Close #fo
    If fc > 0 Then Close #fc

    On Error GoTo 0

    If numeroError <> 0 Then
        Err.Raise numeroError, "FiltroCandidatosSIA", descripcionError
    End If

End Function
