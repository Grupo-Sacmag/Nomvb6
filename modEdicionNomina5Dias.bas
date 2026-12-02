Attribute VB_Name = "modEdicionNomina5Dias"
Option Explicit

Private Const RUTA_FECONOM As String = "C:\GconTA\FeCoNom.dno"

Private Const FIRMA_V1 As String = "FECON001"
Private Const FIRMA_NORMAL_V2 As String = "FECON002"
Private Const FIRMA_ESPECIAL_V2 As String = "FECES002"

Private Const FIRMA_NORMAL As String = "FECON003"
Private Const FIRMA_ESPECIAL As String = "FECES003"

Private Const DIAS_NORMAL As Long = 5
Private Const DIAS_ESPECIAL As Long = 10

'=========================================================
' ESTRUCTURA BINARIA COMPATIBLE CON EL HISTORIAL ANTERIOR
'=========================================================

Private Type RegistroFeCoNom

    Firma As String * 8
    RutaNomina As String * 260

    fechaInicio As Long
    FechaUltimaRevision As Long
    fechaAuxiliar As Long

    Vencido As Integer

End Type

'En formato V3:
'FechaInicio = fecha y hora de esta generacion.
'FechaUltimaRevision = fecha y hora de ultima validacion.
'FechaAuxiliar = fecha de pago AAAAMMDD.
'
'Cada generacion ocupa un registro independiente.

Private Type HistorialFeCoNom

    cantidad As Long
    Primera As Long
    UltimaRevision As Long
    posicion As Long

    Vencido As Boolean
    HayLegado As Boolean

End Type

'=========================================================
' REPRESENTACION INTERNA DE FECHA Y HORA
'=========================================================

Private Function FechaBaseFeCoNom() As Date
    FechaBaseFeCoNom = DateSerial(2020, 1, 1)
End Function

Private Function MarcaTiempoFeCoNom(ByVal momento As Date) As Long
    MarcaTiempoFeCoNom = DateDiff("s", FechaBaseFeCoNom(), momento)
    
    If MarcaTiempoFeCoNom <= 0 Then
        Err.Raise vbObjectError + 7200, "MarcaTiempoFeCoNom", "Fecha y hora fuera del rango admitido."
    End If
End Function

Private Function FechaDesdeMarca(ByVal marca As Long) As Date
    If marca <= 0 Then
        Err.Raise vbObjectError + 7201, "FechaDesdeMarca", "Marca de tiempo invalida."
    End If
    FechaDesdeMarca = DateAdd("s", marca, FechaBaseFeCoNom())
End Function

Private Function FormatoMomento(ByVal marca As Long) As String
    FormatoMomento = Format$(FechaDesdeMarca(marca), "dd/mm/yyyy hh:nn:ss")

End Function

'=========================================================
' FECHA DE PAGO
'
' Independiente de la fecha de creacion.
'=========================================================

Private Function ClaveFechaFeCoNom(ByVal fecha As Date) As Long
    ClaveFechaFeCoNom = CLng(Format$(fecha, "yyyymmdd"))
End Function

Private Function FechaDesdeClaveFeCoNom(ByVal clave As Long) As Date
    Dim texto As String

    texto = CStr(clave)
    
    If Len(texto) <> 8 Then
        Err.Raise vbObjectError + 7202, "FechaDesdeClaveFeCoNom", "Fecha de control invalida."
    End If
    FechaDesdeClaveFeCoNom = FechaCFDI_InterpretarDMY(Right$(texto, 2) & "/" & mID$(texto, 5, 2) & "/" & Left$(texto, 4))
End Function

'=========================================================
' IDENTIFICAR NOMINA POR SU RUTA COMPLETA
'=========================================================

Private Function NormalizarRutaFeCoNom(ByVal rutaNom As String) As String
    Dim ruta As String
    Dim fso As Object
    ruta = Trim$(rutaNom)
    If Len(ruta) < 5 Then GoTo RutaInvalida
    If mID$(ruta, 2, 2) <> ":\" And Left$(ruta, 2) <> "\\" Then
        GoTo RutaInvalida
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    ruta = UCase$(fso.GetAbsolutePathName(ruta))
    If Right$(ruta, 4) <> ".NOM" Then
        GoTo RutaInvalida
    End If
    If Len(ruta) > 260 Then GoTo RutaInvalida
    NormalizarRutaFeCoNom = ruta
    Exit Function
RutaInvalida:
    Err.Raise vbObjectError + 7203, "NormalizarRutaFeCoNom", "La ruta de la nomina es invalida."
End Function

Private Function ExisteFeCoNom() As Boolean
    ExisteFeCoNom = (Len(Dir$(RUTA_FECONOM, vbNormal Or vbHidden Or vbSystem Or vbReadOnly)) > 0)
End Function

Private Function EsRegistroNuevo(ByRef registro As RegistroFeCoNom) As Boolean
    EsRegistroNuevo = (registro.Firma = FIRMA_NORMAL Or registro.Firma = FIRMA_ESPECIAL)
End Function

'=========================================================
' VALIDAR ESTRUCTURA DE LOS REGISTROS
'=========================================================

Private Sub ValidarRegistroFeCoNom(ByRef registro As RegistroFeCoNom)

    Dim ruta As String
    Dim fechaInicio As Date
    Dim fechaRevision As Date
    Dim fechaAuxiliar As Date

    ruta = Trim$(registro.RutaNomina)

    If Len(ruta) = 0 Then GoTo RegistroInvalido
    If Right$(ruta, 4) <> ".NOM" Then GoTo RegistroInvalido
    If InStrRev(ruta, "\") = 0 Then GoTo RegistroInvalido
    If registro.Vencido <> 0 And registro.Vencido <> 1 Then
        GoTo RegistroInvalido
    End If

    Select Case registro.Firma
        Case FIRMA_V1, FIRMA_NORMAL_V2, FIRMA_ESPECIAL_V2
            fechaInicio = FechaDesdeClaveFeCoNom(registro.fechaInicio)
            fechaRevision = FechaDesdeClaveFeCoNom(registro.FechaUltimaRevision)
            fechaAuxiliar = FechaDesdeClaveFeCoNom(registro.fechaAuxiliar)

            If fechaRevision < fechaInicio Then
                GoTo RegistroInvalido
            End If

        Case FIRMA_NORMAL, FIRMA_ESPECIAL
            fechaInicio = FechaDesdeMarca(registro.fechaInicio)
            fechaRevision = FechaDesdeMarca(registro.FechaUltimaRevision)
            fechaAuxiliar = FechaDesdeClaveFeCoNom(registro.fechaAuxiliar)
            
            If fechaRevision < fechaInicio Then
                GoTo RegistroInvalido
            End If
            If registro.Firma = FIRMA_NORMAL Then
                If Not EsNominaNormal(ruta) Then
                    GoTo RegistroInvalido
                End If
            Else
                If EsNominaNormal(ruta) Then
                    GoTo RegistroInvalido
                End If
            End If
        Case Else
            GoTo RegistroInvalido
    End Select
    Exit Sub
RegistroInvalido:
    Err.Raise vbObjectError + 7204, "ValidarRegistroFeCoNom", "Se encontro un registro de control invalido."
End Sub

'=========================================================
' RECUPERAR TODAS LAS GENERACIONES DE UNA NOMINA
'=========================================================

Private Sub LeerHistorialFeCoNom(ByVal n As Integer, ByVal ruta As String, ByRef historial As HistorialFeCoNom, ByRef registro As RegistroFeCoNom)
    Dim temporal As RegistroFeCoNom
    Dim i As Long
    Dim cantidad As Long

    historial.cantidad = 0
    historial.Primera = 0
    historial.UltimaRevision = 0
    historial.posicion = 0
    historial.Vencido = False
    historial.HayLegado = False

    If LOF(n) Mod Len(temporal) <> 0 Then
        Err.Raise vbObjectError + 7205, "LeerHistorialFeCoNom", "El historial contiene registros incompletos."
    End If

    cantidad = LOF(n) \ Len(temporal)

    For i = 1 To cantidad

        Get #n, i, temporal

        ValidarRegistroFeCoNom temporal

        If StrComp(Trim$(temporal.RutaNomina), ruta, vbTextCompare) = 0 Then
            historial.cantidad = historial.cantidad + 1
            If temporal.Vencido = 1 Then
                historial.Vencido = True
            End If
            If EsRegistroNuevo(temporal) Then
                If historial.Primera = 0 Then
                    historial.Primera = temporal.fechaInicio
                Else
                    'Una generacion nueva no puede tener una fecha anterior al historial.
                    If temporal.fechaInicio < historial.UltimaRevision Then
                        Err.Raise vbObjectError + 7206, "LeerHistorialFeCoNom", "Generaciones fuera de orden."
                    End If
                End If
                If temporal.FechaUltimaRevision > historial.UltimaRevision Then
                    historial.UltimaRevision = temporal.FechaUltimaRevision
                End If
            Else
                historial.HayLegado = True
            End If

            'Conservar el registro mas reciente.
            historial.posicion = i
            registro = temporal
            
        End If
    Next i
End Sub

'=========================================================
' DETERMINAR PLAZO ORIGINAL
'=========================================================

Private Function DiasPermitidosFeCoNom(ByVal ruta As String) As Long
    If EsNominaNormal(ruta) Then
        DiasPermitidosFeCoNom = DIAS_NORMAL
    Else
        DiasPermitidosFeCoNom = DIAS_ESPECIAL
    End If
End Function

Private Function LimiteEdicionNomina(ByVal ruta As String, ByRef historial As HistorialFeCoNom) As Date
    LimiteEdicionNomina = DateAdd("d", DiasPermitidosFeCoNom(ruta), FechaDesdeMarca(historial.Primera))
End Function

Private Function DetalleHistorialFeCoNom(ByVal ruta As String, ByRef historial As HistorialFeCoNom, ByRef registro As RegistroFeCoNom) As String
    DetalleHistorialFeCoNom = "Fecha limite: " & Format$(LimiteEdicionNomina(ruta, historial), "dd/mm/yyyy hh:nn:ss") & vbCrLf & "Plazo: " & CStr(DiasPermitidosFeCoNom(ruta)) & " dias naturales."
End Function

'=========================================================
' AUTORIZACION CENTRAL
'
' Se ejecuta con el archivo FeCoNom abierto y bloqueado.
'=========================================================

Private Function AutorizarHistorialFeCoNom(ByVal n As Integer, ByVal ruta As String, ByRef historial As HistorialFeCoNom, ByRef registro As RegistroFeCoNom, ByVal marcaActual As Long, ByRef detalle As String) As Boolean

    Dim fechaLimite As Date

    AutorizarHistorialFeCoNom = False

    If historial.cantidad = 0 Or historial.HayLegado Then
        detalle = "Solo se permite consultar esta nomina."
        Exit Function
    End If

    detalle = DetalleHistorialFeCoNom(ruta, historial, registro)
    
    If historial.Vencido Then
        detalle = detalle & vbCrLf & vbCrLf & "La nomina se encuentra VENCIDA."
        Exit Function
    End If

    'Detectar retroceso del reloj.

    If marcaActual < historial.UltimaRevision Then
        detalle = detalle & vbCrLf & vbCrLf & "La fecha y hora actual es anterior " & "a la ultima revision registrada." & vbCrLf & "Operacion no autorizada."
        Exit Function
    End If

    fechaLimite = LimiteEdicionNomina(ruta, historial)

    'El vencimiento ocurre en el instante exacto.
    'No esperar hasta el final del dia.

    If CDbl(marcaActual) >= CDbl(historial.Primera) + CDbl(DiasPermitidosFeCoNom(ruta)) * 86400# Then

        registro.Vencido = 1
        registro.FechaUltimaRevision = marcaActual

        Put #n, historial.posicion, registro

        historial.Vencido = True
        historial.UltimaRevision = marcaActual

        detalle = detalle & vbCrLf & vbCrLf & "El plazo de modificacion ha vencido." & vbCrLf & "Solo se permite su consulta."
        Exit Function
    End If

    'Actualizar la ultima revision.
    'NO modificar la fecha de creacion.

    If marcaActual > historial.UltimaRevision Then
        registro.FechaUltimaRevision = marcaActual
        Put #n, historial.posicion, registro
        historial.UltimaRevision = marcaActual
    End If
    AutorizarHistorialFeCoNom = True
End Function

'=========================================================
' COMPROBAR SI SE PUEDE CREAR O REGENERAR
'=========================================================

Public Function PuedeCrearNominaNueva(ByVal rutaNom As String, ByRef detalle As String) As Boolean

    Dim n As Integer
    Dim ruta As String

    Dim historial As HistorialFeCoNom
    Dim registro As RegistroFeCoNom
    Dim marcaActual As Long

    On Error GoTo ErrorControl

    detalle = ""
    ruta = NormalizarRutaFeCoNom(rutaNom)
    marcaActual = MarcaTiempoFeCoNom(Now)

    'Ya NO existe una fecha de corte por ejercicio.

    If Not ExisteFeCoNom() Then
        PuedeCrearNominaNueva = True
        Exit Function
    End If

    n = FreeFile

    Open RUTA_FECONOM For Random Access Read Write Lock Read Write As #n Len = Len(registro)
    LeerHistorialFeCoNom n, ruta, historial, registro

    If historial.cantidad = 0 Then
        PuedeCrearNominaNueva = True
    Else
        'Una regeneracion solo puede realizarse dentro del plazo de la PRIMERA generacion.
        PuedeCrearNominaNueva = AutorizarHistorialFeCoNom(n, ruta, historial, registro, marcaActual, detalle)
    End If

    Close #n

    Exit Function

ErrorControl:
    Debug.Print Err.Number; Err.Description
    detalle = "No fue posible iniciar la captura."
    PuedeCrearNominaNueva = False
    On Error Resume Next
    If n <> 0 Then Close #n
End Function

'=========================================================
' REGISTRAR UNA NUEVA GENERACION
'
' Solamente se llama despues de escribir NOM y CMP.
'
' Editar una nomina existente NO genera otro registro.
'=========================================================

Public Sub RegistrarPrimerGuardadoNomina(ByVal rutaNom As String, ByVal fechaPagoDMY As String)
    Dim n As Integer
    Dim ruta As String
    Dim rutaCmp As String

    Dim historial As HistorialFeCoNom
    Dim registro As RegistroFeCoNom
    Dim nuevo As RegistroFeCoNom

    Dim fechaPago As Date
    Dim marcaActual As Long
    Dim detalle As String
    Dim posicion As Long

    Dim numeroError As Long
    Dim descripcionError As String

    On Error GoTo ErrorRegistro
    
    ruta = NormalizarRutaFeCoNom(rutaNom)
    rutaCmp = Left$(ruta, Len(ruta) - 4) & ".CMP"
    fechaPago = FechaCFDI_InterpretarDMY(fechaPagoDMY)
    
    If Len(Dir$(ruta)) = 0 Then
        Err.Raise vbObjectError + 7210, "RegistrarPrimerGuardadoNomina", "No existe el archivo NOM."
    End If
    If FileLen(ruta) <= 0 Then
        Err.Raise vbObjectError + 7211, "RegistrarPrimerGuardadoNomina", "La nomina no contiene datos."
    End If
    If Len(Dir$(rutaCmp)) = 0 Then
        Err.Raise vbObjectError + 7212, "RegistrarPrimerGuardadoNomina", "No existe el archivo CMP."
    End If
    If Len(Dir$("C:\GconTA", vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 7213, "RegistrarPrimerGuardadoNomina", "No existe la carpeta GconTA."
    End If

    n = FreeFile

    Open RUTA_FECONOM For Random Access Read Write Lock Read Write As #n Len = Len(registro)
    
    LeerHistorialFeCoNom n, ruta, historial, registro
    'Fecha y hora real de esta generacion.
    marcaActual = MarcaTiempoFeCoNom(Now)

    If historial.cantidad > 0 Then
        'Revalidar antes de registrar una regeneracion.
        If Not AutorizarHistorialFeCoNom(n, ruta, historial, registro, marcaActual, detalle) Then
            Err.Raise vbObjectError + 7214, "RegistrarPrimerGuardadoNomina", detalle
        End If
    End If

    '=====================================================
    ' CREAR UN REGISTRO INDEPENDIENTE
    '=====================================================

    If EsNominaNormal(ruta) Then
        nuevo.Firma = FIRMA_NORMAL
    Else
        nuevo.Firma = FIRMA_ESPECIAL
    End If

    nuevo.RutaNomina = ruta
    nuevo.fechaInicio = marcaActual
    nuevo.FechaUltimaRevision = marcaActual
    nuevo.fechaAuxiliar = ClaveFechaFeCoNom(fechaPago)

    nuevo.Vencido = 0
    ValidarRegistroFeCoNom nuevo
    posicion = (LOF(n) \ Len(nuevo)) + 1

    Put #n, posicion, nuevo

    Close #n
    n = 0
    
    Exit Sub

ErrorRegistro:
    numeroError = Err.Number
    descripcionError = Err.Description

    Debug.Print numeroError; descripcionError

    On Error Resume Next

    If n <> 0 Then Close #n

    On Error GoTo 0

    Err.Raise numeroError, "Nomina", "No fue posible completar el guardado."
End Sub

'=========================================================
' AUTORIZAR MODIFICACION Y PLANTILLAS CFDI
'=========================================================

Public Function PuedeModificarNomina5Dias(ByVal rutaNom As String, ByRef detalle As String) As Boolean
    Dim n As Integer
    Dim ruta As String

    Dim historial As HistorialFeCoNom
    Dim registro As RegistroFeCoNom

    Dim marcaActual As Long

    On Error GoTo ErrorControl

    detalle = ""
    ruta = NormalizarRutaFeCoNom(rutaNom)
    
    If Not ExisteFeCoNom() Then
        detalle = "Solo se permite consultar esta nomina."
        Exit Function
    End If
    
    n = FreeFile
    
    Open RUTA_FECONOM For Random Access Read Write Lock Read Write As #n Len = Len(registro)

    LeerHistorialFeCoNom n, ruta, historial, registro
    marcaActual = MarcaTiempoFeCoNom(Now)
    PuedeModificarNomina5Dias = AutorizarHistorialFeCoNom(n, ruta, historial, registro, marcaActual, detalle)
    Close #n

    Exit Function

ErrorControl:
    Debug.Print Err.Number; Err.Description
    detalle = "No se autorizan modificaciones en esta nomina."
    PuedeModificarNomina5Dias = False
    On Error Resume Next
    If n <> 0 Then Close #n
End Function

'=========================================================
' RECUPERAR FECHA DE PAGO DE LA ULTIMA GENERACION
'=========================================================

Public Function ObtenerFechaPagoFeCoNom(ByVal rutaNom As String) As String
    Dim n As Integer
    Dim ruta As String

    Dim historial As HistorialFeCoNom
    Dim registro As RegistroFeCoNom

    Dim numeroError As Long
    Dim descripcionError As String

    On Error GoTo ErrorLectura

    ruta = NormalizarRutaFeCoNom(rutaNom)

    If Not ExisteFeCoNom() Then
        Err.Raise vbObjectError + 7220, "ObtenerFechaPagoFeCoNom", "No existe FeCoNom.dno."
    End If
    n = FreeFile
    Open RUTA_FECONOM For Random Access Read Lock Write As #n Len = Len(registro)

    LeerHistorialFeCoNom n, ruta, historial, registro

    If historial.cantidad = 0 Then
        Err.Raise vbObjectError + 7221, "ObtenerFechaPagoFeCoNom", "No existe fecha de pago registrada."
    End If
    If Not EsRegistroNuevo(registro) Then
        Err.Raise vbObjectError + 7222, "ObtenerFechaPagoFeCoNom", "La nomina utiliza un control anterior."
    End If
    ObtenerFechaPagoFeCoNom = FechaCFDI_FormatoDMY(FechaDesdeClaveFeCoNom(registro.fechaAuxiliar))
    Close #n
    Exit Function

ErrorLectura:
    numeroError = Err.Number
    descripcionError = Err.Description
    On Error Resume Next
    If n <> 0 Then Close #n
    On Error GoTo 0
    Err.Raise numeroError, "ObtenerFechaPagoFeCoNom", descripcionError
End Function

'=========================================================
' CONTADOR DE GENERACIONES
'=========================================================

Public Function GeneracionesRegistradasFeCoNom(ByVal rutaNom As String) As Long
    Dim n As Integer
    Dim ruta As String

    Dim historial As HistorialFeCoNom
    Dim registro As RegistroFeCoNom

    On Error GoTo ErrorLectura

    If Not ExisteFeCoNom() Then Exit Function
    ruta = NormalizarRutaFeCoNom(rutaNom)
    n = FreeFile

    Open RUTA_FECONOM For Random Access Read Lock Write As #n Len = Len(registro)

    LeerHistorialFeCoNom n, ruta, historial, registro
    GeneracionesRegistradasFeCoNom = historial.cantidad

    Close #n
    Exit Function

ErrorLectura:
    GeneracionesRegistradasFeCoNom = -1
    Debug.Print "Error FeCoNom: "; Err.Description
    On Error Resume Next
    If n <> 0 Then Close #n
End Function

