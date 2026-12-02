Attribute VB_Name = "modFechasCFDI"
Option Explicit

' Fecha que usara NOMCF2 mientras crea una plantilla 2026.
' Se establece ANTES de NOMCF2.Show, para evitar leer fechas de Form8
' cuando el origen es FormViewer.
Public g_FechaPagoCFDI2026 As String

'0 = Nomina extraordinaria
'1 = Primera quincena
'2 = Segunda quincena
Public g_QuincenaCFDI2026 As Integer

'Ruta de la nomina que esta generando CFDI. Compartida entre Form8, FormViewer y NOMCF2.
Public g_RutaNominaCFDI2026 As String

' Convierte estrictamente dd/mm/aaaa a Date, sin depender del idioma de Windows.
Public Function FechaCFDI_InterpretarDMY(ByVal texto As String) As Date
    Dim partes() As String
    Dim d As Long, m As Long, a As Long
    Dim f As Date

    texto = Trim$(texto)
    partes = Split(texto, "/")
    If UBound(partes) <> 2 Then GoTo FechaInvalida
    If Not IsNumeric(partes(0)) Then GoTo FechaInvalida
    If Not IsNumeric(partes(1)) Then GoTo FechaInvalida
    If Not IsNumeric(partes(2)) Then GoTo FechaInvalida

    d = CLng(partes(0))
    m = CLng(partes(1))
    a = CLng(partes(2))
    If a < 1900 Or a > 9999 Then GoTo FechaInvalida
    If m < 1 Or m > 12 Or d < 1 Or d > 31 Then GoTo FechaInvalida

    f = DateSerial(a, m, d)
    If Year(f) <> a Or Month(f) <> m Or Day(f) <> d Then GoTo FechaInvalida
    FechaCFDI_InterpretarDMY = f
    Exit Function

FechaInvalida:
    Err.Raise vbObjectError + 5202, "FechaCFDI_InterpretarDMY", _
              "Fecha no valida (se espera dd/mm/aaaa): " & texto
End Function

Public Function FechaCFDI_FormatoDMY(ByVal f As Date) As String
    FechaCFDI_FormatoDMY = Right$("0" & CStr(Day(f)), 2) & "/" & Right$("0" & CStr(Month(f)), 2) & "/" & Right$("0000" & CStr(Year(f)), 4)
End Function

Public Function FechaCFDI_FormatoISO(ByVal f As Date) As String
    FechaCFDI_FormatoISO = CStr(Year(f)) & "-" & Right$("0" & CStr(Month(f)), 2) & "-" & Right$("0" & CStr(Day(f)), 2)
End Function

Public Function FechaCFDI_PagoOrdinariaLegacy(ByVal RutaNomina As String) As String
    Dim nombre As String
    Dim mes As Long
    Dim anio As Long
    Dim fechaPago As Date

    If Not EsNominaNormal(RutaNomina) Then
        Err.Raise vbObjectError + 5210, "FechaCFDI_PagoOrdinariaLegacy", "No es una nomina ordinaria reconocida."
    End If

    nombre = NombreBaseNomina(RutaNomina)

    If Right$(nombre, 4) = ".NOM" Then
        nombre = Left$(nombre, Len(nombre) - 4)
    End If

    anio = CLng(Right$(nombre, 4))

    Select Case Left$(nombre, 3)
        Case "ENE": mes = 1
        Case "FEB": mes = 2
        Case "MAR": mes = 3
        Case "ABR": mes = 4
        Case "MAY": mes = 5
        Case "JUN": mes = 6
        Case "JUL": mes = 7
        Case "AGO": mes = 8
        Case "SEP": mes = 9
        Case "OCT": mes = 10
        Case "NOV": mes = 11
        Case "DIC": mes = 12
    End Select

    If anio < 1900 Or anio > 9999 Then
        Err.Raise vbObjectError + 5211, "FechaCFDI_PagoOrdinariaLegacy", "El ejercicio de la nomina no es valido."
    End If

    If mID$(nombre, 4, 1) = "1" Then
        fechaPago = DateSerial(anio, mes, 14)
    Else
        fechaPago = DateSerial(anio, mes + 1, 0) - 1
    End If

    FechaCFDI_PagoOrdinariaLegacy = _
        FechaCFDI_FormatoDMY(fechaPago)

End Function

