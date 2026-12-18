Attribute VB_Name = "modVentanasNomina"
Option Explicit

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Private Declare Function ShowWindowAsync Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function IsIconic Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As Long, ByRef lpdwProcessId As Long) As Long
Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, ByVal lpszClass As String, ByVal lpszWindow As String) As Long
Private Declare Function GetDesktopWindow Lib "user32" () As Long
Private Declare Function SetProp Lib "user32" Alias "SetPropA" (ByVal hWnd As Long, ByVal lpString As String, ByVal hData As Long) As Long
Private Declare Function GetProp Lib "user32" Alias "GetPropA" (ByVal hWnd As Long, ByVal lpString As String) As Long
Private Declare Function RemoveProp Lib "user32" Alias "RemovePropA" (ByVal hWnd As Long, ByVal lpString As String) As Long
Private Declare Function CreateMutex Lib "kernel32" Alias "CreateMutexA" (ByVal lpMutexAttributes As Long, ByVal bInitialOwner As Long, ByVal lpName As String) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function ReleaseMutex Lib "kernel32" (ByVal hMutex As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long

Private Const GWL_EXSTYLE As Long = -20

Private Const WS_EX_APPWINDOW As Long = &H40000
Private Const WS_EX_TOOLWINDOW As Long = &H80

Private Const SW_HIDE As Long = 0
Private Const SW_SHOW As Long = 5
Private Const SW_RESTORE As Long = 9

Private Const WAIT_OBJECT_0 As Long = 0
Private Const WAIT_ABANDONED As Long = &H80

Private Const MARCA_NOMINA As String = "SACMAG.Nomina.VB6.Instancia"
Private Const MUTEX_NOMINA As String = "Local\SACMAG.Nomina.VB6.Inicio"

Private mConfigurandoVentana As Boolean

Public Sub ConfigurarVentanaTareas(ByVal hVentana As Long, ByRef hConfigurada As Long)

    Dim EstiloActual As Long
    Dim NuevoEstilo As Long
    Dim Ocultada As Boolean

    On Error GoTo Salida

    If mConfigurandoVentana Then Exit Sub
    If hVentana = 0 Then Exit Sub

    ' No mostrar formularios ocultos intencionalmente.
    If IsWindowVisible(hVentana) = 0 Then Exit Sub

    EstiloActual = GetWindowLong(hVentana, GWL_EXSTYLE)
    NuevoEstilo = (EstiloActual Or WS_EX_APPWINDOW) And Not WS_EX_TOOLWINDOW

    If hConfigurada = hVentana Then
        If EstiloActual = NuevoEstilo Then Exit Sub
    End If

    mConfigurandoVentana = True

    If EstiloActual <> NuevoEstilo Then
        Call SetWindowLong(hVentana, GWL_EXSTYLE, NuevoEstilo)
        If GetWindowLong(hVentana, GWL_EXSTYLE) <> NuevoEstilo Then GoTo Salida

    End If

    ' Actualizar la presencia de la ventana en la barra de tareas de Windows.
    Ocultada = True

    Call ShowWindow(hVentana, SW_HIDE)
    Call ShowWindow(hVentana, SW_SHOW)

    Ocultada = False
    hConfigurada = hVentana

Salida:

    On Error Resume Next

    If Ocultada Then
        Call ShowWindow(hVentana, SW_SHOW)
    End If

    mConfigurandoVentana = False

End Sub

Public Function RegistrarInstanciaNomina(ByVal hPrincipal As Long) As Boolean

    Dim hMutex As Long
    Dim hAnterior As Long
    Dim hEscritorio As Long
    Dim Resultado As Long

    Dim BloqueoAdquirido As Boolean
    Dim Mensaje As String

    On Error GoTo ErrorInicio

    Mensaje = "No fue posible comprobar la ejecucion de Nomina."

    hMutex = CreateMutex(0, 0, MUTEX_NOMINA)

    If hMutex = 0 Then GoTo Salida

    Resultado = WaitForSingleObject(hMutex, 2000)

    If Resultado <> WAIT_OBJECT_0 _
        And Resultado <> WAIT_ABANDONED Then

        GoTo Salida

    End If

    BloqueoAdquirido = True

    hEscritorio = GetDesktopWindow()
    hAnterior = FindWindowEx(hEscritorio, 0, vbNullString, vbNullString)

    Do While hAnterior <> 0
        If hAnterior <> hPrincipal Then
            If GetProp(hAnterior, MARCA_NOMINA) <> 0 Then
                Mensaje = "El programa de Nomina ya se encuentra en ejecucion." & vbCrLf & vbCrLf & "Utilice la ventana que ya tiene abierta."
                GoTo Salida
            End If
        End If
        hAnterior = FindWindowEx(hEscritorio, hAnterior, vbNullString, vbNullString)
    Loop

    ' Identificar esta instancia mientras Form1 exista, incluso cuando se encuentre oculto.
    If SetProp(hPrincipal, MARCA_NOMINA, 1) = 0 Then
        GoTo Salida
    End If

    RegistrarInstanciaNomina = True

Salida:
    On Error Resume Next

    If BloqueoAdquirido Then
        Call ReleaseMutex(hMutex)
    End If

    If hMutex <> 0 Then
        Call CloseHandle(hMutex)
    End If

    If Not RegistrarInstanciaNomina Then
        MsgBox Mensaje, vbInformation, "Nomina"

        If hAnterior <> 0 Then
            RecuperarVentanaNomina hAnterior
        End If
    End If

    Exit Function

ErrorInicio:
    Mensaje = "No fue posible verificar la instancia de Nomina." & vbCrLf & Err.Description

    Resume Salida

End Function

Public Sub LiberarInstanciaNomina(ByVal hPrincipal As Long)
    On Error Resume Next

    If hPrincipal <> 0 Then
        Call RemoveProp(hPrincipal, MARCA_NOMINA)
    End If
End Sub

Private Sub RecuperarVentanaNomina(ByVal hPrincipal As Long)

    Dim hVentana As Long
    Dim hEscritorio As Long

    Dim IdProceso As Long
    Dim IdProcesoVentana As Long

    Dim IdHilo As Long
    Dim IdHiloVentana As Long

    On Error Resume Next

    IdHilo = GetWindowThreadProcessId(hPrincipal, IdProceso)

    If IdHilo = 0 Then Exit Sub

    hEscritorio = GetDesktopWindow()
    hVentana = FindWindowEx(hEscritorio, 0, vbNullString, vbNullString)
    
    Do While hVentana <> 0
        IdHiloVentana = GetWindowThreadProcessId(hVentana, IdProcesoVentana)
        If IdProcesoVentana = IdProceso And IdHiloVentana = IdHilo Then
            If IsWindowVisible(hVentana) <> 0 And IsWindowEnabled(hVentana) <> 0 Then
                If (GetWindowLong(hVentana, GWL_EXSTYLE) And WS_EX_APPWINDOW) <> 0 Then

                    If IsIconic(hVentana) <> 0 Then
                        Call ShowWindowAsync(hVentana, SW_RESTORE)
                    End If
                    Call SetForegroundWindow(hVentana)
                    Exit Sub
                End If
            End If
        End If
        hVentana = FindWindowEx(hEscritorio, hVentana, vbNullString, vbNullString)
    Loop
End Sub

