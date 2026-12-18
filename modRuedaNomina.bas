Attribute VB_Name = "modRuedaNomina"
Option Explicit

Private Type PUNTO_RUEDA
    X As Long
    Y As Long
End Type

Private Type MENSAJE_RUEDA
    hWnd As Long
    Mensaje As Long
    wParam As Long
    lParam As Long
    Tiempo As Long
    Punto As PUNTO_RUEDA
End Type

Private Declare Function SetWindowsHookEx Lib "user32" _
    Alias "SetWindowsHookExA" ( _
    ByVal idHook As Long, _
    ByVal lpfn As Long, _
    ByVal hmod As Long, _
    ByVal dwThreadId As Long) As Long

Private Declare Function UnhookWindowsHookEx Lib "user32" ( _
    ByVal hHook As Long) As Long

Private Declare Function CallNextHookEx Lib "user32" ( _
    ByVal hHook As Long, _
    ByVal nCode As Long, _
    ByVal wParam As Long, _
    ByVal lParam As Long) As Long

Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long

Private Declare Sub CopyMemory Lib "kernel32" _
    Alias "RtlMoveMemory" ( _
    Destino As Any, _
    Origen As Any, _
    ByVal Longitud As Long)

Private Declare Function WindowFromPoint Lib "user32" ( _
    ByVal X As Long, _
    ByVal Y As Long) As Long

Private Declare Function IsChild Lib "user32" ( _
    ByVal hWndParent As Long, _
    ByVal hWndChild As Long) As Long

Private Declare Function IsWindowEnabled Lib "user32" ( _
    ByVal hWnd As Long) As Long

Private Declare Function IsWindowVisible Lib "user32" ( _
    ByVal hWnd As Long) As Long

Private Declare Function SendMessage Lib "user32" _
    Alias "SendMessageA" ( _
    ByVal hWnd As Long, _
    ByVal wMsg As Long, _
    ByVal wParam As Long, _
    ByVal lParam As Long) As Long

Private Const WH_GETMESSAGE As Long = 3
Private Const HC_ACTION As Long = 0
Private Const PM_REMOVE As Long = 1

Private Const WM_NULL As Long = &H0
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const WM_VSCROLL As Long = &H115

Private Const SB_LINEUP As Long = 0
Private Const SB_LINEDOWN As Long = 1

Private Const WHEEL_DELTA As Long = 120
Private Const FILAS_POR_RUEDA As Long = 3

Private mHook As Long
Private mProcesando As Boolean
Private mUltimoControl As Long
Private mDeltaPendiente As Long

Public Sub ActivarRuedaNomina()

    If mHook <> 0 Then Exit Sub

    mUltimoControl = 0
    mDeltaPendiente = 0
    mProcesando = False

    mHook = SetWindowsHookEx( _
        WH_GETMESSAGE, _
        AddressOf RuedaHookProc, _
        0, _
        GetCurrentThreadId())

    If mHook = 0 Then
        Debug.Print "No fue posible activar la rueda del mouse."
    End If

End Sub

Public Sub DesactivarRuedaNomina()

    If mHook = 0 Then Exit Sub

    If UnhookWindowsHookEx(mHook) <> 0 Then
        mHook = 0
        mProcesando = False
        mUltimoControl = 0
        mDeltaPendiente = 0
    End If

End Sub

Public Function RuedaHookProc( _
    ByVal nCode As Long, _
    ByVal wParam As Long, _
    ByVal lParam As Long) As Long

    Dim m As MENSAJE_RUEDA

    On Error GoTo Encadenar

    If nCode <> HC_ACTION Then GoTo Encadenar
    If wParam <> PM_REMOVE Then GoTo Encadenar
    If lParam = 0 Then GoTo Encadenar
    If mProcesando Then GoTo Encadenar

    CopyMemory m, ByVal lParam, LenB(m)

    If m.Mensaje = WM_MOUSEWHEEL Then

        mProcesando = True

        If ProcesarRueda(m) Then

            ' Evitar que el mensaje se procese dos veces.
            m.Mensaje = WM_NULL
            CopyMemory ByVal lParam, m, LenB(m)

        End If

        mProcesando = False

    End If

Encadenar:

    On Error Resume Next

    RuedaHookProc = CallNextHookEx( _
        mHook, nCode, wParam, lParam)

End Function

Private Function ProcesarRueda( _
    ByRef m As MENSAJE_RUEDA) As Boolean

    Dim frm As Form
    Dim ctl As Object

    Dim hMouse As Long
    Dim hControl As Long

    Dim EsGrid As Boolean
    Dim Delta As Long
    Dim Movimientos As Long

    On Error GoTo Salida

    hMouse = WindowFromPoint(m.Punto.X, m.Punto.Y)

    If hMouse = 0 Then Exit Function

    For Each frm In Forms

        If frm.Visible Then
            If IsWindowEnabled(frm.hWnd) <> 0 Then

                Select Case LCase$(frm.name)

                    Case "form1"

                        Set ctl = frm.Controls("Dir1")
                        EsGrid = False

                        If Not MouseSobreControl(hMouse, ctl) Then
                            Set ctl = frm.Controls("File1")
                        End If

                    Case "form4"

                        Set ctl = frm.Controls("ListPer")
                        EsGrid = True

                    Case "form8", "formviewer"

                        Set ctl = frm.Controls("ConNom1")
                        EsGrid = True

                    Case "pecfdi"

                        Set ctl = frm.Controls("PCpCfdi")
                        EsGrid = True

                    Case Else

                        Set ctl = Nothing

                End Select

                If Not ctl Is Nothing Then
                    If MouseSobreControl(hMouse, ctl) Then
                        Exit For
                    End If
                End If

                Set ctl = Nothing

            End If
        End If

    Next frm

    If ctl Is Nothing Then Exit Function

    hControl = ctl.hWnd

    ' Obtener el desplazamiento vertical de la rueda.
    Delta = (m.wParam And &HFFFF0000) \ &H10000

    ' No acumular desplazamiento de un control a otro.
    If mUltimoControl <> hControl Then

        mUltimoControl = hControl
        mDeltaPendiente = 0

    End If

    mDeltaPendiente = mDeltaPendiente + Delta

    Movimientos = mDeltaPendiente \ WHEEL_DELTA

    mDeltaPendiente = mDeltaPendiente - _
                      (Movimientos * WHEEL_DELTA)

    If Movimientos <> 0 Then

        If EsGrid Then
            DesplazarGrid ctl, Movimientos
        Else
            DesplazarLista hControl, Movimientos
        End If

    End If

    ProcesarRueda = True

Salida:

    Set ctl = Nothing

End Function

Private Function MouseSobreControl( _
    ByVal hMouse As Long, _
    ByVal ctl As Object) As Boolean

    Dim hControl As Long

    hControl = ctl.hWnd

    If IsWindowVisible(hControl) = 0 Then Exit Function
    If IsWindowEnabled(hControl) = 0 Then Exit Function

    MouseSobreControl = _
        (hMouse = hControl Or _
         IsChild(hControl, hMouse) <> 0)

End Function

Private Sub DesplazarLista( _
    ByVal hControl As Long, _
    ByVal Movimientos As Long)

    Dim i As Long
    Dim Direccion As Long
    Dim Pasos As Long

    Pasos = Abs(Movimientos) * FILAS_POR_RUEDA

    If Movimientos > 0 Then
        Direccion = SB_LINEUP
    Else
        Direccion = SB_LINEDOWN
    End If

    For i = 1 To Pasos

        Call SendMessage( _
            hControl, _
            WM_VSCROLL, _
            Direccion, _
            0)

    Next i

End Sub

Private Sub DesplazarGrid(ByVal Grid As Object, ByVal Movimientos As Long)
    Dim Fila As Long
    Dim SiguienteFila As Long

    Dim PrimeraFila As Long
    Dim UltimaFila As Long

    Dim Direccion As Long
    Dim Pasos As Long
    Dim i As Long

    PrimeraFila = Grid.FixedRows
    UltimaFila = Grid.Rows - 1

    If UltimaFila < PrimeraFila Then Exit Sub

    Fila = Grid.TopRow

    Pasos = Abs(Movimientos) * FILAS_POR_RUEDA
    Direccion = -Sgn(Movimientos)

    For i = 1 To Pasos

        SiguienteFila = Fila + Direccion

        ' Omitir filas ocultas.
        Do While SiguienteFila >= PrimeraFila And SiguienteFila <= UltimaFila
            If Grid.RowHeight(SiguienteFila) > 0 Then
                Exit Do
            End If
            SiguienteFila = SiguienteFila + Direccion

        Loop

        If SiguienteFila < PrimeraFila Then Exit For
        If SiguienteFila > UltimaFila Then Exit For

        Fila = SiguienteFila

    Next i

    If Fila <> Grid.TopRow Then
        Grid.TopRow = Fila
    End If
End Sub
