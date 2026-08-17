Attribute VB_Name = "APIwindows"
Option Explicit

Public Const SB_HORZ As Long = 0
Public Const SB_VERT As Long = 1
Public Const SB_BOTH As Long = 3

'====================================================
'== Módulo: APIWindows
'== Propósito: Centralizar las llamadas API usadas
'==             para manipular ventanas de formularios VBA
'====================================================

'------------------------------------------
' [SECCIÓN 1] — Declaraciones básicas API
'------------------------------------------
#If VBA7 Then
    Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
    Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" _
        Alias "GetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" _
        Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    Private Declare PtrSafe Function DrawMenuBar Lib "user32" (ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
#Else
    Private Declare Function GetActiveWindow Lib "user32" () As Long
    Private Declare Function GetWindowLong Lib "user32" _
        Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
    Private Declare Function SetWindowLong Lib "user32" _
        Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
    Private Declare Function DrawMenuBar Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function ShowWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
#End If

' --- Declaración para la SESION 4 - Mantener el formulario al frente SetWindowsPos
#If VBA7 Then
    
    Private Declare PtrSafe Function SetWindowPos Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal hWndInsertAfter As LongPtr, _
        ByVal X As Long, _
        ByVal Y As Long, _
        ByVal cx As Long, _
        ByVal cy As Long, _
        ByVal wFlags As Long) As Long
        
        Private Declare PtrSafe Function FindWindowA Lib "user32" ( _
        ByVal lpClassName As String, _
        ByVal lpWindowName As String) As LongPtr
        
#Else
    
    Private Declare Function FindWindowA Lib "user32" ( _
    ByVal lpClassName As String, _
    ByVal lpWindowName As String) As Long
    
    Private Declare Function GetActiveWindow Lib "user32" () As Long
    
    Private Declare Function SetWindowPos Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal hWndInsertAfter As Long, _
        ByVal X As Long, _
        ByVal Y As Long, _
        ByVal cx As Long, _
        ByVal cy As Long, _
        ByVal wFlags As Long) As Long
#End If

Public Const HWND_TOP As Long = 0
Public Const SWP_NOMOVE = &H2
Public Const SWP_NOSIZE = &H1
Public Const SWP_SHOWWINDOW = &H40

' Constantes para SetWindowPos
Public Const HWND_TOPMOST = -1
Public Const HWND_NOTOPMOST = -2

' Constantes usadas por las funciones anteriores
Private Const GWL_STYLE As Long = (-16)
Private Const WS_MINIMIZEBOX As Long = &H20000
Private Const WS_MAXIMIZEBOX As Long = &H10000
Private Const SW_MAXIMIZE As Long = 3

'------------------------------------------------------------------------------------
' [SECCIÓN 6] — PopupMenu API
'------------------------------------------------------------------------------------

#If VBA7 Then

    Private Declare PtrSafe Function CreatePopupMenu Lib "user32" () As LongPtr
    
    Private Declare PtrSafe Function AppendMenu Lib "user32" _
        Alias "AppendMenuA" ( _
        ByVal hMenu As LongPtr, _
        ByVal uFlags As Long, _
        ByVal uIDNewItem As LongPtr, _
        ByVal lpNewItem As String) As Long
    
    Private Declare PtrSafe Function TrackPopupMenu Lib "user32" ( _
        ByVal hMenu As LongPtr, _
        ByVal wFlags As Long, _
        ByVal X As Long, _
        ByVal Y As Long, _
        ByVal nReserved As Long, _
        ByVal hWnd As LongPtr, _
        ByVal lprc As LongPtr) As Long
    
    Private Declare PtrSafe Function DestroyMenu Lib "user32" ( _
        ByVal hMenu As LongPtr) As Long
        
    Private Declare PtrSafe Function GetCursorPos Lib "user32" ( _
        lpPoint As POINTAPI) As Long
        
#Else

    Private Declare Function CreatePopupMenu Lib "user32" () As Long
    
    Private Declare Function AppendMenu Lib "user32" _
        Alias "AppendMenuA" ( _
        ByVal hMenu As Long, _
        ByVal uFlags As Long, _
        ByVal uIDNewItem As Long, _
        ByVal lpNewItem As String) As Long
    
    Private Declare Function TrackPopupMenu Lib "user32" ( _
        ByVal hMenu As Long, _
        ByVal wFlags As Long, _
        ByVal x As Long, _
        ByVal y As Long, _
        ByVal nReserved As Long, _
        ByVal hWnd As Long, _
        ByVal lprc As Long) As Long
    
    Private Declare Function DestroyMenu Lib "user32" ( _
        ByVal hMenu As Long) As Long
        
    Private Declare Function GetCursorPos Lib "user32" ( _
        lpPoint As POINTAPI) As Long

#End If

'------------------------------------------
' Estructura POINTAPI
'------------------------------------------

Public Type POINTAPI
    X As Long
    Y As Long
End Type

'------------------------------------------
' Flags avanzados menú
'------------------------------------------

Public Const MF_ENABLED As Long = &H0
Public Const MF_GRAYED As Long = &H1
Public Const MF_DISABLED As Long = &H2

Public Const MF_CHECKED As Long = &H8
Public Const MF_UNCHECKED As Long = &H0

Public Const MF_POPUP As Long = &H10

'------------------------------------------
' Constantes PopupMenu
'------------------------------------------

Public Const MF_STRING As Long = &H0
Public Const MF_SEPARATOR As Long = &H800

Public Const TPM_RETURNCMD As Long = &H100
Public Const TPM_LEFTALIGN As Long = &H0
Public Const TPM_TOPALIGN As Long = &H0

'------------------------------------------
' [SECCIÓN 7] — Timers WinAPI
'------------------------------------------

#If VBA7 Then

    Public Declare PtrSafe Function SetTimer Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal nIDEvent As LongPtr, _
        ByVal uElapse As Long, _
        ByVal lpTimerFunc As LongPtr) As LongPtr

    Public Declare PtrSafe Function KillTimer Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal nIDEvent As LongPtr) As Long

#Else

    Public Declare Function SetTimer Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal nIDEvent As Long, _
        ByVal uElapse As Long, _
        ByVal lpTimerFunc As Long) As Long

    Public Declare Function KillTimer Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal nIDEvent As Long) As Long

#End If

'------------------------------------------
' [SECCIÓN 8] — Ocultar ScrollBars ListView
'------------------------------------------

#If VBA7 Then

    Public Declare PtrSafe Function ShowScrollBar Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal wBar As Long, _
        ByVal bShow As Long) As Long

#Else

    Public Declare Function ShowScrollBar Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal wBar As Long, _
        ByVal bShow As Long) As Long

#End If


'------------------------------------------
' [SECCIÓN 2] — Añadir botones de ventana
'------------------------------------------
Public Sub APIWindowsShow(frm As Object)
    Dim hWndForm As LongPtr
    Dim lngStyle As LongPtr
    
    ' Obtener el handle activo (ventana del UserForm)
    hWndForm = GetActiveWindow()
    If hWndForm = 0 Then
        MsgBox "No se pudo obtener el identificador de ventana del formulario.", vbExclamation
        Exit Sub
    End If
    
    ' Leer el estilo actual y agregar botones
    #If VBA7 Then
        lngStyle = GetWindowLongPtr(hWndForm, GWL_STYLE)
        SetWindowLongPtr hWndForm, GWL_STYLE, lngStyle Or WS_MINIMIZEBOX Or WS_MAXIMIZEBOX
    #Else
        lngStyle = GetWindowLong(hWndForm, GWL_STYLE)
        SetWindowLong hWndForm, GWL_STYLE, lngStyle Or WS_MINIMIZEBOX Or WS_MAXIMIZEBOX
    #End If
    
    ' Redibujar barra de título
    DrawMenuBar hWndForm
End Sub

'------------------------------------------
' [SECCIÓN 3] — Maximizar formulario
'------------------------------------------
Public Sub MaxFrm(frm As Object)
    Dim hWndForm As LongPtr
    hWndForm = GetActiveWindow()
    If hWndForm <> 0 Then ShowWindow hWndForm, SW_MAXIMIZE
End Sub


'------------------------------------------
' [SECCIÓN 4] — Mantener ventana al frente
'------------------------------------------

' Mantiene un formulario (UserForm) visible sobre los demás
Public Sub ForzarEncima(frmHijo As Object)

    Dim hWndHijo As LongPtr

    ' Obtener handle REAL por Caption
    hWndHijo = FindWindowA(vbNullString, frmHijo.Caption)
    
    If hWndHijo = 0 Then
        Debug.Print "No se encontró ventana: " & frmHijo.Caption
        Exit Sub
    End If

    ' Subir en Z-Order (sin topmost)
    SetWindowPos hWndHijo, HWND_TOP, 0, 0, 0, 0, _
        SWP_NOMOVE Or SWP_NOSIZE Or SWP_SHOWWINDOW

End Sub
    
'------------------------------------------------------------------------------------
' [SECCIÓN 5] — Permite redimensionar un formulario (UserForm)
'------------------------------------------------------------------------------------
Public Sub APIWindowResizable(frm As Object)
    On Error Resume Next
    
    Dim hWndForm As LongPtr
    Dim lngStyle As LongPtr
    
    hWndForm = GetActiveWindow()
    If hWndForm = 0 Then Exit Sub
    
    ' Obtener el estilo actual
    #If VBA7 Then
        lngStyle = GetWindowLongPtr(hWndForm, GWL_STYLE)
        ' Agregar WS_THICKFRAME (borde redimensionable)
        SetWindowLongPtr hWndForm, GWL_STYLE, lngStyle Or &H40000
    #Else
        lngStyle = GetWindowLong(hWndForm, GWL_STYLE)
        SetWindowLong hWndForm, GWL_STYLE, lngStyle Or &H40000
    #End If
    
    ' Redibujar barra de título
    DrawMenuBar hWndForm
    
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------------
' [SECCIÓN 6] — PopupMenu API
'------------------------------------------------------------------------------------

'------------------------------------------------------------------------------------
' Muestra un PopupMenu API y devuelve el ID seleccionado
'------------------------------------------------------------------------------------
Public Function ShowPopupMenu(frm As Object, _
                              MenuItems As Variant, _
                              Optional MenuIDs As Variant) As Long

    Dim hMenu As LongPtr
    Dim pt As POINTAPI
    Dim i As Long
    Dim cmd As Long
    
    On Error GoTo ErrHandler

    ' Crear menú
    hMenu = CreatePopupMenu()

    ' Agregar items
    For i = LBound(MenuItems) To UBound(MenuItems)
    
        If MenuItems(i) = "-" Then
        
            AppendMenu hMenu, MF_SEPARATOR, 0, vbNullString
            
        Else
        
            If IsMissing(MenuIDs) Then
                AppendMenu hMenu, MF_STRING, i + 1, CStr(MenuItems(i))
            Else
                AppendMenu hMenu, MF_STRING, CLng(MenuIDs(i)), CStr(MenuItems(i))
            End If
            
        End If
        
    Next i

    ' Obtener posición del mouse
    GetCursorPos pt

    ' Mostrar menú
    cmd = TrackPopupMenu( _
            hMenu, _
            TPM_RETURNCMD Or TPM_LEFTALIGN Or TPM_TOPALIGN, _
            pt.X, _
            pt.Y, _
            0, _
            FindWindowA(vbNullString, frm.Caption), _
            0)

    ' Liberar memoria
    DestroyMenu hMenu

    ' Devolver selección
    ShowPopupMenu = cmd

    Exit Function

ErrHandler:

    If hMenu <> 0 Then DestroyMenu hMenu

End Function

'------------------------------------------------------------------------------------
' PopupMenu avanzado
'
' Estructura:
'
' Array( _
'   Array(Texto, ID, Enabled, Checked), _
'   Array("-"), _
'   Array(Texto, ID) _
' )
'
'------------------------------------------------------------------------------------
Public Function ShowPopupMenuEx(frm As Object, _
                                MenuConfig As Variant) As Long

    Dim hMenu As LongPtr
    Dim pt As POINTAPI
    
    Dim i As Long
    Dim itm As Variant
    
    Dim txt As String
    Dim ID As Long
    
    Dim Enabled As Boolean
    Dim Checked As Boolean
    
    Dim flags As Long
    Dim cmd As Long
    
    On Error GoTo ErrHandler

    '------------------------------------------
    ' Crear menú
    '------------------------------------------
    
    hMenu = CreatePopupMenu()

    '------------------------------------------
    ' Construir menú
    '------------------------------------------
    
    For i = LBound(MenuConfig) To UBound(MenuConfig)
    
        itm = MenuConfig(i)
        
        '------------------------------------------
        ' Separador
        '------------------------------------------
        
        If itm(0) = "-" Then
        
            AppendMenu hMenu, MF_SEPARATOR, 0, vbNullString
            
        Else
        
            txt = itm(0)
            ID = itm(1)
            
            ' Defaults
            Enabled = True
            Checked = False
            
            ' Enabled
            If UBound(itm) >= 2 Then
                Enabled = itm(2)
            End If
            
            ' Checked
            If UBound(itm) >= 3 Then
                Checked = itm(3)
            End If
            
            '------------------------------------------
            ' Flags
            '------------------------------------------
            
            flags = MF_STRING
            
            If Enabled Then
                flags = flags Or MF_ENABLED
            Else
                flags = flags Or MF_GRAYED
            End If
            
            If Checked Then
                flags = flags Or MF_CHECKED
            End If
            
            '------------------------------------------
            ' Agregar item
            '------------------------------------------
            
            AppendMenu hMenu, flags, ID, txt
            
        End If
        
    Next i

    '------------------------------------------
    ' Posición cursor
    '------------------------------------------
    
    GetCursorPos pt

    '------------------------------------------
    ' Mostrar menú
    '------------------------------------------
    
    cmd = TrackPopupMenu( _
            hMenu, _
            TPM_RETURNCMD Or TPM_LEFTALIGN Or TPM_TOPALIGN, _
            pt.X, _
            pt.Y, _
            0, _
            FindWindowA(vbNullString, frm.Caption), _
            0)

    '------------------------------------------
    ' Destruir menú
    '------------------------------------------
    
    DestroyMenu hMenu

    ShowPopupMenuEx = cmd

    Exit Function

ErrHandler:

    If hMenu <> 0 Then DestroyMenu hMenu

End Function

'------------------------------------------
' [SECCIÓN 8] — Ocultar ScrollBars ListView
'------------------------------------------
Public Sub LV_ShowScroll( _
    ByVal lv As MSComctlLib.ListView, _
    Optional ByVal ShowHorizontal As Boolean = True, _
    Optional ByVal ShowVertical As Boolean = True)

    ShowScrollBar lv.hWnd, SB_HORZ, ShowHorizontal
    ShowScrollBar lv.hWnd, SB_VERT, ShowVertical

End Sub

'------------------------------------------
' [FIN DEL MÓDULO APIWindows]
'------------------------------------------


