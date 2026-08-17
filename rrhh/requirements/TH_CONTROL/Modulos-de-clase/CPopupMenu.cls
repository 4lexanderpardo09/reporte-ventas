VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CPopupMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =========================================================
' == Clase: CPopupMenu
' == Propósito:
' == Crear PopupMenus dinámicos usando API de Windows
' == para UserForms VBA tipo ERP/Desktop
' =========================================================

' =========================================================
' [SECCIÓN 1] — DECLARACIONES API
' =========================================================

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

    Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr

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
        ByVal X As Long, _
        ByVal Y As Long, _
        ByVal nReserved As Long, _
        ByVal hWnd As Long, _
        ByVal lprc As Long) As Long

    Private Declare Function DestroyMenu Lib "user32" ( _
        ByVal hMenu As Long) As Long

    Private Declare Function GetCursorPos Lib "user32" ( _
        lpPoint As POINTAPI) As Long

    Private Declare Function GetActiveWindow Lib "user32" () As Long

#End If

' =========================================================
' [SECCIÓN 2] — CONSTANTES
' =========================================================

Private Const MF_STRING As Long = &H0
Private Const MF_SEPARATOR As Long = &H800

Private Const MF_ENABLED As Long = &H0
Private Const MF_GRAYED As Long = &H1

Private Const MF_CHECKED As Long = &H8

Private Const TPM_RETURNCMD As Long = &H100
Private Const TPM_LEFTALIGN As Long = &H0
Private Const TPM_TOPALIGN As Long = &H0

' =========================================================
' [SECCIÓN 3] — TYPES
' =========================================================

Private Type POINTAPI
    X As Long
    Y As Long
End Type

' =========================================================
' [SECCIÓN 4] — VARIABLES PRIVADAS
' =========================================================

Private mItems As Collection

' =========================================================
' [SECCIÓN 5] — CICLO DE VIDA
' =========================================================

Private Sub Class_Initialize()

    Set mItems = New Collection

End Sub

Private Sub Class_Terminate()

    Set mItems = Nothing

End Sub

' =========================================================
' [SECCIÓN 6] — AGREGAR ITEMS
' =========================================================

' ---------------------------------------------------------
' Agrega una opción al menú
'
' Caption   -> Texto visible
' ID        -> Identificador único
' Enabled   -> Habilitado / Deshabilitado
' Checked   -> Marcado
' IconPath  -> Preparado para futuras versiones
' ---------------------------------------------------------
Public Sub AddItem(ByVal Caption As String, _
                   ByVal ID As Long, _
                   Optional ByVal Enabled As Boolean = True, _
                   Optional ByVal Checked As Boolean = False, _
                   Optional ByVal IconPath As String = "")

    Dim itm(0 To 4) As Variant

    itm(0) = Caption
    itm(1) = ID
    itm(2) = Enabled
    itm(3) = Checked
    itm(4) = IconPath

    mItems.Add itm

End Sub

' ---------------------------------------------------------
' Agrega separador
' ---------------------------------------------------------
Public Sub AddSeparator()

    Dim itm(0 To 0) As Variant

    itm(0) = "SEPARATOR"

    mItems.Add itm

End Sub

' =========================================================
' [SECCIÓN 7] — UTILIDADES
' =========================================================

' ---------------------------------------------------------
' Limpia menú
' ---------------------------------------------------------
Public Sub Clear()

    Set mItems = New Collection

End Sub

' ---------------------------------------------------------
' Cantidad de items
' ---------------------------------------------------------
Public Property Get Count() As Long

    Count = mItems.Count

End Property

' ---------------------------------------------------------
' Verifica si existe un ID
' ---------------------------------------------------------
Public Function Exists(ByVal ID As Long) As Boolean

    Dim i As Long
    Dim itm As Variant

    For i = 1 To mItems.Count

        itm = mItems(i)

        If UBound(itm) >= 1 Then

            If itm(1) = ID Then

                Exists = True
                Exit Function

            End If

        End If

    Next i

End Function

' ---------------------------------------------------------
' Elimina item por ID
' ---------------------------------------------------------
Public Sub RemoveItem(ByVal ID As Long)

    Dim i As Long
    Dim itm As Variant

    For i = mItems.Count To 1 Step -1

        itm = mItems(i)

        If UBound(itm) >= 1 Then

            If itm(1) = ID Then

                mItems.Remove i
                Exit Sub

            End If

        End If

    Next i

End Sub

' =========================================================
' [SECCIÓN 8] — MOSTRAR POPUPMENU
' =========================================================

' ---------------------------------------------------------
' Muestra el menú contextual
'
' Retorna:
' ID del item seleccionado
' ---------------------------------------------------------
Public Function Show(Optional frm As Object = Nothing) As Long

    Dim hMenu As LongPtr
    Dim pt As POINTAPI

    Dim i As Long
    Dim itm As Variant

    Dim flags As Long
    Dim cmd As Long

    On Error GoTo ErrHandler

    ' -----------------------------------------------------
    ' Crear menú
    ' -----------------------------------------------------
    hMenu = CreatePopupMenu()

    If hMenu = 0 Then Exit Function

    ' -----------------------------------------------------
    ' Construcción dinámica
    ' -----------------------------------------------------
    For i = 1 To mItems.Count

        itm = mItems(i)

        ' -------------------------------------------------
        ' Separador
        ' -------------------------------------------------
        If itm(0) = "SEPARATOR" Then

            AppendMenu hMenu, MF_SEPARATOR, 0, vbNullString

        Else

            flags = MF_STRING

            ' ---------------------------------------------
            ' Enabled / Disabled
            ' ---------------------------------------------
            If itm(2) Then
                flags = flags Or MF_ENABLED
            Else
                flags = flags Or MF_GRAYED
            End If

            ' ---------------------------------------------
            ' Checked
            ' ---------------------------------------------
            If itm(3) Then
                flags = flags Or MF_CHECKED
            End If

            ' ---------------------------------------------
            ' Crear item
            ' ---------------------------------------------
            AppendMenu hMenu, flags, itm(1), itm(0)

        End If

    Next i

    ' -----------------------------------------------------
    ' Obtener posición del mouse
    ' -----------------------------------------------------
    GetCursorPos pt

    ' -----------------------------------------------------
    ' Mostrar menú
    ' -----------------------------------------------------
    cmd = TrackPopupMenu( _
            hMenu, _
            TPM_RETURNCMD Or TPM_LEFTALIGN Or TPM_TOPALIGN, _
            pt.X, _
            pt.Y, _
            0, _
            GetActiveWindow(), _
            0)

    ' -----------------------------------------------------
    ' Liberar memoria
    ' -----------------------------------------------------
    DestroyMenu hMenu

    ' -----------------------------------------------------
    ' Retorno
    ' -----------------------------------------------------
    Show = cmd

    Exit Function

' =========================================================
' [ERRORES]
' =========================================================
ErrHandler:

    If hMenu <> 0 Then
        DestroyMenu hMenu
    End If

    Show = 0

End Function

