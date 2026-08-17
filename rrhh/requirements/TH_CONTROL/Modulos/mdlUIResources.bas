Attribute VB_Name = "mdlUIResources"
Option Explicit

' =========================================================
' LOAD CONTROL ICON
' Carga iconos dinámicamente en cualquier control compatible
' =========================================================
Public Function LoadControlIcon( _
    ByRef ctrl As Object, _
    ByVal IconName As String, _
    Optional ByVal Extension As String = "jpg") As Boolean

    Dim FullPath As String

    On Error GoTo ErrHandler

    ' =====================================================
    ' CONSTRUIR RUTA
    ' =====================================================
    FullPath = RedImageBase("cmdIcos") & "\" & _
               IconName & "." & Extension

    ' =====================================================
    ' VALIDAR EXISTENCIA
    ' =====================================================
    If Dir(FullPath) = "" Then Exit Function

    ' =====================================================
    ' CARGAR IMAGEN
    ' =====================================================
    Set ctrl.Picture = LoadPicture(FullPath)

    LoadControlIcon = True

    Exit Function

ErrHandler:

    LoadControlIcon = False

End Function

