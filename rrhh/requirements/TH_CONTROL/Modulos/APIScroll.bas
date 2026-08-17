Attribute VB_Name = "APIScroll"
#If VBA7 Then

    Public Declare PtrSafe Function GetScrollPos Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal nBar As Long) As Long

#Else

    Public Declare Function GetScrollPos Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal nBar As Long) As Long

#End If

Public Const SB_HORZ As Long = 0

Public Sub SyncHeaders( _
    ByRef lv As MSComctlLib.ListView, _
    ByRef fraHeaders As MSForms.Frame)

    Dim scrollX As Long
    Dim ctrl As Control
    Dim posX As Double
    Dim i As Long

    ' Obtener scroll horizontal
    scrollX = GetScrollPos(lv.hWnd, SB_HORZ)

    ' Posición inicial compensando scroll
    posX = -scrollX

    ' Reposicionar headers
    i = 1

    For Each ctrl In fraHeaders.controls

        If TypeName(ctrl) = "Label" Then

            ctrl.Left = posX

            ' Tomar ancho REAL del ColumnHeader
            posX = posX + lv.ColumnHeaders(i).Width

            i = i + 1

            If i > lv.ColumnHeaders.Count Then Exit For

        End If

    Next ctrl

End Sub
