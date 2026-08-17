VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CGridHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =========================================================
' CGridHeader
' Maneja eventos individuales de headers
' =========================================================

Private WithEvents mLabel As MSForms.Label
Attribute mLabel.VB_VarHelpID = -1

Private mGrid As CAdvancedGrid
Private mColumnIndex As Long

Private mResizeMode As Boolean
Private mResizeStartX As Single
Private mInitialWidth As Single

Private Const RESIZE_MARGIN As Long = 6

' =========================================================
' Inicializar
' =========================================================
Public Sub Initialize( _
    ByRef lbl As MSForms.Label, _
    ByRef grid As CAdvancedGrid, _
    ByVal ColumnIndex As Long)

    Set mLabel = lbl
    Set mGrid = grid

    mColumnIndex = ColumnIndex

End Sub

' =========================================================
' CLICK HEADER
' =========================================================
Private Sub mLabel_Click()

    If mResizeMode Then Exit Sub

    mGrid.HeaderClick mColumnIndex

End Sub

' =========================================================
' DOUBLE CLICK ? AUTOSIZE
' =========================================================
Private Sub mLabel_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    mGrid.AutoSizeColumn mColumnIndex
End Sub

' =========================================================
' MOUSE MOVE
' =========================================================
Private Sub mLabel_MouseMove( _
    ByVal Button As Integer, _
    ByVal Shift As Integer, _
    ByVal X As Single, _
    ByVal Y As Single)

    ' Cursor resize
    If X >= (mLabel.Width - RESIZE_MARGIN) Then

        mLabel.MousePointer = fmMousePointerSizeWE

    Else

        mLabel.MousePointer = fmMousePointerDefault

    End If

    ' Resize activo
    If mResizeMode Then

        mGrid.ResizeColumn _
            mColumnIndex, _
            mInitialWidth + (X - mResizeStartX)

    End If

End Sub

' =========================================================
' MOUSE DOWN
' =========================================================
Private Sub mLabel_MouseDown( _
    ByVal Button As Integer, _
    ByVal Shift As Integer, _
    ByVal X As Single, _
    ByVal Y As Single)

    If X >= (mLabel.Width - RESIZE_MARGIN) Then

        mResizeMode = True

        mResizeStartX = X
        mInitialWidth = mLabel.Width

    End If

End Sub

' =========================================================
' MOUSE UP
' =========================================================
Private Sub mLabel_MouseUp( _
    ByVal Button As Integer, _
    ByVal Shift As Integer, _
    ByVal X As Single, _
    ByVal Y As Single)

    mResizeMode = False

End Sub

