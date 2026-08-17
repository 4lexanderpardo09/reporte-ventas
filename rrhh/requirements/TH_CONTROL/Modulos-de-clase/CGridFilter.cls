VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CGridFilter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mText As MSForms.TextBox
Attribute mText.VB_VarHelpID = -1

Private mGrid As CAdvancedGrid

' =========================================================
' INIT
' =========================================================
Public Sub Initialize( _
    ByRef txt As MSForms.TextBox, _
    ByRef grid As CAdvancedGrid)

    Set mText = txt
    Set mGrid = grid

End Sub

' =========================================================
' FILTRO EN TIEMPO REAL
' =========================================================
Private Sub mText_Change()

    If mGrid Is Nothing Then Exit Sub

    mGrid.ApplyFilters

End Sub

' =========================================================
' LIMPIAR FILTRO CON DOBLE CLICK
' =========================================================
Private Sub mText_DblClick(ByVal Cancel As MSForms.ReturnBoolean)

    mText.Text = vbNullString
    
    If Not mGrid Is Nothing Then
        mGrid.ApplyFilters
    End If

End Sub

Private Sub mText_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, _
                          ByVal Shift As Integer)

    If KeyCode = vbKeyEscape Then
    
        mText.Text = vbNullString
        
        If Not mGrid Is Nothing Then
            mGrid.ApplyFilters
        End If
        
    End If

End Sub

