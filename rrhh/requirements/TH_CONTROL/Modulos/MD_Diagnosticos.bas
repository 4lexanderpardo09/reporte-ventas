Attribute VB_Name = "MD_Diagnosticos"
'-------------------------------------------'
'Cargar encabezados de diagnosticos
'-------------------------------------------'
Sub EncDiagnosticosINC()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TBcat_DiagnosticosINC"
    
rs.Open SQL, Cnn_Catalogos, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count
    
With BD_DiagnosticosINC.Datos
    .ListItems.Clear
    .ColumnHeaders.Clear
    .Gridlines = True
    .FullRowSelect = True
    .View = lvwReport
        
    For j = 0 To LsC - 1
        .ColumnHeaders.Add , , rs.Fields(j).Name, 100
    Next j
    
    .ColumnHeaders(1).Width = 0
    .ColumnHeaders(2).Width = 80
    .ColumnHeaders(3).Width = 200
    .ColumnHeaders(4).Width = 200
    
End With
    
rs.Close
Cnn_Catalogos.Close
Set Cnn_Catalogos = Nothing
Set rs = Nothing

End Sub

'-------------------------------------------'
'Cargar datos de diagnosticos
'-------------------------------------------'
Sub CargarDiagnosticosINC()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsR As Long, LsC As Long, i As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
SQL = "SELECT * FROM TBcat_DiagnosticosINC"

rs.Open SQL, Cnn_Catalogos, adOpenKeyset, adLockPessimistic

If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count

If LsR = 0 Then GoTo Final

With BD_DiagnosticosINC.Datos
    .ListItems.Clear
    For i = 1 To LsR
        rs.MoveFirst
        rs.Move i - 1
        Set itm = .ListItems.Add(Text:=rs.Fields(0).Value)
        For j = 2 To LsC
            If IsNull(rs.Fields(j - 1).Value) Then
                tm.ListSubItems.Add Text:=""
            Else
                itm.ListSubItems.Add Text:=rs.Fields(j - 1).Value
            End If
        Next j
    Next i
End With

rs.Close
Set rs = Nothing

Exit Sub
Final:

rs.Close
Set rs = Nothing

End Sub

'-------------------------------------------'
'Aplicar filtro de diagnosticos
'-------------------------------------------'
Sub BuscarDiagnosticosINC()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String
Dim FiltrosCampos As Variant, FiltrosValores As Variant


Set rs = New Recordset
SQL = "SELECT * FROM TBcat_DiagnosticosINC"

rs.Open SQL, Cnn_Catalogos, adOpenKeyset, adLockPessimistic

FiltrosCampos = Array("Codigo_Diagnostico", "Nombre_Diagnostico")
FiltrosValores = Array(BD_DiagnosticosINC.Cod_Dso, BD_DiagnosticosINC.Nm_Dso)

Call FiltrarRecordsetEnListView(rs, BD_DiagnosticosINC.Datos, FiltrosCampos, FiltrosValores, False)

rs.Close
Set rs = Nothing

End Sub
