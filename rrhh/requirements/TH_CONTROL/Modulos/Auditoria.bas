Attribute VB_Name = "Auditoria"
Sub InitialParam_AudNovedad(nmBD As String, nmTB As String, CodNov As String)
Dim db As New CDataAccess
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long
Dim itm As ListItem
Set rs = New ADODB.Recordset

db.Initialize RedDataBase(nmBD)
SQL = "SELECT Detalle_Movimiento, Fecha_Movimiento, Usuario_Movimiento, Nombres_Usuario FROM " & nmTB & " WHERE Codigo_Novedad = " & CodNov & _
            " ORDER BY Id DESC"
            
Set rs = db.ExecuteSQL(SQL)
LsC = rs.Fields.Count
With Auditoria_Novedad.Datos
    .ColumnHeaders.Clear
    .Gridlines = True
    .FullRowSelect = True
    .View = lvwReport
    .LabelEdit = lvwManual
    For j = 0 To LsC - 1
        .ColumnHeaders.Add , rs.Fields(j).Name, rs.Fields(j).Name, 0
    Next j
    .ColumnHeaders("Detalle_Movimiento").Width = 85
    .ColumnHeaders("Fecha_Movimiento").Width = 80
    .ColumnHeaders("Usuario_Movimiento").Width = 85
    .ColumnHeaders("Nombres_Usuario").Width = 150
    
If rs.EOF Then GoTo Final
    .ListItems.Clear
    Do While Not rs.EOF
        Set itm = .ListItems.Add(Text:=Nz(rs.Fields(0).Value, ""))
        For j = 2 To LsC
            itm.ListSubItems.Add Text:=Nz(rs.Fields(j - 1).Value, "")
        Next j
        rs.MoveNext
    Loop

End With
Final:

rs.Close
Set rs = Nothing
db.CloseBD
Auditoria_Novedad.Show
End Sub
