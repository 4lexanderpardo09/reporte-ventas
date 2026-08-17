Attribute VB_Name = "MD_Incapacidades"
'-------------------------------------------'
'Cargar encabezado de Incapacidades
'-------------------------------------------'
Sub EncIncapacidades()
Call BD_ConectarIncapacidades
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset

'sql = "SELECT Codigo_Novedad, Fecha_Registro, Cedula, Nombres, Eps, Tipo_Incapacidad, Dias, Fecha_Inicial, Fecha_Final, " & _
'            "Prorroga, Regional, Empresa, Cargo, Cod_Diagnostico, Detalle_Diagnostico, Observacion, Mes_Año, Usuario_Registro " & _
'            "FROM TB_incapacidades ORDER BY ID DESC"
            
SQL = "SELECT * FROM TB_incapacidades"
    
rs.Open SQL, Cnn_Incapacidades, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count
    
With BD_Incapacidades.Datos
    .ListItems.Clear
    .ColumnHeaders.Clear
    .Gridlines = True
    .FullRowSelect = True
    .View = lvwReport
    .LabelEdit = lvwManual
            
    For j = 0 To LsC - 1
        .ColumnHeaders.Add , rs.Fields(j).Name, rs.Fields(j).Name, 100
    Next j

    On Error Resume Next
    .ColumnHeaders("Id").Width = 0
    .ColumnHeaders("Codigo_Novedad").Width = 70
    .ColumnHeaders("Fecha_Registro").Width = 60
    .ColumnHeaders("Cedula").Width = 70
    .ColumnHeaders("Nombres").Width = 180
    .ColumnHeaders("EPS").Width = 160
    .ColumnHeaders("Tipo_Incapacidad").Width = 110
    .ColumnHeaders("Dias").Width = 30
    .ColumnHeaders("Fecha_Inicial").Width = 65
    .ColumnHeaders("Fecha_Final").Width = 65
    .ColumnHeaders("Prorroga").Width = 45
    On Error GoTo 0

End With
    
    
rs.Close
Set rs = Nothing
Cnn_Incapacidades.Close

End Sub

'-------------------------------------------'
'Cargar datos de Incapacidades
'-------------------------------------------'
Sub CargarIncapacidades()
Dim db As New CDataAccess
Dim rs As ADODB.Recordset
Dim SQL As String, rtaCnn As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

rtaCnn = RedDataBase("BD_Incapacidades")

If rtaCnn = "Conection Error" Then
    MsgBox "Err. Data Base Off", vbCritical, "Usuario"
    Exit Sub
End If

db.Initialize rtaCnn

'sql = "SELECT Codigo_Novedad, Fecha_Registro, Cedula, Nombres, Eps, Tipo_Incapacidad, Dias, Fecha_Inicial, Fecha_Final, " & _
'            "Prorroga, Regional, Empresa, Cargo, Cod_Diagnostico, Detalle_Diagnostico, Observacion, Mes_Año, Usuario_Registro " & _
'            "FROM TB_incapacidades ORDER BY ID DESC"

SQL = "SELECT * FROM TB_incapacidades ORDER BY ID DESC"

Set rs = db.ExecuteSQL(SQL)

If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With BD_Incapacidades.Datos
    .ListItems.Clear
    
    Do While Not rs.EOF
        Set itm = .ListItems.Add(Text:=Nz(rs.Fields(0).Value, ""))
        For j = 2 To LsC
            itm.ListSubItems.Add Text:=Nz(rs.Fields(j - 1).Value, "")
        Next j
        rs.MoveNext
    Loop

End With

BD_Incapacidades.Active_SQL = SQL
BD_Incapacidades.TotalReg.Caption = LsR
rs.Close
Set rs = Nothing
db.CloseBD

Exit Sub
Final:

BD_Incapacidades.Active_SQL = SQL
BD_Incapacidades.TotalReg.Caption = LsR
rs.Close
Set rs = Nothing
db.CloseBD


End Sub

'-------------------------------------------'
'Registrar datos de Incapacidades
'-------------------------------------------'
Sub RegistroIncapacidades(ByVal cNov As String)
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim SQL As String, buscar As String, EPS As String, Pro As String, Region As String, Emp As String
    Dim Car As String, doc As String, Est As String, MesAño As String, Radco As String, feRadco As Variant
    Dim cmp As Variant, vls As Variant
    
    Application.ScreenUpdating = False
    ' --- Buscar valores
    With Registro_Incapacidades
        
        If .Prorroga.Value = True Then Pro = "SI" Else Pro = "NO"
        EPS = CDA_BuscarValores("BD_Empleados", "TB_AfiliacionEmpleados", .Cedula, "Numero_Documento", "Entidad_Salud")
        Region = CDA_BuscarValores("BD_Empleados", "TB_ContratosEmpleados", .Cedula, "Numero_Documento", "Centro_Trabajo")
        Emp = CDA_BuscarValores("BD_Empleados", "TB_ContratosEmpleados", .Cedula, "Numero_Documento", "Empresa")
        Car = CDA_BuscarValores("BD_Empleados", "TB_ContratosEmpleados", .Cedula, "Numero_Documento", "Cargo")
        MesAño = UCase(Format(.FechaIn, "MMMM")) & " / " & Year(.FechaIn)
    End With
    db.CloseBD
    
    db.Initialize RedDataBase("BD_Incapacidades")
    db.TableName = "TB_Incapacidades"
    
    With Registro_Incapacidades
    
        Call Usuario_Activo
        
        If .Dias.Value <= 2 Then
            doc = "PATRONO"
            Radco = "INCAPACIDAD A CARGO DEL EMPLEADOR"
            feRadco = Now
            Est = "PATRONO"
        Else
            doc = "PENDIENTE"
            Radco = vbNullString
            feRadco = Now
            Est = "PENDIENTE"
        End If
        
        cmp = Array("Codigo_Novedad", "Fecha_Registro", "Cedula", "Nombres", "EPS", "Tipo_Incapacidad", "Dias", "Fecha_Inicial", "Fecha_Final", _
        "Prorroga", "Regional", "Empresa", "Cargo", "Cod_Diagnostico", "Detalle_Diagnostico", "Observacion", "Documentacion", "Radicado", _
        "Fecha_Radicado", "Estado_Incapacidad", "Tipo_Novedad", "Estado_Novedad", "Mes_Año", "Valor_Patrono", "Valor_Entidad", "Valor_Pago_Entidad", _
        "Fecha_Modifica", "Usuario_Registro", "Usuario_Modifica")
    
        vls = Array(cNov, Now, Registro_Incapacidades.Cedula, Registro_Incapacidades.Nombre, EPS, Registro_Incapacidades.TipInca, Registro_Incapacidades.Dias, _
        CDate(Registro_Incapacidades.FechaIn), CDate(Registro_Incapacidades.FechaFn), Pro, Region, Emp, Car, Registro_Incapacidades.Diagnostico, _
        Registro_Incapacidades.NmDiagnostico, Registro_Incapacidades.Concepto, doc, Radco, feRadco, Est, "INCAPACIDAD", "A", MesAño, 0, 0, 0, Now, _
        PublicVariants_UsuarioActivo, PublicVariants_UsuarioActivo)
    
    
    End With
    
    db.InsertRecord cmp, vls
    
    
    ' ---- Auditoria Movimiento
        Call Auditotia_Movimientos("BASE_DATOS", "NUEVO", "BD_Incapacidades", "Auditoria_Incapacidades", PublicVariants_CodigoUnico)
    ' --- Fin Auditoria Movimiento
    
    Application.ScreenUpdating = True
    
    MsgBox cNov & " - Incapacidad registrada correctamente.", vbInformation, "Usuario"
    
    Set rs = Nothing
    db.CloseBD

End Sub

'-------------------------------------------------------------'
'Cargar Listas desplegables Us BD_Incapacidades
'-------------------------------------------------------------'
Sub ListasIncapacidades()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' REGIONAL
SQL = "SELECT  Regional FROM TBcat_Regional ORDER BY Regional"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Incapacidades.Regional
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close

''' FILTRO POR
SQL = "SELECT  Filtro_Por FROM TBcat_FiltroPor ORDER BY Filtro_Por"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Incapacidades.FiltroPor
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
    .Value = "CEDULA"
End With

rs.Close

''' EMPRESA
SQL = "SELECT  Nombre_Empresa FROM TBcat_Empresas ORDER BY Nombre_Empresa"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Incapacidades.Empresa
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close

''' TIPO DE INCAPACIDAD
SQL = "SELECT  Tipo_Incapacidad FROM TBcat_TipIncapacidad ORDER BY Tipo_Incapacidad"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Incapacidades.TipoIncapacidad
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close
Cnn_Catalogos.Close
Set rs = Nothing
End Sub

'---------------------------------------------------------------'
'Cargar Listas desplegables Us Registro_Incapacidades
'---------------------------------------------------------------'
Sub Listas_RegIncapacidades()
Call BD_ConectarCatalogos

Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' REGIONAL
SQL = "SELECT  Tipo_Incapacidad FROM TBcat_TipIncapacidad ORDER BY Tipo_Incapacidad"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Registro_Incapacidades.TipInca
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close
Set rs = Nothing
Cnn_Catalogos.Close

End Sub

'---------------------------------------------------------------'
'Cargar Listas desplegables Us Detalle_Incapacidades
'---------------------------------------------------------------'

Sub Listas_DetalleIncapacidades()
Call BD_ConectarCatalogos

Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' Documentacion
SQL = "SELECT  Doc_Incapacidad FROM TBcat_DocIncapacidad ORDER BY Doc_Incapacidad ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Incapacidades.Documentacion
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close


''' Estado Incapacidad
SQL = "SELECT  Estado_Incapacidad FROM TBcat_EstadoIncapacidad ORDER BY Estado_Incapacidad ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Incapacidades.Estado_Incapacidad
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With



rs.Close
Set rs = Nothing
Cnn_Catalogos.Close

End Sub

'---------------------------------------'
'Aplicar Filtro de incapacidades
'---------------------------------------'
Sub FiltrarIncapacidades()

' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("INCAPACIDADES", "CONSULTA")
    If Not ActivePerm.ActivoPermiso("FILTROS") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

Dim db As New CDataAccess
Dim rs As ADODB.Recordset
Dim SQL As String, FtoCampo As String
Dim FeIn As Variant, FeFn As Variant
Dim filtros(0 To 1) As Variant
Dim FilCampos As Variant, FilValores As Variant

db.Initialize RedDataBase("BD_Incapacidades")

SQL = BD_Incapacidades.Active_SQL.Value
Set rs = db.ExecuteSQL(SQL)

Select Case BD_Incapacidades.FiltroPor.Value
Case "CEDULA"
    FtoCampo = "Cedula"
Case "CODIGO"
    FtoCampo = "Codigo_Novedad"
Case "NOMBRES"
    FtoCampo = "Nombres"
Case "NOVEDAD"
    FtoCampo = "Nom_Novedad"
Case "CARGO"
    FtoCampo = "Cargo"
End Select

With BD_Incapacidades
    FeIn = .FechaIn
    FeFn = .FechaFn
End With

FilCampos = Array("Regional", "Empresa", "Tipo_Incapacidad", FtoCampo)
With BD_Incapacidades
    FilValores = Array(.Regional, .Empresa, .TipoIncapacidad, .NmTipoFiltro)
End With

Call FiltrarRecordsetEnListView(rs, BD_Incapacidades.Datos, FilCampos, FilValores, False, FeIn, FeFn, "Fecha_Inicial")

rs.Close
Set rs = Nothing
db.CloseBD

Final:

End Sub

'--------------------------------------------------'
'Cargar datos a la Us Detalle_Incapacidades
'--------------------------------------------------'
Sub CargarDatos_DetalleIncapacidades(ByRef cNvd As String)

' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("INCAPACIDADES", "MODIFICACION", "BASICOS")
    If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion

Dim db As New CDataAccess
Dim rs As ADODB.Recordset
Dim SQL As String, NvdCode As String

db.Initialize RedDataBase("BD_Incapacidades")
db.TableName = "TB_Incapacidades"

'With BD_Incapacidades.Datos
'    If .ColumnHeaders(1) = "Codigo_Novedad" Then NvdCode = "'" & .ListItems(.SelectedItem.Index) & "'" Else _
'    NvdCode = "'" & .ListItems(.SelectedItem.Index).ListSubItems((.ColumnHeaders("Codigo_Novedad").Index) - 1) & "'"
'End With

Set rs = db.SelectQuery("Codigo_Novedad", cNvd)

Call CargarDatosEnContenedor(rs, Detalle_Incapacidades.Paginas.Pages("Basicos"), False)
Call CargarDatosEnContenedor(rs, Detalle_Incapacidades.Paginas.Pages("Radicacion"), False)
Call CargarDatosEnContenedor(rs, Detalle_Incapacidades.Paginas.Pages("Contabilidad"), False)

With rs
    ' Especiales
    If .Fields("Documentacion") = "PATRONO" And _
        .Fields("Estado_Incapacidad") = "PATRONO" Then
        Detalle_Incapacidades.Documentacion.Locked = True
        Detalle_Incapacidades.Radicado.Locked = True
        Detalle_Incapacidades.Estado_Incapacidad.Locked = True
        Detalle_Incapacidades.BtnActualizar.Locked = True
    Else
        Detalle_Incapacidades.Documentacion.Locked = False
        Detalle_Incapacidades.Radicado.Locked = False
        Detalle_Incapacidades.Estado_Incapacidad.Locked = False
        Detalle_Incapacidades.BtnActualizar.Locked = False
    End If
End With

Call Cargar_CadIncapacidades(cNvd)
Call Cargar_DocIncapacidades(cNvd)

    With Detalle_Incapacidades
        Call CargarIconosDesdeRuta(.icoList, RedImageBase("IC_Empleados") & "\", 25, 25, ".jpg")
        .docData.SmallIcons = .icoList
        LoadDocNovedades rs.Fields("Codigo_Novedad"), rs.Fields("Cedula"), .docData, True
        .Show vbModeless
        .Top = (Application.Height / 2) - (.Height / 2)
        .Left = (Application.Width / 2) - (.Width / 2)
        
        DoEvents
        
        ForzarEncima Detalle_Incapacidades
        
    End With
    rs.Close
    Set rs = Nothing
    db.CloseBD
Final:
End Sub

'------------------------------------------------------------------------'
'Cargar datos para modificar en la Us Registro_Incapacidades
'------------------------------------------------------------------------'
Sub Cargar_IncModificar()
PublicVariants_TipoRegistro = "Modificar"

With Registro_Incapacidades
    .Cedula = Detalle_Incapacidades.Cedula
    .Nombre = Detalle_Incapacidades.Nombres
    .TipInca = Detalle_Incapacidades.Tipo_Incapacidad
    .FechaIn = Detalle_Incapacidades.Fecha_Inicial
    .Dias = Detalle_Incapacidades.Dias
    .FechaFn = Detalle_Incapacidades.Fecha_Final
    .Diagnostico = Detalle_Incapacidades.Cod_Diagnostico
    .NmDiagnostico = Detalle_Incapacidades.Detalle_Diagnostico
    .Concepto = Detalle_Incapacidades.Observacion
    
    If Detalle_Incapacidades.Prorroga = "SI" Then .Prorroga.Value = True Else .Prorroga.Value = False
    
    .TipInca.SetFocus
    .Cedula.Locked = True
    .Nombre.Locked = True
    .BtnEmpleados.Locked = True
    .BtnRegistro.Caption = "Modificar"
    .Show
End With

End Sub

'-------------------------------------------'
'Modificar datos de Incapacidades
'-------------------------------------------'
Sub ModificarIncapacidades()

Dim db As New CDataAccess
Dim SQL As String, buscar As String, EPS As String, Pro As String, Region As String, Emp As String, CodNv As String
Dim Car As String, doc As String, Est As String, MesAño As String, Radco As String, feRadco As Variant
Dim cmp As Variant, vls As Variant

db.Initialize RedDataBase("BD_Incapacidades")
db.TableName = "TB_Incapacidades"
CodNv = Detalle_Incapacidades.Codigo_Novedad
 
Application.ScreenUpdating = False

If Registro_Incapacidades.Prorroga.Value = True Then Pro = "SI" Else Pro = "NO"

' --- Procedimientos especiales

With Registro_Incapacidades

    Call Usuario_Activo
    
    If .Dias.Value <= 2 Then
        doc = "PATRONO"
        Radco = "INCAPACIDAD A CARGO DEL EMPLEADOR"
        feRadco = Now
        Est = "PATRONO"
    Else
        doc = "PENDIENTE"
        Radco = "."
        feRadco = Now
        Est = "PENDIENTE"
    End If
    
    
  If Detalle_Incapacidades.Radicado = "INCAPACIDAD A CARGO DEL EMPLEADOR" And _
                Registro_Incapacidades.Dias.Value > 2 Then
                    doc = "PENDIENTE"
                    Radco = "."
                    feRadco = Now
                    Est = "PENDIENTE"
                    
                    With Detalle_Incapacidades
                        .Documentacion.Value = "PENDIENTE"
                        .Radicado.Value = ""
                        Estado_Incapacidad.Value = "PENDIENTE"
                        .Documentacion.Locked = False
                        .Radicado.Locked = False
                        Estado_Incapacidad.Locked = False
                    End With
    ElseIf (Detalle_Incapacidades.Radicado = "" Or Detalle_Incapacidades.Radicado = ".") And Registro_Incapacidades.Dias.Value <= 2 Then
                        doc = "PATRONO"
                        Radco = "INCAPACIDAD A CARGO DEL EMPLEADOR"
                        feRadco = Now
                        Est = "PATRONO"
                        
                        With Detalle_Incapacidades
                            .Documentacion.Value = "PATRONO"
                            .Radicado.Value = "INCAPACIDAD A CARGO DEL EMPLEADOR"
                            .Estado_Incapacidad.Value = "PATRONO"
                            .Documentacion.Locked = True
                            .Radicado.Locked = True
                            .Estado_Incapacidad.Locked = True
                        End With
    End If
        
    MesAño = UCase(Format(Registro_Incapacidades.FechaIn, "MMMM")) & " / " & Year(Registro_Incapacidades.FechaIn)
    
    cmp = Array("Tipo_Incapacidad", "Dias", "Fecha_Inicial", "Fecha_Final", "Prorroga", "Cod_Diagnostico", "Detalle_Diagnostico", "Observacion", "Mes_Año", _
    "Fecha_Modifica", "Usuario_Modifica", "Documentacion", "Radicado", "Fecha_Radicado", "Estado_Incapacidad")

    vls = Array(Registro_Incapacidades.TipInca, Registro_Incapacidades.Dias, CDate(Registro_Incapacidades.FechaIn), CDate(Registro_Incapacidades.FechaFn), _
    Pro, Registro_Incapacidades.Diagnostico, Registro_Incapacidades.NmDiagnostico, Registro_Incapacidades.Concepto, MesAño, Now, PublicVariants_UsuarioActivo, _
    doc, Radco, feRadco, Est)
End With

'--- Modificar la novedad
db.UpdateRecord cmp, vls, "Codigo_Novedad", CodNv


''' Modificar la Us Detalle_Incapacidades
With Detalle_Incapacidades
    .Tipo_Incapacidad = Registro_Incapacidades.TipInca
    .Dias = Registro_Incapacidades.Dias
    .Fecha_Inicial = CDate(Registro_Incapacidades.FechaIn)
    .Fecha_Final = CDate(Registro_Incapacidades.FechaFn)
    .Prorroga = Pro
    .Cod_Diagnostico = Registro_Incapacidades.Diagnostico
    .Detalle_Diagnostico = Registro_Incapacidades.NmDiagnostico
    .Observacion = Registro_Incapacidades.Concepto
    .Mes_Año = MesAño
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Incapacidades", "Auditoria_Incapacidades", CodNv)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox CodNv & " - Incapacidad modificada correctamente.", vbInformation, "Usuario"

db.CloseBD
Unload Registro_Incapacidades

End Sub

'-------------------------------------------'
'Eliminar Incapacidades
'-------------------------------------------'
Sub EliminarIncapacidades()
Dim db As New CDataAccess
Dim CodNv As String

CodNv = Detalle_Incapacidades.Codigo_Novedad

db.Initialize RedDataBase("BD_Incapacidades")

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "ELIMINAR", "BD_Incapacidades", "Auditoria_Incapacidades", CodNv)
' --- Fin Auditoria Movimiento

db.TableName = "TB_Incapacidades"
db.DeleteRecord "Codigo_Novedad", CodNv  '---> Elimina la novedad de la base de datos

db.TableName = "TB_DocIncapacidades"
db.DeleteRecord "Codigo_Novedad", CodNv '---> Elimina los registros de la documentacion

db.TableName = "TB_ContIncapacidades"
db.DeleteRecord "Codigo_Novedad", CodNv '---> Elimina los registros de la contabilidad

MsgBox CodNv & " - Incapacidad Eliminada correctamente.", vbInformation, "Usuario"

Set rs = Nothing
db.CloseBD
End Sub

'-----------------------------------------------------------------------'
'Cargar encabezado de la documentacion de incapacidades
'-----------------------------------------------------------------------'
Sub Enc_DocIncapacidades()
Call BD_ConectarIncapacidades
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_DocIncapacidades WHERE 1 = 1 "
    
rs.Open SQL, Cnn_Incapacidades, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count
    
With Detalle_Incapacidades.RnDataBase
    .ListItems.Clear
    .ColumnHeaders.Clear
    .Gridlines = True
    .FullRowSelect = True
    .View = lvwReport
    .LabelEdit = lvwManual
            
If rs.EOF Then GoTo Final
            
    For j = 0 To LsC - 1
        .ColumnHeaders.Add , rs.Fields(j).Name, rs.Fields(j).Name, 100
    Next j

    .ColumnHeaders("Id").Width = 0
    .ColumnHeaders("Cedula").Width = 0
    .ColumnHeaders("Nombres").Width = 0
    .ColumnHeaders("Codigo_Novedad").Width = 0
    .ColumnHeaders("Fecha_Registro").Width = 70
    .ColumnHeaders("Documentacion").Width = 80
    .ColumnHeaders("Radicado").Width = 80
    .ColumnHeaders("Estado_Incapacidad").Width = 100
    .ColumnHeaders("Regional").Width = 0
    .ColumnHeaders("Empresa").Width = 0
    .ColumnHeaders("Tipo_Incapacidad").Width = 0
    .ColumnHeaders("Usuario_Registro").Width = 70

End With
Final:
    
rs.Close
Set rs = Nothing
Cnn_Incapacidades.Close
End Sub

'-----------------------------------------------------------------------'
'Registrar datos de la documentacion de incapacidades
'-----------------------------------------------------------------------'
Sub Registrar_DocIncapacidades()
Dim db As New CDataAccess
Dim Cnv As String
Dim cmp As Variant, vls As Variant

db.Initialize RedDataBase("BD_Incapacidades")
db.TableName = "TB_DocIncapacidades"

Call Usuario_Activo

'--- Base de datos --> Documentacion de incapacidades
cmp = Array("Cedula", "Nombres", "Codigo_Novedad", "Fecha_Registro", "Documentacion", "Radicado", "Estado_Incapacidad", "Regional", "Empresa", _
"Tipo_Incapacidad", "Usuario_Registro")

vls = Array(Detalle_Incapacidades.Cedula, Detalle_Incapacidades.Nombres, Detalle_Incapacidades.Codigo_Novedad, Now, Detalle_Incapacidades.Documentacion, _
Detalle_Incapacidades.Radicado, Detalle_Incapacidades.Estado_Incapacidad, Detalle_Incapacidades.Regional, Detalle_Incapacidades.Empresa, Detalle_Incapacidades.Tipo_Incapacidad, _
PublicVariants_UsuarioActivo)

db.InsertRecord cmp, vls

' --- Base de datos --> Incapacidades
Cnv = Detalle_Incapacidades.Codigo_Novedad
db.TableName = "TB_Incapacidades"

cmp = Array("Documentacion", "Radicado", "Fecha_Radicado", "Estado_Incapacidad", "Fecha_Modifica", "Usuario_Modifica")

vls = Array(Detalle_Incapacidades.Documentacion, Detalle_Incapacidades.Radicado, Now, Detalle_Incapacidades.Estado_Incapacidad, Now, PublicVariants_UsuarioActivo)

db.UpdateRecord cmp, vls, "Codigo_Novedad", Cnv

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Incapacidades", "Auditoria_Incapacidades", Detalle_Incapacidades.Codigo_Novedad)
' --- Fin Auditoria Movimiento

db.CloseBD
MsgBox "El estado de radicacion fue actualizado correctamente", vbInformation, "Usuario"

End Sub

'-----------------------------------------------------------------------'
'Cargar datos de la documentacion de incapacidades
'-----------------------------------------------------------------------'
Sub Cargar_DocIncapacidades(Cnv As String)
Dim db As New CDataAccess
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

db.Initialize RedDataBase("BD_Incapacidades")
SQL = "SELECT * FROM TB_DocIncapacidades WHERE Codigo_Novedad = '" & Cnv & "' ORDER BY Id DESC"

Set rs = db.ExecuteSQL(SQL)
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With Detalle_Incapacidades.RnDataBase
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

Set rs = Nothing
db.CloseBD
End Sub


'-----------------------------------------------------------------------'
'Registrar datos de la contabilidad de incapacidades
'-----------------------------------------------------------------------'
Sub Registrar_CadIncapacidades()
Dim db As New CDataAccess
Dim Cnv As String
Dim cmp As Variant, vls As Variant

db.Initialize RedDataBase("BD_Incapacidades")
db.TableName = "TB_ContIncapacidades"

Call Usuario_Activo

' --- Base de datos --> Contabilidad de incapacidades

If Detalle_Incapacidades.Fecha_Pago <> "" Then
    cmp = Array("Cedula", "Nombres", "Codigo_Novedad", "Fecha_Registro", "Nom_Novedad", "Nom_Documento_Liq", "Valor_Patrono", "Valor_Entidad", "Fecha_Pago", _
    "Valor_Pago_Entidad", "Nota_Pago", "Nota_Cruce", "Regional", "Empresa", "Tipo_Incapacidad", "Usuario_Registro")

    vls = Array(Detalle_Incapacidades.Cedula, Detalle_Incapacidades.Nombres, Detalle_Incapacidades.Codigo_Novedad, Now, Detalle_Incapacidades.Nom_Novedad, _
    Detalle_Incapacidades.Nom_Documento_Liq, Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Patrono), Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Entidad), _
    Now, Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Pago_Entidad), Detalle_Incapacidades.Nota_Pago, Detalle_Incapacidades.Nota_Cruce, Detalle_Incapacidades.Regional, _
    Detalle_Incapacidades.Empresa, Detalle_Incapacidades.Tipo_Incapacidad, PublicVariants_UsuarioActivo)
    
Else
    cmp = Array("Cedula", "Nombres", "Codigo_Novedad", "Fecha_Registro", "Nom_Novedad", "Nom_Documento_Liq", "Valor_Patrono", "Valor_Entidad", _
    "Valor_Pago_Entidad", "Nota_Pago", "Nota_Cruce", "Regional", "Empresa", "Tipo_Incapacidad", "Usuario_Registro")

    vls = Array(Detalle_Incapacidades.Cedula, Detalle_Incapacidades.Nombres, Detalle_Incapacidades.Codigo_Novedad, Now, Detalle_Incapacidades.Nom_Novedad, _
    Detalle_Incapacidades.Nom_Documento_Liq, Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Patrono), Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Entidad), _
    Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Pago_Entidad), Detalle_Incapacidades.Nota_Pago, Detalle_Incapacidades.Nota_Cruce, Detalle_Incapacidades.Regional, _
    Detalle_Incapacidades.Empresa, Detalle_Incapacidades.Tipo_Incapacidad, PublicVariants_UsuarioActivo)
End If
db.InsertRecord cmp, vls

Cnv = Detalle_Incapacidades.Codigo_Novedad
db.TableName = "TB_Incapacidades"


'--- Base de datos --> Incapacidades

If Detalle_Incapacidades.Fecha_Pago <> "" Then
    cmp = Array("Nom_Novedad", "Nom_Documento_Liq", "Valor_Patrono", "Valor_Entidad", "Fecha_Pago", "Valor_Pago_Entidad", "Nota_Pago", "Nota_Cruce", "Fecha_Modifica", "Usuario_Modifica")

    vls = Array(Detalle_Incapacidades.Nom_Novedad, Detalle_Incapacidades.Nom_Documento_Liq, Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Patrono), Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Entidad), _
    Now, Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Pago_Entidad), Detalle_Incapacidades.Nota_Pago, Detalle_Incapacidades.Nota_Cruce, Now, PublicVariants_UsuarioActivo)
    
Else
    cmp = Array("Nom_Novedad", "Nom_Documento_Liq", "Valor_Patrono", "Valor_Entidad", "Valor_Pago_Entidad", "Nota_Pago", "Nota_Cruce", "Fecha_Modifica", "Usuario_Modifica")

    vls = Array(Detalle_Incapacidades.Nom_Novedad, Detalle_Incapacidades.Nom_Documento_Liq, Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Patrono), Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Entidad), _
    Funcion_FormatGeneral(Detalle_Incapacidades.Valor_Pago_Entidad), Detalle_Incapacidades.Nota_Pago, Detalle_Incapacidades.Nota_Cruce, Now, PublicVariants_UsuarioActivo)
End If
db.UpdateRecord cmp, vls, "Codigo_Novedad", Cnv

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Incapacidades", "Auditoria_Incapacidades", Cnv)
' --- Fin Auditoria Movimiento

db.CloseBD
MsgBox "El estado de contabilidad fue actualizado correctamente", vbInformation, "Usuario"

End Sub

'-----------------------------------------------------------------------'
'Cargar encabezado de la contabilidad de incapacidades
'-----------------------------------------------------------------------'
Sub Enc_CadIncapacidades()
Call BD_ConectarIncapacidades
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM  TB_ContIncapacidades WHERE 1 = 1"
    
rs.Open SQL, Cnn_Incapacidades, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count
    
With Detalle_Incapacidades.CadDataBase
    .ListItems.Clear
    .ColumnHeaders.Clear
    .Gridlines = True
    .FullRowSelect = True
    .View = lvwReport
    .LabelEdit = lvwManual
            
If rs.EOF Then GoTo Final
            
    For j = 0 To LsC - 1
        .ColumnHeaders.Add , rs.Fields(j).Name, rs.Fields(j).Name, 100
    Next j

    .ColumnHeaders("Id").Width = 0
    .ColumnHeaders("Cedula").Width = 0
    .ColumnHeaders("Nombres").Width = 0
    .ColumnHeaders("Codigo_Novedad").Width = 0
    .ColumnHeaders("Fecha_Registro").Width = 70
    .ColumnHeaders("Nom_Novedad").Width = 80
    .ColumnHeaders("Nom_Documento_Liq").Width = 80
    .ColumnHeaders("Valor_Patrono").Width = 80
    .ColumnHeaders("Valor_Entidad").Width = 80
    .ColumnHeaders("Fecha_Pago").Width = 70
    .ColumnHeaders("Valor_Pago_Entidad").Width = 80
    .ColumnHeaders("Nota_Pago").Width = 70
    .ColumnHeaders("Nota_Cruce").Width = 70
    .ColumnHeaders("Regional").Width = 0
    .ColumnHeaders("Empresa").Width = 0
    .ColumnHeaders("Tipo_Incapacidad").Width = 0
    .ColumnHeaders("Usuario_Registro").Width = 80

End With
Final:
    
rs.Close
Set rs = Nothing
Cnn_Incapacidades.Close

End Sub

'-----------------------------------------------------------------------'
'Cargar datos de la contabilidad de incapacidades
'-----------------------------------------------------------------------'
Sub Cargar_CadIncapacidades(Cnv As String)
Dim db As New CDataAccess
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

db.Initialize RedDataBase("BD_Incapacidades")
SQL = "SELECT * FROM TB_ContIncapacidades WHERE Codigo_Novedad = '" & Cnv & "'ORDER BY Id DESC"

Set rs = db.ExecuteSQL(SQL)
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With Detalle_Incapacidades.CadDataBase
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

Set rs = Nothing
db.CloseBD
End Sub

'--------------------------------------------
' Cargar el menu de las incapacidades
'--------------------------------------------
Sub CargarMenu_Incapacidades()

With BD_Incapacidades.Menu.Nodes
    .Clear
    
    ''' Base de Datos
    .Add , , "BaseDatos", "Base de Datos", 7
        .Add "BaseDatos", tvwChild, "BD_Principal", "Base Principal", 7
    
    ''' Registro
    .Add , , "Registro", "Registro Incapacidades", 1
        .Add "Registro", tvwChild, "Reg_Nuevo", "Nuevo Registro", 2
    
    
    ''' Consulta
    .Add , , "Consulta", "Consulta Incapacidades", 4
        .Add "Consulta", tvwChild, "Con_Ftos", "Filtros", 8
        .Add "Consulta", tvwChild, "Con_Radicar", "Inc. sin radicar", 5
        .Add "Consulta", tvwChild, "Con_Pago", "Inc. sin Pago", 6
        
    ''' Apariencia
    .Add , , "Apariencia", "Apariencia", 9
        .Add "Apariencia", tvwChild, "Ap_FullScream", "Full Scream", 9
        
End With

End Sub

'--------------------------------------------------------------------------
' Accionar las opcciones del menu de las incapacidades
'--------------------------------------------------------------------------
Sub AccionarMenu_Incapacidades()

Dim SQL As String

With BD_Incapacidades.Menu
    Select Case .SelectedItem.Key
        
        ''' Base de Datos - Base Principal
        Case "BD_Principal"
            SQL = "SELECT * FROM TB_incapacidades ORDER BY Id DESC"
            BD_Incapacidades.Active_SQL = SQL
            BD_Incapacidades.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Incapacidades Principal"
            Call FiltrarIncapacidades
            BD_Incapacidades.TotalReg = PublicVariants_ContadorUniversal
        
        ''' Registro - Nuevo Registro
        Case "Reg_Nuevo"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("INCAPACIDADES", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            
            ' --- Accion
            PublicVariants_TipoRegistro = "Registrar"
            Registro_Incapacidades.Show
            
        ''' Consulta - Filtros
        Case "Con_Ftos"
            Select Case BD_Incapacidades.Paginas.Value
                Case 0
                    BD_Incapacidades.Paginas.Value = 1
                Case 1
                    BD_Incapacidades.Paginas.Value = 0
            End Select
            
        ''' Consulta - Incapacidades sin radicar
        Case "Con_Radicar"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("INCAPACIDADES", "CONSULTA", "SQL")
                If Not ActivePerm.ActivoPermiso("INC. SIN RADICAR") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            SQL = "SELECT * FROM TB_Incapacidades WHERE Radicado IS NULL OR Radicado = '' ORDER BY Id DESC"
            BD_Incapacidades.Active_SQL = SQL
            BD_Incapacidades.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Incapacidades Sin Radicar"
            Call FiltrarIncapacidades
            BD_Incapacidades.TotalReg = PublicVariants_ContadorUniversal
            
        ''' Consulta - Incapacidades sin pago
        Case "Con_Pago"
        ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("INCAPACIDADES", "CONSULTA", "SQL")
                If Not ActivePerm.ActivoPermiso("INC. SIN PAGO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            SQL = "SELECT * FROM TB_Incapacidades WHERE " & _
                        "Estado_Incapacidad <> 'PAGADA' " & _
                        "AND Estado_Incapacidad <> 'TRANSCRITO'" & _
                        "AND Estado_Incapacidad <> 'PATRONO'" & _
                        " ORDER BY Id DESC"
                        
            BD_Incapacidades.Active_SQL = SQL
            BD_Incapacidades.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Incapacidades Sin Pago"
            Call FiltrarIncapacidades
            BD_Incapacidades.TotalReg = PublicVariants_ContadorUniversal
        
        ' --- Pantalla Competa
        Case "Ap_FullScream"
'            Call FullScreen(BD_Incapacidades)
    End Select
End With

Final:

End Sub

