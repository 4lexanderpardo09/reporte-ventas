Attribute VB_Name = "MD_Ingresos"
'-------------------------------------------'
'Cargar encabezado de Ingresos
'-------------------------------------------'
Sub EncIngreos()
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_Ingresos"
    
rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count
    
With BD_Ingresos.Datos
    .ListItems.Clear
    .ColumnHeaders.Clear
    .Gridlines = True
    .FullRowSelect = True
    .View = lvwReport
    .LabelEdit = lvwManual
            
    For j = 0 To LsC - 1
        .ColumnHeaders.Add , rs.Fields(j).Name, rs.Fields(j).Name, 100
    Next j

    .ColumnHeaders("Id").Width = 0
    .ColumnHeaders("Codigo_Novedad").Width = 80
    .ColumnHeaders("Fecha_Registro").Width = 65
    .ColumnHeaders("Cedula").Width = 70
    .ColumnHeaders("Nombres").Width = 180
    .ColumnHeaders("Cargo").Width = 140
    .ColumnHeaders("Fecha_Ingreso").Width = 70
    .ColumnHeaders("Regional").Width = 70
    .ColumnHeaders("Salario").Width = 65
    .ColumnHeaders("Codigo_Asesor").Width = 65
    .ColumnHeaders("Observacion").Width = 100

End With
    
rs.Close
Set rs = Nothing
Cnn_Ingresos.Close
End Sub

'-------------------------------------------'
'Cargar datos de Ingresos
'-------------------------------------------'
Sub CargarIngresos()
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
SQL = "SELECT * FROM TB_Ingresos ORDER BY ID DESC"

rs.Open SQL, Cnn_Ingresos, adOpenStatic, adLockReadOnly
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With BD_Ingresos.Datos
    .ListItems.Clear
    
    Do While Not rs.EOF
        Set itm = .ListItems.Add(Text:=Nz(rs.Fields(0).Value, ""))
        For j = 2 To LsC
            itm.ListSubItems.Add Text:=Nz(rs.Fields(j - 1).Value, "")
        Next j
        rs.MoveNext
    Loop

End With

BD_Ingresos.Active_SQL = SQL
BD_Ingresos.TotalReg.Caption = LsR
rs.Close
Set rs = Nothing

Exit Sub
Final:

BD_Ingresos.Active_SQL = SQL
BD_Ingresos.TotalReg.Caption = LsR
rs.Close
Cnn_Ingresos.Close
Set rs = Nothing

End Sub

'-------------------------------------------'
'Registrar datos de Ingresos
'-------------------------------------------'
Sub RegistroIngresos()
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL, CodAse, MesAño, Sl As String

Set rs = New Recordset
SQL = "SELECT * FROM TB_Ingresos"
rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = False

If Registro_Ingresos.CodVentas = "" Then CodAse = "." Else CodAse = Registro_Ingresos.CodVentas
If Registro_Ingresos.Salario = "" Then Sl = 0 Else Sl = Funcion_FormatGeneral(Registro_Ingresos.Salario)
MesAño = UCase(Format(Registro_Ingresos.FechaIn, "MMMM")) & " / " & Year(Registro_Ingresos.FechaIn)

With rs
    .AddNew

    .Fields("Codigo_Novedad") = PublicVariants_CodigoUnico
    .Fields("Fecha_Registro") = Now
    .Fields("Cedula") = Registro_Ingresos.Cedula
    .Fields("Nombres") = Registro_Ingresos.Nombre
     .Fields("Empresa") = Registro_Ingresos.Empresa
    .Fields("Cargo") = Registro_Ingresos.Cargo
    .Fields("Fecha_Ingreso") = CDate(Registro_Ingresos.FechaIn)
    .Fields("Regional") = Registro_Ingresos.Regional
    .Fields("Salario") = Sl
    .Fields("Codigo_Asesor") = CodAse
    .Fields("Observacion") = Registro_Ingresos.Concepto
    .Fields("Tipo_Novedad") = "INGRESO"
    .Fields("Estado_Afiliacion") = "PENDIENTE"
    .Fields("Estado_Novedad") = "A"
    .Fields("Mes_Año") = MesAño
    .Fields("Fecha_Modifica") = Now

    Call Usuario_Activo
    .Fields("Usuario_Registro") = PublicVariants_UsuarioActivo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo

    .Update
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "NUEVO", "BD_Ingresos", "Auditoria_Ingresos", PublicVariants_CodigoUnico)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox PublicVariants_CodigoUnico & " - Ingreso registrado correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Ingresos.Close
Unload Registro_Ingresos
End Sub
'
'-------------------------------------------------------------'
'Cargar Listas desplegables Us BD_Ingresos
'-------------------------------------------------------------'
Sub ListasIngresos()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' REGIONAL
SQL = "SELECT  Regional FROM TBcat_Regional ORDER BY Regional"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Ingresos.Regional
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close

''' FILTRO POR
SQL = "SELECT  Filtro_Por FROM TBcat_FiltroPor ORDER BY Filtro_Por"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Ingresos.FiltroPor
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

With BD_Ingresos.Empresa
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
'Cargar Listas desplegables Us Registro_Ingresos
'---------------------------------------------------------------'
Sub Listas_RegIngresos()
Call BD_ConectarCatalogos

Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' Empresa
SQL = "SELECT  Nombre_Empresa FROM TBcat_Empresas ORDER BY Nombre_Empresa"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Registro_Ingresos.Empresa
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' Regional
SQL = "SELECT  Regional FROM TBcat_Regional ORDER BY Regional"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Registro_Ingresos.Regional
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close


End Sub

'---------------------------------------------------------------'
'Cargar Listas desplegables Us Detalle_Ingresos
'---------------------------------------------------------------'

Sub Listas_DetalleIngresos()
Call BD_ConectarCatalogos

Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' Cargo
SQL = "SELECT Cargo FROM TBcat_Cargos ORDER BY Cargo ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Ingresos.CargoMod
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' Empresa
SQL = "SELECT  Nombre_Empresa FROM TBcat_Empresas ORDER BY Nombre_Empresa ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Ingresos.EmpresaMod
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' Regional
SQL = "SELECT  Regional FROM TBcat_Regional ORDER BY Regional ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Ingresos.RegionalMod
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' EPS
SQL = "SELECT  Entidad_Salud FROM TBCat_EPS ORDER BY Entidad_Salud ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Ingresos.EPS
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' AFP
SQL = "SELECT  Entidad_Pension FROM TBcat_AFP ORDER BY Entidad_Pension ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Ingresos.AFP
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' CCF
SQL = "SELECT  Entidad_Caja_Compensacion FROM TBcat_CCF ORDER BY Entidad_Caja_Compensacion ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Ingresos.CCF
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' Estado de Afiliación
SQL = "SELECT  Estado_Afiliacion FROM Tbcat_EstadoAfiliacion ORDER BY Estado_Afiliacion ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Ingresos.EstadoAfiliacion
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' CS
SQL = "SELECT  Entidad_Cesantias FROM TBcat_CS ORDER BY Entidad_Cesantias ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Ingresos.CS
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
'Aplicar Filtro de ingresos
'---------------------------------------'
Sub FiltrarIngresos()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("INGRESOS", "CONSULTA")
    If Not ActivePerm.ActivoPermiso("FILTROS") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL As String, FtoCampo As String
Dim FeIn As Variant, FeFn As Variant
Dim filtros(0 To 1) As Variant
Dim FilCampos As Variant, FilValores As Variant

Set rs = New Recordset
SQL = BD_Ingresos.Active_SQL.Value
Select Case BD_Ingresos.FiltroPor.Value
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

With BD_Ingresos
    FeIn = .FechaIn
    FeFn = .FechaFn
End With

rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic

FilCampos = Array("Regional", "Empresa", FtoCampo)
With BD_Ingresos
    FilValores = Array(.Regional, .Empresa, .NmTipoFiltro)
End With

Call FiltrarRecordsetEnListView(rs, BD_Ingresos.Datos, FilCampos, FilValores, False, FeIn, FeFn, "Fecha_Ingreso") '

rs.Close
Cnn_Ingresos.Close
Set rs = Nothing

Final:
End Sub

'--------------------------------------------------'
'Cargar datos a la Us Detalle_Ingresos
'--------------------------------------------------'
Sub CargarDatos_DetalleIngresos(ByRef cNvd As String)
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("INGRESOS", "MODIFICACION", "BASICOS")
    If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL As String, NvdCode As String

'--- Consulta para cargar los datos ---
Set rs = New Recordset

SQL = "SELECT * FROM TB_Ingresos WHERE Codigo_Novedad = " & cNvd

rs.Open SQL, Cnn_Ingresos, adOpenStatic, adLockReadOnly

'--- Cargue de los datos ---
With rs
    ' Basicos
    Detalle_Ingresos.Codigo = .Fields("Codigo_Novedad")
    Detalle_Ingresos.Fecha = .Fields("Fecha_Registro")
    Detalle_Ingresos.MesAño = .Fields("Mes_Año")
    Detalle_Ingresos.Cedula = .Fields("Cedula")
    Detalle_Ingresos.Nombre = .Fields("Nombres")
    Detalle_Ingresos.Novedad = Nz(.Fields("Nom_Novedad"), "")
    Detalle_Ingresos.TipNovedad = .Fields("Tipo_Novedad")
    Detalle_Ingresos.FechaIn = .Fields("Fecha_Ingreso")
    Detalle_Ingresos.Regional = .Fields("Regional")
    Detalle_Ingresos.Empresa = .Fields("Empresa")
    Detalle_Ingresos.Cargo = .Fields("Cargo")
    Detalle_Ingresos.CodigoAsesor = .Fields("Codigo_Asesor")
    Detalle_Ingresos.Concepto = Nz(.Fields("Observacion"), "")
    Detalle_Ingresos.Salario = .Fields("Salario")

    ' Afiliacion
    Detalle_Ingresos.EPS = Nz(.Fields("Entidad_Salud"), "")
    Detalle_Ingresos.AFP = Nz(.Fields("Entidad_Pension"), "")
    Detalle_Ingresos.CCF = Nz(.Fields("Entidad_Caja_Compesacion"), "")
    Detalle_Ingresos.EstadoAfiliacion = Nz(.Fields("Estado_Afiliacion"), "")
End With
With Detalle_Ingresos
    ' --- Parametros especiales
    If .EPS.Value <> "" Then .Pr_EPS.Visible = False
    If .AFP.Value <> "" Then .Pr_AFP.Visible = False
    If .CS.Value <> "" Then .Pr_CS.Visible = False
    If .CCF.Value <> "" Then .Pr_CCF.Visible = False
End With


'Cnn_Ingresos.Close ' --- Resulta que cuando se realiza el cargue sin mostrar la UserForm, esta ejecuta todo el código de Inicio,"
                                                                ' --- por lo que si este cierra la conexion con otra macro, aqui ya no hace falta cerrar la conexion
Set rs = Nothing
Call Cargar_AfiliacionIngresos
With Detalle_Ingresos
    .Show
    .Top = (Application.Height / 2) - (.Height / 2)
    .Left = (Application.Width / 2) - (.Width / 2)
End With
Final:
End Sub


'-------------------------------------------'
'Modificar datos de Ingresos
'-------------------------------------------'
Sub ModificarIngresos()
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl, MesAños As String

Set rs = New Recordset

CodNv = "'" & Detalle_Ingresos.Codigo & "'"
SQL = "SELECT * FROM TB_Ingresos" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = False

If Detalle_Ingresos.CodigoAsesor = "" Then CodAse = "." Else CodAse = Detalle_Ingresos.CodigoAsesor
If Detalle_Ingresos.Salario = "" Then Sl = 0 Else Sl = Funcion_FormatGeneral(Detalle_Ingresos.Salario)
MesAño = UCase(Format(Detalle_Ingresos.FechaIn, "MMMM")) & " / " & Year(Detalle_Ingresos.FechaIn)


''' Modificar la base de datos
With rs
    .Fields("Cedula") = Detalle_Ingresos.Cedula
    .Fields("Nombres") = Detalle_Ingresos.Nombre
    .Fields("Nom_Novedad") = Detalle_Ingresos.Novedad
    .Fields("Fecha_Ingreso") = CDate(Detalle_Ingresos.FechaIn)
    .Fields("Codigo_Asesor") = CodAse
    .Fields("Salario") = Sl
    .Fields("Observacion") = Detalle_Ingresos.Concepto
    .Fields("Regional") = Detalle_Ingresos.RegionalMod
    .Fields("Empresa") = Detalle_Ingresos.EmpresaMod
    .Fields("Cargo") = Detalle_Ingresos.CargoMod
    .Fields("Mes_Año") = MesAño
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With


''' Modificar la Us Detalle_Incapacidades
With Detalle_Ingresos
    .Regional = .RegionalMod
    .Empresa = .EmpresaMod
    .Cargo = .CargoMod
    .MesAño = MesAño
End With

Application.ScreenUpdating = True

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Ingresos", "Auditoria_Ingresos", Detalle_Ingresos.Codigo)
' --- Fin Auditoria Movimiento

MsgBox CodNv & " - Ingreso modificado correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Ingresos.Close
End Sub

'-------------------------------------------'
'Cancelar la modificacion de un ingreso
'-------------------------------------------'
Sub CancelarMod_Ingresos()
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl As String

Set rs = New Recordset

CodNv = "'" & Detalle_Ingresos.Codigo & "'"
SQL = "SELECT * FROM TB_Ingresos" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic

With Detalle_Ingresos
    .Cedula = rs.Fields("Cedula")
    .Nombre = rs.Fields("Nombres")
    .Novedad = rs.Fields("Nom_Novedad")
    .FechaIn = rs.Fields("Fecha_Ingreso")
    .CodigoAsesor = rs.Fields("Codigo_Asesor")
    .Salario = rs.Fields("Salario")
    .Concepto = rs.Fields("Observacion")
End With

Cnn_Ingresos.Close
rs.Close
Set rs = Nothing
End Sub

'-------------------------------------------'
'Eliminar Ingresos
'-------------------------------------------'
Sub EliminarIngresos()
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL As String, CodNv As String

Set rs = New Recordset

CodNv = "'" & Detalle_Ingresos.Codigo & "'"

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "ELIMINAR", "BD_Ingresos", "Auditoria_Ingresos", Detalle_Ingresos.Codigo)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = False
''' Eliminar de la base de datos principal
SQL = "DELETE * FROM TB_Ingresos WHERE Codigo_Novedad = " & CodNv
rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic

''' Eliminar de la base de afiliación de Ingresos
SQL = "DELETE * FROM TB_AfiliacionIngresos WHERE Codigo_Novedad = " & CodNv
rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = True
MsgBox CodNv & " - Ingreso Eliminado correctamente.", vbInformation, "Usuario"
Call FiltrarIngresos

Set rs = Nothing

End Sub

'-----------------------------------------------------------------------'
'Cargar encabezado de la Afiliacion de Ingresos
'-----------------------------------------------------------------------'
Sub Enc_AfiliacionIngresos()
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_AfiliacionIngresos"

rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count

With Detalle_Ingresos.Datos
    .ColumnHeaders.Clear
    .Gridlines = True
    .FullRowSelect = True
    .View = lvwReport
    .LabelEdit = lvwManual

If rs.EOF Then GoTo Final

    For j = 0 To LsC - 1
        .ColumnHeaders.Add , rs.Fields(j).Name, rs.Fields(j).Name, 0
    Next j

    .ColumnHeaders("Fecha_Registro").Width = 70
    .ColumnHeaders("Entidad_Salud").Width = 80
    .ColumnHeaders("Entidad_Pension").Width = 80
    .ColumnHeaders("Entidad_Cesantias").Width = 80
    .ColumnHeaders("Entidad_Caja_Compesacion").Width = 80
    .ColumnHeaders("Estado_Afiliacion").Width = 80
    .ColumnHeaders("Usuario_Registro").Width = 70

End With
Final:

rs.Close
Set rs = Nothing
Cnn_Ingresos.Close
End Sub

'-----------------------------------------------------------------------'
'Cargar datos de la Afiliacion de Ingresos
'-----------------------------------------------------------------------'
Sub Cargar_AfiliacionIngresos()
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL As String, Cnv As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
Cnv = "'" & Detalle_Ingresos.Codigo & "'"
SQL = "SELECT * FROM TB_AfiliacionIngresos WHERE Codigo_Novedad = " & Cnv & " ORDER BY Id DESC"

rs.Open SQL, Cnn_Ingresos, adOpenStatic, adLockReadOnly
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With Detalle_Ingresos.Datos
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
Cnn_Ingresos.Close

End Sub

'-----------------------------------------------------------------------'
'Registrar datos de la documentacion de ingresos
'-----------------------------------------------------------------------'
Sub Registrar_AfiliacionIngresos()
Call BD_ConectarIngresos
Dim rs As ADODB.Recordset
Dim SQL As String, Cnv As String

Set rs = New Recordset
SQL = "SELECT * FROM TB_AfiliacionIngresos"
rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic


' --- Base de datos ---> Afiliacion de ingresos
With rs
    .AddNew
    .Fields("Cedula") = Detalle_Ingresos.Cedula
    .Fields("Nombres") = Detalle_Ingresos.Nombre
    .Fields("Codigo_Novedad") = Detalle_Ingresos.Codigo
    .Fields("Fecha_Registro") = Date
    .Fields("Entidad_Salud") = Detalle_Ingresos.EPS
    .Fields("Entidad_Pension") = Detalle_Ingresos.AFP
    .Fields("Entidad_Cesantias") = Detalle_Ingresos.CS
    .Fields("Entidad_Caja_Compesacion") = Detalle_Ingresos.CCF
    .Fields("Estado_Afiliacion") = Detalle_Ingresos.EstadoAfiliacion
    .Fields("Regional") = Detalle_Ingresos.Regional
    .Fields("Empresa") = Detalle_Ingresos.Empresa
    
    Call Usuario_Activo
    .Fields("Usuario_Registro") = PublicVariants_UsuarioActivo
    
    .Update
End With

rs.Close

Cnv = "'" & Detalle_Ingresos.Codigo & "'"

SQL = "SELECT * FROM TB_Ingresos WHERE Codigo_Novedad = " & Cnv
rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic

' --- Base de datos ---> Ingresos
With rs
    .Fields("Entidad_Salud") = Detalle_Ingresos.EPS
    .Fields("Entidad_Pension") = Detalle_Ingresos.AFP
    .Fields("Entidad_Cesantias") = Detalle_Ingresos.CS
    .Fields("Entidad_Caja_Compesacion") = Detalle_Ingresos.CCF
    .Fields("Estado_Afiliacion") = Detalle_Ingresos.EstadoAfiliacion
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Ingresos", "Auditoria_Ingresos", Detalle_Ingresos.Codigo)
' --- Fin Auditoria Movimiento

rs.Close
Set rs = Nothing
Cnn_Ingresos.Close
MsgBox "El estado de afiliación fue actualizado correctamente", vbInformation, "Usuario"

End Sub

'--------------------------------------------
' Cargar el menu de los Ingresos
'--------------------------------------------
Sub CargarMenu_Ingresos()

With BD_Ingresos.Menu.Nodes
    .Clear
    
    ''' Base de Datos
    .Add , , "BaseDatos", "Base de Datos", 7
        .Add "BaseDatos", tvwChild, "BD_Principal", "Base Principal", 7
    
    ''' Registro
    .Add , , "Registro", "Registro Ingresos", 1
        .Add "Registro", tvwChild, "Reg_Nuevo", "Nuevo Registro", 2
    
    
    ''' Consulta
    .Add , , "Consulta", "Consulta Ingresos", 4
        .Add "Consulta", tvwChild, "Con_Ftos", "Filtros", 8
        .Add "Consulta", tvwChild, "Con_Afiliacion", "Ing. sin afiliación", 5
        
    ''' Apariencia
    .Add , , "Apariencia", "Apariencia", 9
        .Add "Apariencia", tvwChild, "Ap_FullScream", "Full Scream", 9
        
End With

End Sub

'--------------------------------------------------------------------------
' Accionar las opcciones del menu de los Ingresos
'--------------------------------------------------------------------------
Sub AccionarMenu_Ingresos()

Dim SQL As String

With BD_Ingresos.Menu
    Select Case .SelectedItem.Key
        
        ''' Base de Datos - Base Principal
        Case "BD_Principal"
            SQL = "SELECT * FROM TB_Ingresos ORDER BY Id DESC"
            BD_Ingresos.Active_SQL = SQL
            BD_Ingresos.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Ingresos Principal"
            Call FiltrarIngresos
            BD_Ingresos.TotalReg = PublicVariants_ContadorUniversal
        
        ''' Registro - Nuevo Registro
        Case "Reg_Nuevo"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("INGRESOS", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            PublicVariants_TipoRegistro = "Registrar"
            Registro_Ingresos.Show
            
        ''' Consulta - Ingresos sin afiliacion
        Case "Con_Afiliacion"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("INGRESOS", "CONSULTA", "SQL")
                If Not ActivePerm.ActivoPermiso("ING. SIN AFILIACION") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
        
            SQL = "SELECT * FROM TB_Ingresos WHERE Estado_Afiliacion <> 'COMPLETA' ORDER BY Id DESC"
            BD_Ingresos.Active_SQL = SQL
            BD_Ingresos.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Ingresos Sin Afiliación"
            Call FiltrarIngresos
            BD_Ingresos.TotalReg = PublicVariants_ContadorUniversal

        ' --- Pantalla Competa
        Case "Ap_FullScream"
'            Call FullScreen(BD_Ingresos)
            
    End Select
End With

Final:
End Sub


