Attribute VB_Name = "MD_Retiros"
'-------------------------------------------'
'Cargar encabezado de Retiros
'-------------------------------------------'
Sub EncRetiros()
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_Retiros"

rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count

With BD_Retiros.Datos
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
    .ColumnHeaders("Nombres").Width = 170
    .ColumnHeaders("Cargo").Width = 170
    .ColumnHeaders("Fecha_Retiro").Width = 70
    .ColumnHeaders("Tipo_Retiro").Width = 120
    .ColumnHeaders("Nom_Novedad").Width = 65
    .ColumnHeaders("Nom_Liquidacion").Width = 65
    .ColumnHeaders("Estado_Retiro").Width = 70
    .ColumnHeaders("Regional").Width = 60
    .ColumnHeaders("Empresa").Width = 60
    .ColumnHeaders("Fecha_Limite").Width = 65
    .ColumnHeaders("Tipo_Novedad").Width = 65
End With

rs.Close
Set rs = Nothing
Cnn_Retiros.Close
End Sub

'--------------------------------------------------'
'Cargar encabezado de Papelera de Retiros
'--------------------------------------------------'
Sub Enc_PapeleraRetiros()
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_PapeleraRetiros"

rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count

With BD_Papelera.Datos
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
    .ColumnHeaders("Nombres").Width = 170
    .ColumnHeaders("Cargo").Width = 170
    .ColumnHeaders("Fecha_Retiro").Width = 70
    .ColumnHeaders("Tipo_Retiro").Width = 120
    .ColumnHeaders("Nom_Novedad").Width = 65
    .ColumnHeaders("Nom_Liquidacion").Width = 65
    .ColumnHeaders("Estado_Retiro").Width = 70
    .ColumnHeaders("Regional").Width = 60
    .ColumnHeaders("Empresa").Width = 60
    .ColumnHeaders("Fecha_Limite").Width = 65
    .ColumnHeaders("Tipo_Novedad").Width = 65
End With

rs.Close
Set rs = Nothing
Cnn_Retiros.Close
End Sub


'-------------------------------------------'
'Cargar datos de Retiros
'-------------------------------------------'
Sub CargarRetiros()
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
SQL = "SELECT * FROM TB_Retiros ORDER BY ID DESC"

rs.Open SQL, Cnn_Retiros, adOpenStatic, adLockReadOnly
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With BD_Retiros.Datos
    .ListItems.Clear

    Do While Not rs.EOF
        Set itm = .ListItems.Add(Text:=Nz(rs.Fields(0).Value, ""))
        For j = 2 To LsC
            itm.ListSubItems.Add Text:=Nz(rs.Fields(j - 1).Value, "")
        Next j
        rs.MoveNext
    Loop

End With

BD_Retiros.Active_SQL = SQL
BD_Retiros.TotalReg.Caption = LsR
rs.Close
Set rs = Nothing

Exit Sub
Final:

BD_Retiros.Active_SQL = SQL
BD_Retiros.TotalReg.Caption = LsR
rs.Close
Cnn_Retiros.Close
Set rs = Nothing

End Sub

'-------------------------------------------'
'Cargar datos de Papelera de Retiros
'-------------------------------------------'
Sub Cargar_PapeleraRetiros()
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
SQL = "SELECT * FROM TB_PapeleraRetiros ORDER BY ID DESC"

rs.Open SQL, Cnn_Retiros, adOpenStatic, adLockReadOnly
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With BD_Papelera.Datos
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
Cnn_Retiros.Close
Set rs = Nothing

End Sub

'-------------------------------------------'
'Registrar datos de Retiros
'-------------------------------------------'
Sub RegistroRetiros()
Call BD_ConectarRetiros
Call BD_ConectarEmpleados

Dim rs As ADODB.Recordset
Dim SQL, MesAño, buscar, Car, Emp, Region As String

Set rs = New Recordset
SQL = "SELECT * FROM TB_Retiros"
rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic


With Registro_Retiros
    buscar = "'" & .Cedula & "'"
    Region = CDA_BuscarValores("BD_Empleados", "TB_ContratosEmpleados", .Cedula, "Numero_Documento", "Centro_Trabajo")
    Emp = CDA_BuscarValores("BD_Empleados", "TB_ContratosEmpleados", .Cedula, "Numero_Documento", "Empresa")
    Car = CDA_BuscarValores("BD_Empleados", "TB_ContratosEmpleados", .Cedula, "Numero_Documento", "Cargo")

    MesAño = UCase(Format(.FechaFn, "MMMM")) & " / " & Year(.FechaFn)
End With

Application.ScreenUpdating = False

With rs
    .AddNew
    .Fields("Codigo_Novedad") = PublicVariants_CodigoUnico
    .Fields("Fecha_Registro") = Now
    .Fields("Cedula") = Registro_Retiros.Cedula
    .Fields("Nombres") = Registro_Retiros.Nombre
    .Fields("Cargo") = Car
    .Fields("Fecha_Retiro") = CDate(Registro_Retiros.FechaFn)
    .Fields("Tipo_Retiro") = Registro_Retiros.TipRetiro
    .Fields("Estado_Retiro") = "PENDIENTE"
    .Fields("Observacion") = Registro_Retiros.Concepto
    .Fields("Regional") = Region
    .Fields("Empresa") = Emp
    .Fields("Fecha_Limite") = CDate(Registro_Retiros.FechaFn) + 15
    .Fields("Tipo_Novedad") = "RETIRO"
    .Fields("Estado_Novedad") = "A"
    .Fields("Mes_Año") = MesAño
    .Fields("Fecha_Actualiza") = Date
    .Fields("Estado_Paz_Salvo") = "SIN DOCUMENTO"
    .Fields("Estado_Pago") = "SIN PAGO"
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Registro") = PublicVariants_UsuarioActivo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "NUEVO", "BD_Retiros", "Auditoria_Retiros", PublicVariants_CodigoUnico)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox PublicVariants_CodigoUnico & " - Retiro registrado correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Retiros.Close
Unload Registro_Retiros
End Sub

'-------------------------------------------------------------'
'Cargar Listas desplegables Us BD_Retiros
'-------------------------------------------------------------'
Sub ListasRetiros()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' REGIONAL
SQL = "SELECT  Regional FROM TBcat_Regional ORDER BY Regional"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Retiros.Regional
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close

''' FILTRO POR
SQL = "SELECT  Filtro_Por FROM TBcat_FiltroPor ORDER BY Filtro_Por"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Retiros.FiltroPor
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

With BD_Retiros.Empresa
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
'Cargar Listas desplegables Us Registro_Retiros
'---------------------------------------------------------------'
Sub Listas_RegRetiros()
Call BD_ConectarCatalogos

Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' Tipo de Retiro
SQL = "SELECT  Tipo_Retiro FROM TBcat_TipRetiro ORDER BY Tipo_Retiro ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Registro_Retiros.TipRetiro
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
'Cargar Listas desplegables Us Detalle_Retiros
'---------------------------------------------------------------'

Sub Listas_DetalleRetiros()
Call BD_ConectarCatalogos

Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' Tipo de Retiro
SQL = "SELECT  Tipo_Retiro FROM TBcat_TipRetiro ORDER BY Tipo_Retiro ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Retiros.TipRetiroMod
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' Estado Retiro
SQL = "SELECT  Estado_Retiro FROM Tbcat_EstadoRetiro ORDER BY Estado_Retiro ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Retiros.Estado
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' Estado Paz y salvo
SQL = "SELECT  Estado_Paz_Salvo FROM TBcat_EstadoPazySalvo ORDER BY Orden_Flujo ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Retiros.EstadoPz
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' Estado Pago
SQL = "SELECT  Estado_Pago_Retiro FROM TBcat_EstadoPagoRetiro ORDER BY Estado_Pago_Retiro ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Retiros.EstadoPago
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
'Aplicar Filtro de Retiros
'---------------------------------------'
Sub FiltrarRetiros()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("RETIROS", "CONSULTA")
    If Not ActivePerm.ActivoPermiso("FILTROS") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL As String, FtoCampo As String
Dim FeIn As Variant, FeFn As Variant
Dim filtros(0 To 1) As Variant
Dim FilCampos As Variant, FilValores As Variant

Set rs = New Recordset
SQL = BD_Retiros.Active_SQL.Value
Select Case BD_Retiros.FiltroPor.Value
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

With BD_Retiros
    FeIn = .FechaIn
    FeFn = .FechaFn
End With

rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic

FilCampos = Array("Regional", "Empresa", FtoCampo)
With BD_Retiros
    FilValores = Array(.Regional, .Empresa, .NmTipoFiltro)
End With

Call FiltrarRecordsetEnListView(rs, BD_Retiros.Datos, FilCampos, FilValores, False, FeIn, FeFn, "Fecha_Retiro") '

rs.Close
Cnn_Retiros.Close
Set rs = Nothing

Final:
End Sub

'--------------------------------------------------'
'Cargar datos a la Us Detalle_Retiros
'--------------------------------------------------'
Sub CargarDatos_DetalleRetiros(ByRef cNvd As String)
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("RETIROS", "MODIFICACION", "BASICOS")
    If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL As String, NvdCode As String

Set rs = New ADODB.Recordset

SQL = "SELECT * FROM TB_Retiros WHERE Codigo_Novedad = " & cNvd

rs.Open SQL, Cnn_Retiros, adOpenStatic, adLockReadOnly

'--- Cargue de los datos ---
With rs
    ' Basicos
    Detalle_Retiros.Codigo = .Fields("Codigo_Novedad")
    Detalle_Retiros.Fecha = .Fields("Fecha_Registro")
    Detalle_Retiros.MesAño = .Fields("Mes_Año")
    Detalle_Retiros.Cedula = .Fields("Cedula")
    Detalle_Retiros.Nombre = .Fields("Nombres")
    Detalle_Retiros.Novedad = Nz(.Fields("Nom_Novedad"), "")
    Detalle_Retiros.TipNovedad = .Fields("Tipo_Novedad")
    Detalle_Retiros.FechaFn = .Fields("Fecha_Retiro")
    Detalle_Retiros.TipRetiro = .Fields("Tipo_Retiro")
    Detalle_Retiros.Regional = .Fields("Regional")
    Detalle_Retiros.Empresa = .Fields("Empresa")
    Detalle_Retiros.Cargo = .Fields("Cargo")
    Detalle_Retiros.Concepto = Nz(.Fields("Observacion"), "")

    ' Liquidacion
    Detalle_Retiros.FechaLimite = .Fields("Fecha_Limite")
    Detalle_Retiros.Liquidacion = Nz(.Fields("Nom_Liquidacion"), "")
    Detalle_Retiros.Estado = .Fields("Estado_Retiro")
    Detalle_Retiros.FechaActualiza = .Fields("Fecha_Actualiza")
    Detalle_Retiros.EstadoPz = .Fields("Estado_Paz_Salvo")
    Detalle_Retiros.EstadoPago = .Fields("Estado_Pago")
End With
'Cnn_Retiros.Close ' --- Resulta que cuando se realiza el cargue sin mostrar la UserForm, esta ejecuta todo el código de Inicio,"
                                                                ' --- por lo que si este cierra la conexion con otra macro, aqui ya no hace falta cerrar la conexion


Call CargarDatos_DocRetiros(cNvd, "'RETIRO'")
Call Enc_LiquidacionRetiros
Call Cargar_LiquidacionRetiros(cNvd)

With Detalle_Retiros
    Call CargarIconosDesdeRuta(.icoList, RedImageBase("IC_Empleados") & "\", 25, 25, ".jpg")
    .docData.SmallIcons = .icoList
    LoadDocNovedades rs.Fields("Codigo_Novedad"), rs.Fields("Cedula"), .docData, True
    .Show
    .Top = (Application.Height / 2) - (.Height / 2)
    .Left = (Application.Width / 2) - (.Width / 2)
End With

rs.Close
Set rs = Nothing
Final:

End Sub


'-------------------------------------------'
'Modificar datos de Retiros
'-------------------------------------------'
Sub ModificarRetiros()
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl, MesAño As String

Set rs = New Recordset

CodNv = "'" & Detalle_Retiros.Codigo & "'"
SQL = "SELECT * FROM TB_Retiros" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = False

MesAño = UCase(Format(Detalle_Retiros.FechaFn, "MMMM")) & " / " & Year(Detalle_Retiros.FechaFn)

''' Modificar la base de datos
With rs
    .Fields("Fecha_Retiro") = CDate(Detalle_Retiros.FechaFn)
    .Fields("Tipo_Retiro") = Detalle_Retiros.TipRetiroMod
    .Fields("Nom_Novedad") = Detalle_Retiros.Novedad
    .Fields("Observacion") = Detalle_Retiros.Concepto
    .Fields("Fecha_Limite") = CDate(Detalle_Retiros.FechaFn) + 15
    .Fields("Mes_Año") = MesAño
    
    Call Usuario_Activo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Fields("Fecha_Modifica") = Now
    .Update
End With


''' Modificar la Us Detalle_Retiros
With Detalle_Retiros
    .TipRetiro = .TipRetiroMod
    .MesAño = MesAño
    .FechaLimite = CDate(Detalle_Retiros.FechaFn) + 15
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Retiros", "Auditoria_Retiros", Detalle_Retiros.Codigo)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox CodNv & " - Retiro modificado correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Retiros.Close
End Sub

'-------------------------------------------'
'Cancelar la modificacion de un Retiro
'-------------------------------------------'
Sub CancelarMod_Retiros()
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl As String

Set rs = New Recordset

CodNv = "'" & Detalle_Retiros.Codigo & "'"
SQL = "SELECT * FROM TB_Retiros" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic

With Detalle_Retiros
    
    .FechaFn = rs.Fields("Fecha_Retiro")
    .TipRetiro = rs.Fields("Tipo_Retiro")
    .Concepto = rs.Fields("Observacion")
    .FechaLimite = rs.Fields("Fecha_Limite")
    .MesAño = rs.Fields("Mes_Año")
    .Novedad = rs.Fields("Nom_Novedad")
End With

Cnn_Retiros.Close
rs.Close
Set rs = Nothing
End Sub

'-------------------------------------------'
'Eliminar Retiros
'-------------------------------------------'
Sub EliminarRetiros()
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset, rs2 As ADODB.Recordset
Dim SQL, Sql2, CodNv As String
Dim i As Long


Set rs = New Recordset
Set rs2 = New Recordset

CodNv = "'" & Detalle_Retiros.Codigo & "'"


' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "ELIMINAR", "BD_Retiros", "Auditoria_Retiros", Detalle_Retiros.Codigo)
' --- Fin Auditoria Movimiento

SQL = "SELECT * FROM TB_Retiros WHERE Codigo_Novedad = " & CodNv
Sql2 = "SELECT * FROM TB_PapeleraRetiros"

rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic
rs2.Open Sql2, Cnn_Retiros, adOpenKeyset, adLockPessimistic


Application.ScreenUpdating = False

''' Enviar datos a la papelera
With rs2
    .AddNew
    For i = 1 To rs.Fields.Count - 1
        rs2.Fields(rs.Fields(i).Name) = rs.Fields(i)
    Next i
    .Update
End With

rs.Close
rs2.Close

''' Eliminar de la base de datos principal
SQL = "DELETE * FROM TB_Retiros WHERE Codigo_Novedad = " & CodNv
rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic

''' Eliminar de la base de Liquidacion de Retiros
SQL = "DELETE * FROM TB_LiquidacionRetiros WHERE Codigo_Novedad = " & CodNv
rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = True
MsgBox CodNv & " - Retiro Eliminado correctamente.", vbInformation, "Usuario"
Call FiltrarRetiros

Set rs = Nothing

End Sub

'-----------------------------------------------------------------------'
'Cargar encabezado de la liquidacion de Retiros
'-----------------------------------------------------------------------'
Sub Enc_LiquidacionRetiros()
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_LiquidacionRetiros"

rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count

With Detalle_Retiros.Datos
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
    .ColumnHeaders("Nom_Liquidacion").Width = 80
    .ColumnHeaders("Estado_Paz_Salvo").Width = 80
    .ColumnHeaders("Estado_Pago").Width = 80
    .ColumnHeaders("Estado_Retiro").Width = 80
    .ColumnHeaders("Fecha_Actualiza").Width = 80
    .ColumnHeaders("Usuario_Registro").Width = 70

End With
Final:

rs.Close
Set rs = Nothing
Cnn_Retiros.Close
End Sub

'-----------------------------------------------------------------------'
'Cargar datos de la liquidacion de Retiros
'-----------------------------------------------------------------------'
Sub Cargar_LiquidacionRetiros(ByRef cNvd As String)
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL As String, Cnv As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
SQL = "SELECT * FROM TB_LiquidacionRetiros WHERE Codigo_Novedad = " & cNvd & " ORDER BY Id DESC"

rs.Open SQL, Cnn_Retiros, adOpenStatic, adLockReadOnly
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With Detalle_Retiros.Datos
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
Cnn_Retiros.Close

End Sub

'-----------------------------------------------------------------------'
'Registrar datos de la liquidacion de Retiros
'-----------------------------------------------------------------------'
Sub Registrar_LiquidacionRetiros()
Call BD_ConectarRetiros
Dim rs As ADODB.Recordset
Dim SQL As String, Cnv As String

Set rs = New Recordset
SQL = "SELECT * FROM TB_LiquidacionRetiros"
rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic


' --- Base de datos ---> liquidacion de retiros
With rs
    .AddNew
    .Fields("Cedula") = Detalle_Retiros.Cedula
    .Fields("Nombres") = Detalle_Retiros.Nombre
    .Fields("Codigo_Novedad") = Detalle_Retiros.Codigo
    .Fields("Fecha_Registro") = Date
    .Fields("Nom_Liquidacion") = Detalle_Retiros.Liquidacion
    .Fields("Estado_Paz_Salvo") = Detalle_Retiros.EstadoPz
    .Fields("Estado_Pago") = Detalle_Retiros.EstadoPago
    .Fields("Estado_Retiro") = Detalle_Retiros.Estado
    .Fields("Fecha_Actualiza") = Detalle_Retiros.FechaActualiza
    .Fields("Regional") = Detalle_Retiros.Regional
    .Fields("Empresa") = Detalle_Retiros.Empresa
    
    Call Usuario_Activo
    .Fields("Usuario_Registro") = PublicVariants_UsuarioActivo
    
    .Update
End With

rs.Close

Cnv = "'" & Detalle_Retiros.Codigo & "'"

SQL = "SELECT * FROM TB_Retiros WHERE Codigo_Novedad = " & Cnv
rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic


' --- Base de datos ---> Liquidacion de retiros
With rs
    .Fields("Nom_Liquidacion") = Detalle_Retiros.Liquidacion
    .Fields("Estado_Retiro") = Detalle_Retiros.Estado
    .Fields("Fecha_Actualiza") = Detalle_Retiros.FechaActualiza
    .Fields("Estado_Paz_Salvo") = Detalle_Retiros.EstadoPz
    .Fields("Estado_Pago") = Detalle_Retiros.EstadoPago
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Retiros", "Auditoria_Retiros", Detalle_Retiros.Codigo)
' --- Fin Auditoria Movimiento

rs.Close
Set rs = Nothing
Cnn_Retiros.Close
MsgBox "El estado de liquidación fue actualizado correctamente", vbInformation, "Usuario"

End Sub

'--------------------------------------------
' Cargar el menu de los Retiros
'--------------------------------------------
Sub CargarMenu_Retiros()

With BD_Retiros.Menu.Nodes
    .Clear

    ''' Base de Datos
    .Add , , "BaseDatos", "Base de Datos", 7
        .Add "BaseDatos", tvwChild, "BD_Principal", "Base Principal", 7

    ''' Registro
    .Add , , "Registro", "Registro Retiros", 1
        .Add "Registro", tvwChild, "Reg_Nuevo", "Nuevo Registro", 2


    ''' Consulta
    .Add , , "Consulta", "Consulta Retiros", 4
        .Add "Consulta", tvwChild, "Con_SinLq", "Ret. sin Liquidación", 5
        .Add "Consulta", tvwChild, "Con_SinPz", "Ret. sin Paz y Salvo", 5
        .Add "Consulta", tvwChild, "Con_PzProceso", "Paz y Salvo en Proceso", 5

    ' --- Papelera
    .Add , , "Papelera", "Papelera", 10
        .Add "Papelera", tvwChild, "Pap_Papelera", "Papelera", 10
    
    ''' Apariencia
    .Add , , "Apariencia", "Apariencia", 9
        .Add "Apariencia", tvwChild, "Ap_FullScream", "Full Scream", 9

End With

End Sub

'--------------------------------------------------------------------------
' Accionar las opcciones del menu de los Retiros
'--------------------------------------------------------------------------
Sub AccionarMenu_Retiros()

Dim SQL As String
Dim Rest, i, X As Long

With BD_Retiros.Menu
    Select Case .SelectedItem.Key

        ''' Base de Datos - Base Principal
        Case "BD_Principal"
            SQL = "SELECT * FROM TB_Retiros ORDER BY Id DESC"
            BD_Retiros.Active_SQL = SQL
            BD_Retiros.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Retiros Principal"
            Call FiltrarRetiros
            BD_Retiros.TotalReg = PublicVariants_ContadorUniversal
            
        ''' Registro - Nuevo Registro
        Case "Reg_Nuevo"
        ' --- Inicio_Verificar permisos --- '
            Call ParamPermiso("RETIROS", "REGISTRO")
            If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                GoTo Final
            End If
        ' --- Final_Verificar permisos --- '
        
            PublicVariants_TipoRegistro = "Registrar"
            Registro_Retiros.Show
        
        ''' Consulta - Retiros sin afiliacion
        Case "Con_SinLq"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("RETIROS", "CONSULTA", "SQL")
                If Not ActivePerm.ActivoPermiso("RET. SIN LIQUIDACION") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            SQL = "SELECT * FROM TB_Retiros WHERE Estado_Retiro = 'PENDIENTE' ORDER BY Id DESC"
            BD_Retiros.Active_SQL = SQL
            BD_Retiros.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Retiros Sin Liquidar"
            Call FiltrarRetiros
            If PublicVariants_ContadorUniversal = 0 Then BD_Retiros.Datos.ListItems.Clear
            BD_Retiros.TotalReg = PublicVariants_ContadorUniversal

        Case "Con_SinPz"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("RETIROS", "CONSULTA", "SQL")
                If Not ActivePerm.ActivoPermiso("RET. SIN PAZ Y SALVO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            SQL = "SELECT * FROM TB_Retiros WHERE Estado_Paz_Salvo = 'SIN DOCUMENTO' OR Estado_Paz_Salvo = 'SOLICITADO' ORDER BY Id DESC"
            BD_Retiros.Active_SQL = SQL
            BD_Retiros.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Retiros Sin Paz y Salvo"
            Call FiltrarRetiros
            If PublicVariants_ContadorUniversal = 0 Then BD_Retiros.Datos.ListItems.Clear
            BD_Retiros.TotalReg = PublicVariants_ContadorUniversal

        Case "Con_PzProceso"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("RETIROS", "CONSULTA", "SQL")
                If Not ActivePerm.ActivoPermiso("PAZ Y SALVO EN PROCESO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            SQL = "SELECT * FROM TB_Retiros WHERE Estado_Paz_Salvo <> 'COMPLETO' AND Estado_Paz_Salvo <> 'SOLICITADO' " & _
            "AND Estado_Paz_Salvo <> 'SIN DOCUMENTO'  ORDER BY Id DESC"
            
            
            BD_Retiros.Active_SQL = SQL
            BD_Retiros.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Paz y Salvo en Proceso"
            Call FiltrarRetiros
            If PublicVariants_ContadorUniversal = 0 Then BD_Retiros.Datos.ListItems.Clear
            BD_Retiros.TotalReg = PublicVariants_ContadorUniversal

        Case "Pap_Papelera"
            BD_Papelera.Show
        
       ' --- Pantalla Competa
        Case "Ap_FullScream"
'            Call FullScreen(BD_Retiros)
            
    End Select
End With
Final:
End Sub

'-------------------------------------------------------------------------------'
'--- TODO EL CÓDIGO PARA LA DOCUMENTACIÓN DE LOS RETIROS ---
'-------------------------------------------------------------------------------'

'-----------------------------------
' Abrir Documentacion
'-----------------------------------
Sub AbrirDoc_Retiros()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("RETIROS", "DOCUMENTACION")
    If Not ActivePerm.ActivoPermiso("ABRIR DOCUMENTO") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
    Dim ruta As String
    Dim Dtxt As MSForms.TextBox
    Set Dtxt = Detalle_Retiros.Frm_Datos.controls("ID_" & PublicVariants_Condicional)
        If Not Dtxt <> "" Then
            GoTo Final
        End If
    ruta = Detalle_Retiros.Frm_Datos.controls("RD_" & PublicVariants_Condicional)
    ' Verificar que exista la ruta
    If Dir(ruta) = "" Then
        MsgBox "El archivo no existe: " & ruta, vbCritical, "Usuario"
        Exit Sub
    End If
    ' Abrir archivo
    Shell "explorer.exe """ & ruta & """", vbNormalFocus
Final:
End Sub

'-----------------------------------------------------------------------'
'Cargar datos Documentación de Retiros
'-----------------------------------------------------------------------'
Sub CargarDatos_DocRetiros(ByRef cNvd As String, ByRef tNvd As String)
    Call BD_ConectarRetiros
    Call BD_ConectarCatalogos
    Dim rs As Recordset, rs2 As Recordset
    Dim SQL, Slq2, CodNv, TipNv, CDoc As String
    Dim Dtxt As MSForms.TextBox
    Set rs = New ADODB.Recordset
    Set rs2 = New ADODB.Recordset
    SQL = "SELECT Categoria_Documento FROM TBcat_CategoriaDocumentos WHERE Tipo_Novedad = " & tNvd
    rs.Open SQL, Cnn_Catalogos, adOpenKeyset, adLockPessimistic
    With Detalle_Retiros
        For i = 1 To 4
            Set Dtxt = .controls("CD_" & i)
                Dtxt = rs.Fields(0)
                CDoc = "'" & rs.Fields(0) & "'"
            On Error Resume Next
                Sql2 = "SELECT Id, Fecha_Cargue, Ruta_Documento FROM RET_Documentacion WHERE Codigo_Novedad = " & cNvd & _
                " AND Categoria_Documento = " & CDoc
                rs2.Open Sql2, Cnn_Retiros, adOpenKeyset, adLockPessimistic
                Set Dtxt = .controls("ID_" & i)
                    Dtxt = rs2.Fields("Id")
                Set Dtxt = .controls("FC_" & i)
                    Dtxt = rs2.Fields("Fecha_Cargue")
                Set Dtxt = .controls("RD_" & i)
                    Dtxt = rs2.Fields("Ruta_Documento")
                rs2.Close
            On Error GoTo 0
            rs.MoveNext
        Next i
    End With
    Set Dtxt = Nothing
    rs.Close
    Set rs = Nothing
    Cnn_Retiros.Close
    Cnn_Catalogos.Close
End Sub

'-----------------------------------'
'Eliminar Documentos Retiros
'-----------------------------------'
Sub EliminarDoc_Retiros()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("RETIROS", "DOCUMENTACION")
    If Not ActivePerm.ActivoPermiso("ELIMINAR DOCUMENTO") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
    Call BD_ConectarRetiros
    Dim rs As ADODB.Recordset
    Dim SQL As String
    Dim i As Long
    Dim Dtxt As MSForms.TextBox
    Dim ruta As String
    Dim Respuesta As VbMsgBoxResult
    Dim strID As String
    
    '--- Codigo par elimnar el documento
        
        Set Dtxt = Detalle_Retiros.Frm_Datos.controls("ID_" & PublicVariants_Condicional)
        
        If Not Dtxt <> "" Then
            GoTo Final
        End If

        ruta = Detalle_Retiros.Frm_Datos.controls("RD_" & PublicVariants_Condicional)
        strID = Detalle_Retiros.Frm_Datos.controls("ID_" & PublicVariants_Condicional)
        
        If Dir(ruta) = "" Then
            MsgBox "El archivo no existe: " & ruta, vbCritical
            GoTo Final
        End If
    
        ' Confirmación antes de eliminar
        Respuesta = MsgBox("¿Está seguro que desea eliminar el documento?" & vbCrLf & ruta, vbYesNo + vbQuestion, "Usuario")
        If Respuesta = vbYes Then
            On Error Resume Next
            ' ---- Auditoria Movimiento
                Call Auditotia_Movimientos("'GESTION_DOCUMENTAL'", "'ELIMINAR'", Cnn_Retiros, "Auditoria_Retiros", Detalle_Retiros.Codigo)
            ' --- Fin Auditoria Movimiento
            Kill ruta
            If Err.Number = 0 Then
                MsgBox "Documento eliminado correctamente.", vbInformation
            Else
                MsgBox "No se pudo eliminar el documento. Verifique permisos o si está en uso.", vbCritical
            End If
            On Error GoTo 0
        Else
            MsgBox "Eliminación cancelada.", vbInformation
            GoTo Final
        End If


    '--- Codigo para elimar registro de la base de datos
        Set rs = New Recordset
        SQL = "DELETE * FROM RET_Documentacion WHERE Id = " & strID
        rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic
        Set rs = Nothing
    
        With Detalle_Retiros
            Set Dtxt = .Frm_Datos.controls("ID_" & PublicVariants_Condicional)
                Dtxt = Clear
            Set Dtxt = .Frm_Datos.controls("FC_" & PublicVariants_Condicional)
                Dtxt = Clear
            Set Dtxt = .Frm_Datos.controls("RD_" & PublicVariants_Condicional)
                Dtxt = Clear
        End With
        
Final:
    On Error Resume Next
        Cnn_Retiros.Close
        Set Dtxt = Nothing
    On Error GoTo 0
End Sub
'-----------------------------------------------------------------------'
'Registrar datos Documentación de Retiros
'-----------------------------------------------------------------------'
Sub RegistroDatos_DocRetiros()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("RETIROS", "DOCUMENTACION")
    If Not ActivePerm.ActivoPermiso("NUEVO DOCUMENTO") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
    Call BD_ConectarRetiros
    Call BD_RutasAcceso
    Call Usuario_Activo
    Dim rs As Recordset
    Dim SQL, CodNv, TipNv As String
    Dim Root, rta As String
    Dim FilePath, NuevaCarpeta, rutaFinal, Codigo, CDoc As String
    Dim fd As FileDialog
   Dim Dtxt As MSForms.TextBox
   
   Set Dtxt = Detalle_Retiros.Frm_Datos.controls("ID_" & PublicVariants_Condicional)

    If Dtxt <> "" Then
        MsgBox "Lo siento, ya exite un documento cargado.", vbExclamation, "Usuario"
        GoTo Final
   End If
   
    Set rs = New ADODB.Recordset
    SQL = "SELECT * FROM RET_Documentacion"
    rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic
    
    rta = Funcion_Look("'RETIRO'", Cnn_Rutas, "Tipo_Novedad", "Ruta_Conexion", "TB_RutasDocumentacion")
    Root = PublicVariants_RedConection & rta
    
    ' --- Código que te hace elegir el documento y lo guarda en la carpeta
        
        ' --- Código dinámico (puedes adaptarlo a una celda, variable o textbox del formulario)
        CDoc = Detalle_Retiros.Frm_Datos.controls("CD_" & PublicVariants_Condicional) ' --- CD = Categoria_Documento
        CodNv = Detalle_Retiros.Codigo
        Codigo = CDoc & "_" & CodNv '--- Codigo = DOC_RETIRO_RET_00223
        
        ' --- Abrir cuadro de diálogo
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        With fd
            .Title = "Selecciona un archivo PDF"
            .Filters.Clear
            .Filters.Add "Archivos PDF", "*.pdf"
            .AllowMultiSelect = False
            
            If .Show = -1 Then
                FilePath = .SelectedItems(1)
            Else
                GoTo Final
            End If
        End With
        
        ' --- Crear la nueva carpeta con la lógica
        NuevaCarpeta = Root & "\" & CodNv
        
        If Dir(NuevaCarpeta, vbDirectory) = "" Then
            MkDir NuevaCarpeta
        End If
        
        ' --- Crear nombre final
        rutaFinal = NuevaCarpeta & "\" & Codigo & ".pdf"
        
        ' --- Copiar archivo
        FileCopy FilePath, rutaFinal
    
    ' --- Código que registra los datos en la Base de Datos
        With rs
            .AddNew
                .Fields("Codigo_Novedad") = Detalle_Retiros.Codigo
                .Fields("Fecha_Cargue") = Now
                .Fields("Tipo_Novedad") = Detalle_Retiros.TipNovedad
                .Fields("Categoria_Documento") = CDoc
                .Fields("Codigo_Documento") = Codigo
                .Fields("Ruta_Documento") = rutaFinal
                
                .Fields("Usuario_Cargue") = PublicVariants_UsuarioActivo
            .Update
        End With
        
        ' ---- Auditoria Movimiento
            Call Auditotia_Movimientos("'GESTION_DOCUMENTAL'", "'NUEVO'", Cnn_Retiros, "Auditoria_Retiros", Detalle_Retiros.Codigo)
        ' --- Fin Auditoria Movimiento
        
        MsgBox "Documento registrado con exito.", vbInformation, "Usuario"
        rs.Close
        Set rs = Nothing
    
Final:
    On Error Resume Next
        PublicVariants_Condicional = Empty
        Cnn_Retiros.Close
        Set Dtxt = Nothing
    On Error GoTo 0
End Sub

